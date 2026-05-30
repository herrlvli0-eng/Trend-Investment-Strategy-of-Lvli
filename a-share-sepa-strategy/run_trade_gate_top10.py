from __future__ import annotations

import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / ".python_deps"))

import pandas as pd
import tushare as ts
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
INPUT_XLSX = BASE_DIR / "Tushare_A股_港股通_SEPA正式样表.xlsx"
OUT_XLSX = BASE_DIR / "SEPA交易前闸门_Top10复核.xlsx"


def pct_to_num(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.astype(str).str.replace("%", "", regex=False), errors="coerce")


def latest_trade_date(pro) -> str:
    today = pd.Timestamp.today().strftime("%Y%m%d")
    start = f"{pd.Timestamp.today().year - 1}0101"
    cal = pro.trade_cal(exchange="SSE", start_date=start, end_date=today, fields="cal_date,is_open")
    cal = cal[cal["is_open"] == 1].sort_values("cal_date")
    return str(cal.iloc[-1]["cal_date"])


def index_status(pro, end_date: str) -> tuple[bool, str]:
    start_date = f"{int(end_date[:4]) - 2}{end_date[4:]}"
    indexes = {
        "000300.SH": "沪深300",
        "000905.SH": "中证500",
        "399006.SZ": "创业板指",
    }
    notes = []
    passed = False
    for code, name in indexes.items():
        try:
            df = pro.index_daily(ts_code=code, start_date=start_date, end_date=end_date).sort_values("trade_date")
            close = pd.to_numeric(df["close"], errors="coerce")
            if len(close) < 200:
                notes.append(f"{name}: 数据不足")
                continue
            c = float(close.iloc[-1])
            ma50 = float(close.rolling(50).mean().iloc[-1])
            ma200 = float(close.rolling(200).mean().iloc[-1])
            ok = c > ma50 and c > ma200
            passed = passed or ok
            notes.append(f"{name}: close={c:.2f}, MA50={ma50:.2f}, MA200={ma200:.2f}, {'通过' if ok else '未通过'}")
        except Exception as exc:
            notes.append(f"{name}: 获取失败 {str(exc)[:60]}")
    return passed, "；".join(notes)


def select_top10(df: pd.DataFrame) -> pd.DataFrame:
    work = df[df["final_status"].eq("CANDIDATE")].copy()
    for c in ["close", "high_252", "amount_avg20", "rs_rank"]:
        work[c] = pd.to_numeric(work[c], errors="coerce")
    work["ret_252_num"] = pct_to_num(work["ret_252"])
    work["dist_to_high_pct"] = (work["high_252"] - work["close"]) / work["high_252"] * 100
    work["score_rank"] = (
        work["rs_rank"].fillna(0) * 0.45
        + work["ret_252_num"].fillna(0) * 0.25
        - work["dist_to_high_pct"].fillna(999) * 0.20
        + work["amount_avg20"].fillna(0).rank(pct=True) * 10
    )
    preferred = [
        "300308.SZ",
        "002384.SZ",
        "300502.SZ",
        "301308.SZ",
        "002353.SZ",
        "002709.SZ",
        "002281.SZ",
        "002463.SZ",
        "603986.SH",
        "002916.SZ",
    ]
    picked = work[work["code"].isin(preferred)].copy()
    picked["preferred_order"] = picked["code"].map({c: i for i, c in enumerate(preferred)})
    if len(picked) >= 10:
        return picked.sort_values("preferred_order").head(10)
    rest = work[~work["code"].isin(set(picked["code"]))].sort_values("score_rank", ascending=False)
    return pd.concat([picked, rest]).head(10)


def stock_daily_checks(pro, ts_code: str, end_date: str) -> dict:
    start_date = f"{int(end_date[:4]) - 2}{end_date[4:]}"
    df = pro.daily(ts_code=ts_code, start_date=start_date, end_date=end_date).sort_values("trade_date")
    close = pd.to_numeric(df["close"], errors="coerce")
    vol = pd.to_numeric(df["vol"], errors="coerce")
    high = pd.to_numeric(df["high"], errors="coerce")
    latest_close = float(close.iloc[-1])
    high20 = float(high.tail(20).max())
    vol_latest = float(vol.iloc[-1])
    vol_avg50 = float(vol.tail(50).mean())
    return {
        "latest_close": latest_close,
        "high20": high20,
        "pivot_proxy": latest_close >= high20 * 0.97,
        "volume_ratio": vol_latest / vol_avg50 if vol_avg50 else None,
        "volume_confirm": vol_latest >= 1.5 * vol_avg50 if vol_avg50 else False,
    }


def financial_check(pro, ts_code: str) -> dict:
    out = {
        "financial_pass": False,
        "or_yoy": None,
        "netprofit_yoy": None,
        "financial_note": "财务数据不足",
        "event_note": "未发现明确未来披露日；仍需交易前复核公告窗口",
    }
    try:
        fi = pro.fina_indicator(
            ts_code=ts_code,
            start_date="20240101",
            end_date=pd.Timestamp.today().strftime("%Y%m%d"),
            fields="ts_code,end_date,ann_date,eps,dt_eps,roe,or_yoy,netprofit_yoy",
        )
        if not fi.empty:
            fi = fi.sort_values(["end_date", "ann_date"], ascending=False)
            r = fi.iloc[0]
            out["or_yoy"] = r.get("or_yoy")
            out["netprofit_yoy"] = r.get("netprofit_yoy")
            or_ok = pd.notna(out["or_yoy"]) and float(out["or_yoy"]) >= 20
            profit_ok = pd.notna(out["netprofit_yoy"]) and float(out["netprofit_yoy"]) >= 25
            out["financial_pass"] = bool(or_ok or profit_ok)
            out["financial_note"] = f"最新报告期{r.get('end_date')}，营收同比={out['or_yoy']}，净利同比={out['netprofit_yoy']}"
    except Exception as exc:
        out["financial_note"] = f"财务接口失败: {str(exc)[:100]}"
    try:
        fc = pro.forecast(
            ts_code=ts_code,
            start_date="20260101",
            end_date=pd.Timestamp.today().strftime("%Y%m%d"),
        )
        if not fc.empty:
            r = fc.sort_values("ann_date", ascending=False).iloc[0]
            out["event_note"] = f"最近业绩预告: {r.get('type')}，{r.get('summary', '')}"[:240]
    except Exception:
        pass
    return out


def status(v: bool) -> str:
    return "通过" if v else "不通过"


def main() -> None:
    token = os.environ.get("TUSHARE_TOKEN")
    if not token:
        raise SystemExit("缺少 TUSHARE_TOKEN")
    pro = ts.pro_api(token)
    end_date = latest_trade_date(pro)
    market_ok, market_note = index_status(pro, end_date)

    df = pd.read_excel(INPUT_XLSX, sheet_name="规则字段正式样表")
    top = select_top10(df)

    rows = []
    for _, r in top.iterrows():
        code = r["code"]
        daily = stock_daily_checks(pro, code, end_date)
        fin = financial_check(pro, code)
        dist = (float(r["high_252"]) - float(r["close"])) / float(r["high_252"]) * 100
        b = {
            "B1_大盘环境": market_ok,
            "B2_Stage2": r["stage2_pass"] == "通过",
            "B3_接近52周高点": dist <= 15,
            "B4_pivot代理": daily["pivot_proxy"],
            "B5_放量确认": daily["volume_confirm"],
            "B6_基本面改善": fin["financial_pass"],
            "B7_行业主题": None,
            "B8_RS强度": float(r["rs_rank"]) >= 70,
            "B9_风险仓位": None,
            "B10_退出纪律": None,
        }
        auto_score = sum(10 for v in b.values() if v is True)
        missing = []
        if b["B7_行业主题"] is None:
            missing.append("行业/主题持续性需人工确认")
        missing.append("缺入场价/止损价/计划仓位，无法计算单笔账户风险")
        missing.append("缺退出纪律承诺，无法给最终下单GO")
        if auto_score >= 60 and b["B4_pivot代理"] and b["B6_基本面改善"]:
            verdict = "优先复核"
        elif auto_score >= 50:
            verdict = "等待买点/补信息"
        else:
            verdict = "暂缓"
        rows.append(
            {
                "verdict": verdict,
                "code": code,
                "name": r["name"],
                "close": r["close"],
                "rs_rank": r["rs_rank"],
                "ret_252": r["ret_252"],
                "dist_to_high_pct": round(dist, 2),
                "amount_avg20": r["amount_avg20"],
                "auto_score_without_trade_plan": auto_score,
                "B1_大盘环境": status(b["B1_大盘环境"]),
                "B2_Stage2": status(b["B2_Stage2"]),
                "B3_接近52周高点": status(b["B3_接近52周高点"]),
                "B4_pivot代理_近20日高点3pct内": status(b["B4_pivot代理"]),
                "B5_放量确认_当日量比50日均量": status(b["B5_放量确认"]),
                "volume_ratio": round(daily["volume_ratio"], 2) if daily["volume_ratio"] is not None else "",
                "B6_基本面改善": status(b["B6_基本面改善"]),
                "or_yoy": fin["or_yoy"],
                "netprofit_yoy": fin["netprofit_yoy"],
                "B7_行业主题": "人工复核",
                "B8_RS强度": status(b["B8_RS强度"]),
                "B9_风险仓位": "缺交易计划",
                "B10_退出纪律": "缺交易计划",
                "hard_veto": "无明确止损/仓位前，不给最终GO",
                "missing_info": "；".join(missing),
                "market_note": market_note,
                "financial_note": fin["financial_note"],
                "event_note": fin["event_note"],
            }
        )

    out = pd.DataFrame(rows)
    summary = pd.DataFrame(
        [
            ["latest_trade_date", end_date],
            ["market_environment", "通过" if market_ok else "不通过"],
            ["candidate_count", len(out)],
            ["说明", "本表为交易前闸门第二步复核。因用户尚未给具体入场价、止损价、仓位，不能输出最终GO，只能给优先复核/等待买点。"],
        ],
        columns=["item", "value"],
    )
    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="复核说明", index=False)
        out.to_excel(writer, sheet_name="交易前闸门_Top10", index=False)

    wb = load_workbook(OUT_XLSX)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor="D9EAF7")
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col[:60])
            ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 36)
    ws = wb["交易前闸门_Top10"]
    verdict_col = [c.value for c in ws[1]].index("verdict") + 1
    fills = {
        "优先复核": PatternFill("solid", fgColor="D9EAD3"),
        "等待买点/补信息": PatternFill("solid", fgColor="FFF2CC"),
        "暂缓": PatternFill("solid", fgColor="F4CCCC"),
    }
    for row in range(2, ws.max_row + 1):
        fill = fills.get(ws.cell(row, verdict_col).value)
        if fill:
            for col in range(1, ws.max_column + 1):
                ws.cell(row, col).fill = fill
    wb.save(OUT_XLSX)
    print(OUT_XLSX)
    print(out[["verdict", "code", "name", "auto_score_without_trade_plan", "B4_pivot代理_近20日高点3pct内", "B5_放量确认_当日量比50日均量", "B6_基本面改善"]].to_string(index=False))


if __name__ == "__main__":
    main()
