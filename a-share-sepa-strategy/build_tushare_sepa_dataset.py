from __future__ import annotations

import os
import sys
import time
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / ".python_deps"))

import pandas as pd
import tushare as ts


OUT_DIR = Path(__file__).resolve().parent
OUT_XLSX = OUT_DIR / "Tushare_A股_港股通_SEPA正式样表.xlsx"

FIELD_COLUMNS = [
    "market",
    "code",
    "name",
    "board",
    "currency",
    "is_stock_connect",
    "southbound_status",
    "list_days",
    "is_st",
    "close",
    "ma50",
    "ma150",
    "ma200",
    "ma200_21d_ago",
    "high_252",
    "low_252",
    "amount_avg20",
    "ret_120",
    "ret_252",
    "rs_rank",
    "industry_strength",
    "limit_up_status",
    "fx_risk_checked",
    "lot_size_checked",
    "pool_pass",
    "stage2_pass",
    "veto_reason",
    "final_status",
    "notes",
]


def board_for_a(symbol: str, market: str | None) -> str:
    symbol = str(symbol).zfill(6)
    if symbol.startswith(("600", "601", "603", "605")):
        return "沪市主板"
    if symbol.startswith(("000", "001", "002", "003")):
        return "深市主板"
    if symbol.startswith(("300", "301")):
        return "创业板"
    if symbol.startswith("688"):
        return "科创板"
    return market or "其他"


def pct(v: float | None) -> str:
    if v is None or pd.isna(v):
        return ""
    return f"{v * 100:.2f}%"


def latest_open_trade_date(pro) -> str:
    today = datetime.now().strftime("%Y%m%d")
    start = f"{datetime.now().year - 1}0101"
    cal = pro.trade_cal(exchange="SSE", start_date=start, end_date=today, fields="cal_date,is_open")
    cal = cal[cal["is_open"] == 1].sort_values("cal_date")
    if cal.empty:
        raise RuntimeError("无法获取最近交易日")
    return str(cal.iloc[-1]["cal_date"])


def recent_open_dates(pro, n: int = 8) -> list[str]:
    today = datetime.now().strftime("%Y%m%d")
    start = f"{datetime.now().year - 1}0101"
    cal = pro.trade_cal(exchange="SSE", start_date=start, end_date=today, fields="cal_date,is_open")
    cal = cal[cal["is_open"] == 1].sort_values("cal_date")
    return [str(x) for x in cal.tail(n)["cal_date"].tolist()]


def latest_daily_basic_snapshot(pro, candidate_dates: list[str]) -> tuple[str, pd.DataFrame]:
    for trade_date in reversed(candidate_dates):
        df = pro.daily_basic(
            trade_date=trade_date,
            fields="ts_code,trade_date,close,total_mv,circ_mv,turnover_rate,volume_ratio,pe,pb",
        )
        if not df.empty:
            return trade_date, df
    raise RuntimeError("最近交易日均未取得 daily_basic 数据")


def history_metrics(df: pd.DataFrame, amount_multiplier: float = 1.0) -> dict | None:
    if df is None or df.empty or "close" not in df.columns:
        return None
    hist = df.copy().sort_values("trade_date")
    close = pd.to_numeric(hist["close"], errors="coerce").dropna()
    if len(close) < 210:
        return None
    high = pd.to_numeric(hist["high"], errors="coerce") if "high" in hist.columns else close
    low = pd.to_numeric(hist["low"], errors="coerce") if "low" in hist.columns else close
    amount = pd.to_numeric(hist["amount"], errors="coerce") if "amount" in hist.columns else pd.Series(dtype="float64")
    lookback = min(252, len(close))
    ret120 = close.iloc[-1] / close.iloc[-121] - 1 if len(close) >= 121 and close.iloc[-121] else None
    ret252 = close.iloc[-1] / close.iloc[-lookback] - 1 if lookback >= 2 and close.iloc[-lookback] else None
    return {
        "list_days": len(close),
        "close": round(float(close.iloc[-1]), 4),
        "ma50": round(float(close.rolling(50).mean().iloc[-1]), 4),
        "ma150": round(float(close.rolling(150).mean().iloc[-1]), 4),
        "ma200": round(float(close.rolling(200).mean().iloc[-1]), 4),
        "ma200_21d_ago": round(float(close.rolling(200).mean().iloc[-22]), 4) if len(close) >= 222 else "",
        "high_252": round(float(high.iloc[-lookback:].max()), 4),
        "low_252": round(float(low.iloc[-lookback:].min()), 4),
        "amount_avg20": round(float(amount.iloc[-20:].mean()) * amount_multiplier, 2) if len(amount.dropna()) >= 20 else "",
        "ret_120": pct(ret120),
        "ret_252": pct(ret252),
        "_ret_252_num": ret252,
    }


def pool_status(row: dict) -> tuple[str, str, str]:
    reasons = []
    market = row["market"]
    if row["is_st"] == "是":
        reasons.append("ST/退市风险")
    if row.get("list_days") != "" and float(row["list_days"]) < 250:
        reasons.append("上市不足250个交易日")
    amount = row.get("amount_avg20")
    if amount != "":
        threshold = 100_000_000 if market == "A股" else 50_000_000
        if float(amount) < threshold:
            reasons.append("20日平均成交额低于门槛")
    if market == "A股" and row.get("close") != "" and float(row["close"]) < 5:
        reasons.append("A股股价低于5元")
    if market == "港股通" and row.get("southbound_status") != "可买入":
        reasons.append("港股通状态非可买入")
    if reasons:
        return "不通过", "NO-GO", "；".join(reasons)
    return "人工判断", "WATCH", ""


def stage2_status(row: dict) -> str:
    try:
        checks = [
            float(row["close"]) > float(row["ma150"]),
            float(row["close"]) > float(row["ma200"]),
            float(row["ma150"]) > float(row["ma200"]),
            float(row["ma200"]) > float(row["ma200_21d_ago"]),
            float(row["ma50"]) > float(row["ma150"]),
            float(row["ma50"]) > float(row["ma200"]),
            float(row["close"]) > float(row["ma50"]),
            float(row["close"]) >= 1.3 * float(row["low_252"]),
            float(row["close"]) >= 0.75 * float(row["high_252"]),
        ]
        rs = row.get("rs_rank")
        if rs != "":
            checks.append(float(rs) >= 70)
        return "通过" if all(checks) else "不通过"
    except Exception:
        return "信息不足"


def fetch_a_rows(pro, stock_basic: pd.DataFrame, daily_basic: pd.DataFrame, start_date: str, end_date: str, limit: int) -> list[dict]:
    merged = stock_basic.merge(daily_basic, on="ts_code", how="left", suffixes=("", "_daily"))
    eligible = merged[
        merged["symbol"].astype(str).str.match(r"^(600|601|603|605|000|001|002|003|300|301|688)")
        & (~merged["name"].astype(str).str.contains("ST|退", regex=True, na=False))
    ].copy()
    sort_col = "circ_mv" if "circ_mv" in eligible.columns else "total_mv"
    eligible = eligible.sort_values(sort_col, ascending=False).head(limit)

    rows = []
    for i, (_, r) in enumerate(eligible.iterrows(), start=1):
        ts_code = r["ts_code"]
        err = ""
        try:
            hist = pro.daily(ts_code=ts_code, start_date=start_date, end_date=end_date)
            metrics = history_metrics(hist, amount_multiplier=1000)
        except Exception as exc:
            metrics = None
            err = str(exc)[:120]
        if metrics is None:
            metrics = {k: "" for k in ["list_days", "close", "ma50", "ma150", "ma200", "ma200_21d_ago", "high_252", "low_252", "amount_avg20", "ret_120", "ret_252"]}
            metrics["_ret_252_num"] = None
            if pd.notna(r.get("close")):
                metrics["close"] = float(r["close"])
        row = {
            "market": "A股",
            "code": ts_code,
            "name": r["name"],
            "board": board_for_a(r["symbol"], r.get("market")),
            "currency": "CNY",
            "is_stock_connect": "否",
            "southbound_status": "",
            "is_st": "是" if "ST" in str(r["name"]) or "退" in str(r["name"]) else "否",
            "industry_strength": "待补充",
            "limit_up_status": "待复核",
            "fx_risk_checked": "不适用",
            "lot_size_checked": "不适用",
            "notes": f"Tushare正式源；A股基础池按流通市值抽样计算技术指标。{err}",
            **{k: v for k, v in metrics.items() if not k.startswith("_")},
            "_ret_252_num": metrics.get("_ret_252_num"),
        }
        row["pool_pass"], row["final_status"], row["veto_reason"] = pool_status(row)
        row["stage2_pass"] = "待计算"
        rows.append(row)
        if i % 25 == 0:
            print(f"A股历史数据已处理 {i}/{len(eligible)}")
            time.sleep(0.25)
    return rows


def fetch_hk_rows(pro, dates: list[str], start_date: str, end_date: str, limit: int) -> tuple[list[dict], pd.DataFrame]:
    frames = []
    for d in dates:
        try:
            df = pro.ggt_top10(trade_date=d)
            if not df.empty:
                frames.append(df)
        except Exception as exc:
            print(f"ggt_top10 {d} 失败: {str(exc)[:120]}")
    ggt = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
    if ggt.empty:
        return [], ggt
    latest = (
        ggt.sort_values(["trade_date", "rank"], ascending=[False, True])
        .drop_duplicates("ts_code")
        .head(limit)
    )
    try:
        hk_basic = pro.hk_basic(list_status="L")
    except Exception:
        hk_basic = pd.DataFrame()
    rows = []
    for i, (_, r) in enumerate(latest.iterrows(), start=1):
        ts_code = r["ts_code"]
        err = ""
        try:
            hist = pro.hk_daily(ts_code=ts_code, start_date=start_date, end_date=end_date)
            metrics = history_metrics(hist, amount_multiplier=1)
        except Exception as exc:
            metrics = None
            err = str(exc)[:120]
        if metrics is None:
            metrics = {k: "" for k in ["list_days", "close", "ma50", "ma150", "ma200", "ma200_21d_ago", "high_252", "low_252", "amount_avg20", "ret_120", "ret_252"]}
            metrics["_ret_252_num"] = None
            if pd.notna(r.get("close")):
                metrics["close"] = float(r["close"])
        trade_unit = ""
        curr = "HKD"
        if not hk_basic.empty:
            hit = hk_basic[hk_basic["ts_code"] == ts_code]
            if not hit.empty:
                trade_unit = hit.iloc[0].get("trade_unit", "")
                curr = hit.iloc[0].get("curr_type", "HKD") or "HKD"
        row = {
            "market": "港股通",
            "code": ts_code,
            "name": r["name"],
            "board": "港股通十大成交样本",
            "currency": curr,
            "is_stock_connect": "是",
            "southbound_status": "可买入",
            "is_st": "否",
            "industry_strength": "待补充",
            "limit_up_status": "非一字板",
            "fx_risk_checked": "待复核",
            "lot_size_checked": "已取交易单位" if trade_unit != "" else "待复核",
            "notes": f"Tushare正式源；取最近港股通十大成交样本，交易单位={trade_unit}。港股通全名单仍需券商/交易所清单复核。{err}",
            **{k: v for k, v in metrics.items() if not k.startswith("_")},
            "_ret_252_num": metrics.get("_ret_252_num"),
        }
        row["pool_pass"], row["final_status"], row["veto_reason"] = pool_status(row)
        row["stage2_pass"] = "待计算"
        rows.append(row)
        if i % 10 == 0:
            print(f"港股通历史数据已处理 {i}/{len(latest)}")
            time.sleep(0.25)
    return rows, ggt


def main() -> None:
    token = os.environ.get("TUSHARE_TOKEN")
    if not token:
        raise SystemExit("缺少 TUSHARE_TOKEN 环境变量")
    pro = ts.pro_api(token)
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    dates = recent_open_dates(pro, 10)
    end_date, daily_basic = latest_daily_basic_snapshot(pro, dates)
    start_date = f"{int(end_date[:4]) - 2}{end_date[4:]}"

    print(f"latest_trade_date={end_date} start_date={start_date}")
    stock_basic = pro.stock_basic(
        exchange="",
        list_status="L",
        fields="ts_code,symbol,name,area,industry,list_date,market",
    )
    a_rows = fetch_a_rows(pro, stock_basic, daily_basic, start_date, end_date, limit=180)
    hk_rows, ggt_raw = fetch_hk_rows(pro, dates, start_date, end_date, limit=50)

    sample = pd.DataFrame(a_rows + hk_rows)
    ret = pd.to_numeric(sample["_ret_252_num"], errors="coerce")
    sample["rs_rank"] = (ret.rank(pct=True) * 100).round(1)
    sample["rs_rank"] = sample["rs_rank"].fillna("")
    sample["stage2_pass"] = sample.apply(lambda r: stage2_status(r.to_dict()), axis=1)
    sample.loc[
        (sample["pool_pass"] != "不通过") & (sample["stage2_pass"] == "通过"),
        "final_status",
    ] = "CANDIDATE"
    sample.loc[
        (sample["pool_pass"] != "不通过") & (sample["stage2_pass"] == "不通过"),
        "final_status",
    ] = "WATCH"
    sample.loc[sample["pool_pass"] == "不通过", "final_status"] = "NO-GO"
    sample = sample.drop(columns=["_ret_252_num"])
    sample = sample[FIELD_COLUMNS]

    source = pd.DataFrame(
        [
            ["run_at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            ["latest_trade_date", end_date],
            ["A股基础信息接口", "stock_basic"],
            ["A股每日指标接口", "daily_basic"],
            ["A股日线接口", "daily"],
            ["港股基础信息接口", "hk_basic"],
            ["港股日线接口", "hk_daily"],
            ["港股通样本接口", "ggt_top10 最近10个A股交易日"],
            ["说明", "本文件使用 Tushare 正式源；A股技术字段按流通市值抽样计算，港股通按近期十大成交样本计算。"],
        ],
        columns=["item", "value"],
    )

    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        source.to_excel(writer, sheet_name="数据来源说明", index=False)
        stock_basic.to_excel(writer, sheet_name="A股基础信息_stock_basic", index=False)
        daily_basic.to_excel(writer, sheet_name="A股每日指标_daily_basic", index=False)
        if not ggt_raw.empty:
            ggt_raw.to_excel(writer, sheet_name="港股通十大成交_ggt_top10", index=False)
        sample.to_excel(writer, sheet_name="规则字段正式样表", index=False)
    print(OUT_XLSX)
    print(f"A_BASIC_ROWS={len(stock_basic)} DAILY_BASIC_ROWS={len(daily_basic)} SEPA_ROWS={len(sample)} HK_GGT_RAW_ROWS={len(ggt_raw)}")


if __name__ == "__main__":
    main()
