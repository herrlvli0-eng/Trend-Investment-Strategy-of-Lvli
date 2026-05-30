from __future__ import annotations

import os
import sys
import time
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent / ".python_deps"))

import pandas as pd
import tushare as ts
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = Path(__file__).resolve().parent
OUT_XLSX = BASE_DIR / "全A_SEPA候选_每日筛选.xlsx"


def recent_open_dates(pro, n: int = 270) -> list[str]:
    today = datetime.now().strftime("%Y%m%d")
    start = f"{datetime.now().year - 2}0101"
    cal = pro.trade_cal(exchange="SSE", start_date=start, end_date=today, fields="cal_date,is_open")
    cal = cal[cal["is_open"] == 1].sort_values("cal_date")
    if len(cal) < n:
        raise RuntimeError(f"交易日不足 {n} 天")
    return [str(x) for x in cal.tail(n)["cal_date"].tolist()]


def fetch_daily_by_dates(pro, dates: list[str]) -> pd.DataFrame:
    frames = []
    for i, trade_date in enumerate(dates, start=1):
        df = pro.daily(trade_date=trade_date)
        if not df.empty:
            frames.append(df)
        if i % 25 == 0:
            print(f"A股全市场日线已处理 {i}/{len(dates)}")
            time.sleep(0.2)
    if not frames:
        raise RuntimeError("未取得 A股日线数据")
    return pd.concat(frames, ignore_index=True)


def pct(series: pd.Series) -> pd.Series:
    return (series * 100).round(2).astype(str) + "%"


def build_screen() -> tuple[pd.DataFrame, pd.DataFrame]:
    token = os.environ.get("TUSHARE_TOKEN")
    if not token:
        raise SystemExit("缺少 TUSHARE_TOKEN")
    pro = ts.pro_api(token)
    dates = recent_open_dates(pro, 270)

    stock_basic = pro.stock_basic(
        exchange="",
        list_status="L",
        fields="ts_code,symbol,name,area,industry,list_date,market",
    )
    daily = fetch_daily_by_dates(pro, dates)
    end_date = str(daily["trade_date"].max())
    daily_basic = pd.DataFrame()
    for trade_date in reversed(dates):
        daily_basic = pro.daily_basic(
            trade_date=trade_date,
            fields="ts_code,trade_date,close,total_mv,circ_mv,turnover_rate,volume_ratio,pe,pb",
        )
        if not daily_basic.empty:
            break
    daily = daily.sort_values(["ts_code", "trade_date"])
    for col in ["close", "high", "low", "amount", "vol"]:
        daily[col] = pd.to_numeric(daily[col], errors="coerce")

    grouped = daily.groupby("ts_code", group_keys=False)
    latest = grouped.tail(1).copy()
    latest["list_days"] = grouped["close"].transform("count").groupby(daily["ts_code"]).tail(1).values
    latest["ma50"] = grouped["close"].rolling(50).mean().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values
    latest["ma150"] = grouped["close"].rolling(150).mean().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values
    latest["ma200"] = grouped["close"].rolling(200).mean().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values
    latest["ma200_21d_ago"] = (
        grouped["close"]
        .rolling(200)
        .mean()
        .reset_index(level=0, drop=True)
        .groupby(daily["ts_code"])
        .shift(21)
        .groupby(daily["ts_code"])
        .tail(1)
        .values
    )
    latest["high_252"] = grouped["high"].rolling(252).max().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values
    latest["low_252"] = grouped["low"].rolling(252).min().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values
    latest["amount_avg20"] = grouped["amount"].rolling(20).mean().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values * 1000
    latest["ret_120_num"] = grouped["close"].pct_change(120).groupby(daily["ts_code"]).tail(1).values
    latest["ret_252_num"] = grouped["close"].pct_change(252).groupby(daily["ts_code"]).tail(1).values
    latest["high20"] = grouped["high"].rolling(20).max().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values
    latest["vol_avg50"] = grouped["vol"].rolling(50).mean().reset_index(level=0, drop=True).groupby(daily["ts_code"]).tail(1).values

    merged = latest.merge(stock_basic, on="ts_code", how="left").merge(daily_basic, on="ts_code", how="left", suffixes=("", "_basic"))
    eligible = merged[
        merged["symbol"].astype(str).str.match(r"^(600|601|603|605|000|001|002|003|300|301|688)")
        & (~merged["name"].astype(str).str.contains("ST|退", regex=True, na=False))
        & (merged["list_days"] >= 250)
        & (merged["amount_avg20"] >= 100_000_000)
        & (merged["close"] >= 5)
    ].copy()

    eligible["rs_rank"] = (eligible["ret_252_num"].rank(pct=True) * 100).round(1)
    eligible["stage2_pass"] = (
        (eligible["close"] > eligible["ma150"])
        & (eligible["close"] > eligible["ma200"])
        & (eligible["ma150"] > eligible["ma200"])
        & (eligible["ma200"] > eligible["ma200_21d_ago"])
        & (eligible["ma50"] > eligible["ma150"])
        & (eligible["ma50"] > eligible["ma200"])
        & (eligible["close"] > eligible["ma50"])
        & (eligible["close"] >= 1.3 * eligible["low_252"])
        & (eligible["close"] >= 0.75 * eligible["high_252"])
        & (eligible["rs_rank"] >= 70)
    )
    eligible["dist_to_high_pct"] = ((eligible["high_252"] - eligible["close"]) / eligible["high_252"] * 100).round(2)
    eligible["pivot_20d_3pct"] = eligible["close"] >= eligible["high20"] * 0.97
    eligible["volume_ratio_50"] = (eligible["vol"] / eligible["vol_avg50"]).round(2)
    eligible["volume_confirm"] = eligible["vol"] >= 1.5 * eligible["vol_avg50"]
    eligible["score"] = (
        eligible["rs_rank"].fillna(0) * 0.45
        + eligible["ret_252_num"].fillna(0) * 100 * 0.25
        - eligible["dist_to_high_pct"].fillna(999) * 0.2
        + eligible["amount_avg20"].fillna(0).rank(pct=True) * 10
        + eligible["pivot_20d_3pct"].astype(int) * 8
        + eligible["volume_confirm"].astype(int) * 6
    ).round(2)
    eligible["ret_120"] = pct(eligible["ret_120_num"])
    eligible["ret_252"] = pct(eligible["ret_252_num"])
    candidates = eligible[eligible["stage2_pass"]].sort_values("score", ascending=False).copy()
    top = candidates.head(50).copy()
    top["结论"] = top.apply(
        lambda r: "优先复核" if r["pivot_20d_3pct"] else "等待买点/补信息",
        axis=1,
    )
    top = top[
        [
            "结论",
            "ts_code",
            "name",
            "industry",
            "market",
            "close",
            "rs_rank",
            "ret_120",
            "ret_252",
            "dist_to_high_pct",
            "amount_avg20",
            "pivot_20d_3pct",
            "volume_confirm",
            "volume_ratio_50",
            "score",
        ]
    ].rename(
        columns={
            "ts_code": "代码",
            "name": "名称",
            "industry": "行业",
            "market": "板块",
            "close": "收盘价",
            "rs_rank": "RS强度",
            "ret_120": "120日涨幅",
            "ret_252": "252日涨幅",
            "dist_to_high_pct": "距252日高点%",
            "amount_avg20": "20日均成交额",
            "pivot_20d_3pct": "近20日高点3pct内",
            "volume_confirm": "放量确认",
            "volume_ratio_50": "量比50日均量",
            "score": "综合分",
        }
    )
    summary = pd.DataFrame(
        [
            ["run_at", datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
            ["latest_trade_date", end_date],
            ["stock_basic_rows", len(stock_basic)],
            ["daily_basic_rows", len(daily_basic)],
            ["daily_rows", len(daily)],
            ["eligible_rows", len(eligible)],
            ["stage2_candidates", len(candidates)],
            ["output_top", len(top)],
            ["说明", "全A扫描，不使用 preferred 人工名单；结果仍需人工补入场价、止损价、计划仓位。"],
        ],
        columns=["item", "value"],
    )
    return summary, top


def write_workbook(summary: pd.DataFrame, top: pd.DataFrame) -> None:
    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="筛选说明", index=False)
        top.to_excel(writer, sheet_name="全A候选Top50", index=False)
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
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col[:80])
            ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 28)
    wb.save(OUT_XLSX)


def main() -> None:
    summary, top = build_screen()
    write_workbook(summary, top)
    print(OUT_XLSX)
    print(summary.to_string(index=False))
    print(top.head(20).to_string(index=False))


if __name__ == "__main__":
    main()
