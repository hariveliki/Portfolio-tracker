#!/usr/bin/env python3
"""Rebuild all analytics tables (Daily_Units, Daily_Cash, Positions, Equity_Curve,
Sector/Geographic/Currency Exposure, Contribution, Rebalancing, Exit_Monitor, Dashboard) from the data-lake sheets."""

from __future__ import annotations

import argparse
import math
from datetime import date
from pathlib import Path
from typing import Any

import pandas as pd
import yaml
import yfinance as yf
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference as ChartRef, Series
from openpyxl.chart.axis import ChartLines, DateAxis
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.table import Table, TableStyleInfo

DEFAULT_CONFIG = "config/portfolio.yaml"

HEADER_FILL = PatternFill(start_color="1C2541", end_color="1C2541", fill_type="solid")
HEADER_FONT = Font(name="Segoe UI", color="FFFFFF", bold=True, size=10)
GREEN_FONT = Font(name="Segoe UI", color="007A33", size=10)
RED_FONT = Font(name="Segoe UI", color="B81D13", size=10)
GREEN_FILL = PatternFill(start_color="E2F0D9", end_color="E2F0D9", fill_type="solid")
RED_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
INPUT_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
KPI_LABEL_FONT = Font(name="Segoe UI", bold=True, size=11, color="1C2541")
KPI_VALUE_FONT = Font(name="Segoe UI", size=11)
TITLE_FONT = Font(name="Segoe UI", bold=True, size=14, color="1C2541")

SIGNED_PCT = "+0.00%;-0.00%;0.00%"
# Plot palette: ColorBrewer RdBu ends plus greys, safe for red-green colour blindness (Wilke ch. 19).
# Blue and red mean positive and negative everywhere; the portfolio line is the same blue.
PORTFOLIO_COLOR = "2166AC"
POS_COLOR = "2166AC"
NEG_COLOR = "B2182B"
MID_COLOR = "F7F7F7"        # zero in diverging colour scales
CONTEXT_COLOR = "969696"    # the benchmark, and bars whose sign is shown by direction only
GRID_COLOR = "D9D9D9"
RETURN_CHART_HEIGHT_CM = 12
ROW_HEIGHT_CM = 0.53  # default Excel row height (15 pt)

TABLE_STYLE = TableStyleInfo(
    name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
    showRowStripes=True, showColumnStripes=False,
)


def _rows_for(height_cm: float) -> int:
    return math.ceil(height_cm / ROW_HEIGHT_CM)


def load_yaml_config(config_path: Path) -> dict[str, Any]:
    if not config_path.exists():
        return {}
    with config_path.open("r", encoding="utf-8") as handle:
        return yaml.safe_load(handle) or {}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--workbook")
    parser.add_argument("--config", default=DEFAULT_CONFIG)
    args = parser.parse_args()
    raw_cfg = load_yaml_config(Path(args.config))
    path_cfg = raw_cfg.get("paths", {})
    args.workbook = args.workbook or path_cfg.get("workbook_output", "output/portfolio_workbook.xlsx")
    return args


def _read_table_df(wb, table_name: str) -> pd.DataFrame:
    for ws in wb.worksheets:
        if table_name not in ws.tables:
            continue
        table = ws.tables[table_name]
        min_col, min_row, max_col, max_row = range_boundaries(table.ref)
        values = list(ws.iter_rows(
            min_row=min_row, max_row=max_row,
            min_col=min_col, max_col=max_col,
            values_only=True,
        ))
        if len(values) < 2:
            return pd.DataFrame()
        headers = [str(h) for h in values[0]]
        rows = [
            r for r in values[1:]
            if any(
                v is not None and str(v).strip() and not str(v).startswith("=")
                for v in r
            )
        ]
        return pd.DataFrame(rows, columns=headers)
    return pd.DataFrame()


def _read_setting(wb, param_name: str, default: Any = None) -> Any:
    if "Settings" not in wb.sheetnames:
        return default
    ws = wb["Settings"]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=2, values_only=True):
        if row[0] and str(row[0]).strip() == param_name:
            return row[1]
    return default


def _clear_sheet(ws, max_col_override: int | None = None) -> None:
    for merge in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merge))
    max_col = max_col_override or max(ws.max_column, 1)
    for row in ws.iter_rows(min_row=1, max_row=max(ws.max_row, 1), min_col=1, max_col=max_col):
        for cell in row:
            cell.value = None
    for tname in list(ws.tables.keys()):
        del ws.tables[tname]
    ws.conditional_formatting._cf_rules = {}


def _write_table(ws, table_name: str, headers: list[str], rows: list[list],
                 number_formats: dict[int, str] | None = None) -> None:
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=ci, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")

    if not rows:
        for ci in range(1, len(headers) + 1):
            ws.cell(row=2, column=ci, value="")
        last_row = 2
    else:
        for ri, row_data in enumerate(rows, 2):
            for ci, val in enumerate(row_data, 1):
                cell = ws.cell(row=ri, column=ci, value=val)
                if number_formats and ci in number_formats:
                    cell.number_format = number_formats[ci]
        last_row = len(rows) + 1

    ref = f"A1:{get_column_letter(len(headers))}{last_row}"
    table = Table(displayName=table_name, ref=ref)
    table.tableStyleInfo = TABLE_STYLE
    ws.add_table(table)

    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(14, min(40, max_len + 4))

    ws.freeze_panes = "B2"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85


def _apply_pos_neg_cf(ws, col_letters: list[str], max_row: int) -> None:
    for letter in col_letters:
        rng = f"{letter}2:{letter}{max_row}"
        ws.conditional_formatting.add(
            rng, CellIsRule(operator="greaterThan", formula=["0"], fill=GREEN_FILL, font=GREEN_FONT),
        )
        ws.conditional_formatting.add(
            rng, CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL, font=RED_FONT),
        )


def _prepare_trades(raw: pd.DataFrame) -> pd.DataFrame:
    if raw.empty:
        return pd.DataFrame(columns=["Date", "Ticker", "Shares", "Price", "Commission", "Action",
                                     "Signed_Shares", "Signed_Cash"])
    df = raw.copy()
    df["Shares"] = pd.to_numeric(df["Shares"], errors="coerce").fillna(0)
    df["Price"] = pd.to_numeric(df["Price"], errors="coerce").fillna(0)
    df["Commission"] = pd.to_numeric(df["Commission"], errors="coerce").fillna(0)
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    df["Date"] = df["Date"].dt.date
    df["Ticker"] = df["Ticker"].astype(str).str.strip().str.upper()
    df = df[df["Ticker"].ne("")]
    df["Signed_Shares"] = df.apply(
        lambda r: r["Shares"] if str(r["Action"]).upper() in ("BUY", "BOT") else -r["Shares"], axis=1,
    )
    df["Signed_Cash"] = -df["Signed_Shares"] * df["Price"] - df["Commission"]
    return df


def _prepare_market(raw: pd.DataFrame) -> pd.DataFrame:
    if raw.empty:
        return pd.DataFrame(columns=["Date", "Ticker", "Close"])
    df = raw.copy()
    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
    df = df.dropna(subset=["Date"])
    df["Date"] = df["Date"].dt.date
    df["Ticker"] = df["Ticker"].astype(str).str.strip().str.upper()
    df["Close"] = pd.to_numeric(df["Close"], errors="coerce")
    return df


def _prepare_reference(raw: pd.DataFrame) -> pd.DataFrame:
    if raw.empty:
        return pd.DataFrame(columns=["Ticker", "Name", "Sector", "Industry", "Region", "Currency", "Beta"])
    df = raw.copy()
    df["Ticker"] = df["Ticker"].astype(str).str.strip().str.upper()
    return df


def _fx_rate(currency: str, base: str, dates: list[date]) -> pd.Series:
    """Value of one `currency` unit in `base` on each date (closed-market days carry over)."""
    hist = yf.download(f"{currency}{base}=X", start=min(dates), end=max(dates) + pd.Timedelta(days=5),
                       progress=False, auto_adjust=True)["Close"].squeeze()
    hist.index = hist.index.date
    return hist.reindex(sorted(set(hist.index) | set(dates))).ffill().bfill().reindex(dates)


def _ticker_currencies(trades: pd.DataFrame) -> pd.Series:
    """Listing currency per ticker: the last non-blank Trade_Log currency (empty if there is none)."""
    if trades.empty or "currency" not in trades.columns:
        return pd.Series(dtype=str)
    ccy = trades["currency"].fillna("").astype(str).str.upper()
    return trades.assign(_c=ccy).query("_c != ''").groupby("Ticker")["_c"].last()


def convert_to_base(trades: pd.DataFrame, market: pd.DataFrame, base: str) -> None:
    """Convert trade prices and closes from each ticker's currency to `base`, in place."""
    if trades.empty or "currency" not in trades.columns:
        return
    ticker_ccy = _ticker_currencies(trades)
    for currency in sorted(set(ticker_ccy) - {base}):
        tickers = ticker_ccy.index[ticker_ccy == currency]
        t_mask = trades["Ticker"].isin(tickers)
        m_mask = market["Ticker"].isin(tickers)
        dates = sorted(set(trades.loc[t_mask, "Date"]) | set(market.loc[m_mask, "Date"]))
        try:
            rate = _fx_rate(currency, base, dates)
        except Exception as exc:
            print(f"Warning: no {currency}->{base} rates, {', '.join(tickers)} stay in {currency}: {exc}")
            continue
        trades.loc[t_mask, "Price"] *= trades.loc[t_mask, "Date"].map(rate)
        market.loc[m_mask, "Close"] *= market.loc[m_mask, "Date"].map(rate)
    trades["Signed_Cash"] = -trades["Signed_Shares"] * trades["Price"] - trades["Commission"]


def compute_daily_units(trades: pd.DataFrame, trading_dates: list[date]) -> pd.DataFrame:
    if trades.empty or not trading_dates:
        return pd.DataFrame(columns=["Date", "Ticker", "Units"])

    trade_events = trades.groupby(["Date", "Ticker"])["Signed_Shares"].sum().reset_index()
    tickers = sorted(trade_events["Ticker"].unique())
    first_td = trading_dates[0]

    results: list[dict] = []
    for ticker in tickers:
        t_events = trade_events[trade_events["Ticker"] == ticker].set_index("Date")["Signed_Shares"]
        cumulative = float(t_events[t_events.index < first_td].sum())
        for d in trading_dates:
            if d in t_events.index:
                cumulative += t_events[d]
            if cumulative != 0:
                results.append({"Date": d, "Ticker": ticker, "Units": cumulative})

    return pd.DataFrame(results)


def compute_daily_cash(trades: pd.DataFrame, trading_dates: list[date], start_capital: float) -> pd.DataFrame:
    if not trading_dates:
        return pd.DataFrame(columns=["Date", "Cash_Balance"])

    cash_events = trades.groupby("Date")["Signed_Cash"].sum() if not trades.empty else pd.Series(dtype=float)

    balance = start_capital
    if not cash_events.empty:
        balance += float(cash_events[cash_events.index < trading_dates[0]].sum())

    rows: list[dict] = []
    for d in trading_dates:
        if d in cash_events.index:
            balance += cash_events[d]
        rows.append({"Date": d, "Cash_Balance": balance})
    return pd.DataFrame(rows)


def compute_positions(trades: pd.DataFrame, market: pd.DataFrame,
                      reference: pd.DataFrame) -> pd.DataFrame:
    if trades.empty:
        return pd.DataFrame()

    current_units = trades.groupby("Ticker")["Signed_Shares"].sum()
    current_units = current_units[current_units.abs() > 1e-9]
    if current_units.empty:
        return pd.DataFrame()

    avg_cost: dict[str, float] = {}
    for ticker in current_units.index:
        t = trades[trades["Ticker"] == ticker]
        total_cost = (t["Signed_Shares"] * t["Price"] + t["Commission"]).sum()
        total_shares = t["Signed_Shares"].sum()
        avg_cost[ticker] = abs(total_cost / total_shares) if total_shares != 0 else 0

    ref_map = {}
    if not reference.empty:
        for _, r in reference.iterrows():
            ref_map[r["Ticker"]] = r

    latest_prices: dict[str, float] = {}
    day_changes: dict[str, float] = {}
    if not market.empty:
        for ticker in current_units.index:
            t_market = market[market["Ticker"] == ticker].sort_values("Date")
            if t_market.empty:
                continue
            latest_prices[ticker] = float(t_market["Close"].iloc[-1])
            if len(t_market) >= 2:
                prev = float(t_market["Close"].iloc[-2])
                curr = float(t_market["Close"].iloc[-1])
                day_changes[ticker] = (curr / prev - 1) if prev != 0 else 0
            else:
                day_changes[ticker] = 0

    rows = []
    for ticker in sorted(current_units.index):
        units = current_units[ticker]
        ref = ref_map.get(ticker, {})
        last_price = latest_prices.get(ticker, 0)
        rows.append({
            "Ticker": ticker,
            "Company": (ref.get("Name") if isinstance(ref, (dict, pd.Series)) else None) or ticker,
            "Sector": ref.get("Sector", "") if isinstance(ref, (dict, pd.Series)) else "",
            "Region": ref.get("Region", "") if isinstance(ref, (dict, pd.Series)) else "",
            "Units": units,
            "Avg_Cost": avg_cost.get(ticker, 0),
            "Last_Price": last_price,
            "Day_Change_Pct": day_changes.get(ticker, 0),
        })
    # Largest holding first (Wilke ch. 6: sort bars by value). The Positions sheet, Rebalancing
    # and the allocation chart all follow this order; everything else looks rows up by ticker.
    rows.sort(key=lambda r: -r["Units"] * r["Last_Price"])
    return pd.DataFrame(rows)


def _filled_closes(market: pd.DataFrame, trading_dates: list[date]) -> pd.DataFrame:
    """Closes per trading date and ticker; exchanges have different holidays, so the last close carries over."""
    wide = market.pivot_table(index="Date", columns="Ticker", values="Close") if not market.empty else pd.DataFrame()
    return wide.reindex(trading_dates).ffill().bfill()


def fetch_benchmark(ticker: str, base: str, dates: list[date]) -> pd.Series:
    """Benchmark closes on `dates` (holidays carry over); all NaN, with a warning, if unavailable."""
    try:
        hist = yf.download(ticker, start=min(dates), end=max(dates) + pd.Timedelta(days=5),
                           progress=False, auto_adjust=True)["Close"].squeeze()
        if hist.empty:
            raise ValueError("download returned nothing")
        hist.index = hist.index.date
        closes = hist.reindex(sorted(set(hist.index) | set(dates))).ffill().bfill().reindex(dates)
    except Exception as exc:
        print(f"Warning: no benchmark data for {ticker}, benchmark cells stay empty: {exc}")
        return pd.Series(float("nan"), index=dates)
    try:
        currency = str(yf.Ticker(ticker).fast_info["currency"]).upper()
        if currency != base:
            print(f"Warning: benchmark {ticker} is quoted in {currency}, not {base}; no conversion applied")
    except Exception:
        pass  # currency unknown: nothing to compare
    return closes


def _has_benchmark(eq_curve: pd.DataFrame) -> bool:
    return "Benchmark_Close" in eq_curve and eq_curve["Benchmark_Close"].notna().any()


def compute_equity_curve(daily_units: pd.DataFrame, daily_cash: pd.DataFrame,
                         market: pd.DataFrame) -> pd.DataFrame:
    if daily_cash.empty:
        return pd.DataFrame(columns=["Date", "Portfolio_Value", "Cash_Balance"])

    trading_dates = sorted(daily_cash["Date"].unique())

    market_wide = _filled_closes(market, trading_dates)
    units_wide = daily_units.pivot_table(index="Date", columns="Ticker", values="Units", fill_value=0) if not daily_units.empty else pd.DataFrame()

    cash_lookup = dict(zip(daily_cash["Date"], daily_cash["Cash_Balance"]))

    rows: list[dict] = []
    for d in trading_dates:
        pv = 0.0
        if d in units_wide.index and d in market_wide.index:
            u_row = units_wide.loc[d]
            p_row = market_wide.loc[d]
            common = u_row.index.intersection(p_row.index)
            pv = float((u_row[common] * p_row[common]).sum())

        rows.append({
            "Date": d,
            "Portfolio_Value": round(pv, 2),
            "Cash_Balance": round(cash_lookup.get(d, 0), 2),
        })

    return pd.DataFrame(rows)


def _write_daily_units(wb, daily_units: pd.DataFrame) -> None:
    ws = wb["Daily_Units"]
    _clear_sheet(ws)
    rows = [[r["Date"], r["Ticker"], r["Units"]] for _, r in daily_units.iterrows()] if not daily_units.empty else []
    _write_table(ws, "tbl_DailyUnits", ["Date", "Ticker", "Units"], rows)


def _write_daily_cash(wb, daily_cash: pd.DataFrame) -> None:
    ws = wb["Daily_Cash"]
    _clear_sheet(ws)
    rows = [[r["Date"], round(r["Cash_Balance"], 2)] for _, r in daily_cash.iterrows()] if not daily_cash.empty else []
    _write_table(ws, "tbl_DailyCash", ["Date", "Cash_Balance"], rows,
                 number_formats={2: "#,##0.00"})


def _write_positions(wb, positions: pd.DataFrame) -> None:
    ws = wb["Positions"]
    _clear_sheet(ws)

    headers = [
        "Ticker", "Company", "Sector", "Region", "Units", "Avg_Cost", "Last_Price",
        "Day_Change_Pct", "Cost_Basis", "Market_Value", "Unrealized_PnL", "PnL_Pct", "Weight",
    ]
    rows = []
    for row_idx, (_, p) in enumerate(positions.iterrows(), start=2):
        rows.append([
            p["Ticker"], p["Company"], p["Sector"], p["Region"],
            p["Units"], round(p["Avg_Cost"], 4), round(p["Last_Price"], 4),
            p.get("Day_Change_Pct", 0),
            f"=E{row_idx}*F{row_idx}",
            f"=E{row_idx}*G{row_idx}",
            f"=J{row_idx}-I{row_idx}",
            f"=IFERROR(K{row_idx}/I{row_idx},0)",
            f"=IFERROR(J{row_idx}/SUM($J:$J),0)",
        ])

    fmt = {5: "#,##0.00", 6: "#,##0.00", 7: "#,##0.00", 8: "0.00%",
           9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "0.00%", 13: "0.00%"}
    _write_table(ws, "tbl_Positions", headers, rows, number_formats=fmt)

    if rows:
        _apply_pos_neg_cf(ws, ["H", "K", "L"], len(rows) + 1)


def _write_equity_curve(wb, eq_curve: pd.DataFrame) -> None:
    ws = wb["Equity_Curve"]
    _clear_sheet(ws)

    headers = [
        "Date", "Portfolio_Value", "Cash_Balance", "NAV", "Daily_Return",
        "Cumulative_Return", "Peak_NAV", "Drawdown",
        "Benchmark_Close", "Benchmark_Return", "Benchmark_Cumulative",
    ]
    has_bench = _has_benchmark(eq_curve)
    rows = []
    for row_idx, (_, r) in enumerate(eq_curve.iterrows(), start=2):
        # Without benchmark data the three benchmark cells stay empty.
        bench = [r["Benchmark_Close"], f"=IFERROR(I{row_idx}/I{row_idx-1}-1,0)",
                 f"=IFERROR(I{row_idx}/$I$2-1,0)"] if has_bench else [None] * 3
        rows.append([
            r["Date"],
            r["Portfolio_Value"],
            r["Cash_Balance"],
            f"=B{row_idx}+C{row_idx}",
            f"=IFERROR(D{row_idx}/D{row_idx-1}-1,0)",
            f"=IFERROR(D{row_idx}/$D$2-1,0)",
            f"=MAX($D$2:D{row_idx})",
            f"=IFERROR(D{row_idx}/G{row_idx}-1,0)",
            *bench,
        ])

    fmt = {2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00",
           5: "0.00%", 6: "0.00%", 7: "#,##0.00", 8: "0.00%",
           9: "#,##0.00", 10: "0.00%", 11: "0.00%"}
    _write_table(ws, "tbl_EquityCurve", headers, rows, number_formats=fmt)

    if rows:
        _apply_pos_neg_cf(ws, ["E", "F", "H", "J", "K"], len(rows) + 1)


def compute_contribution(trades: pd.DataFrame, market: pd.DataFrame, daily_units: pd.DataFrame,
                         eq_curve: pd.DataFrame, reference: pd.DataFrame) -> pd.DataFrame:
    """Per-ticker PnL = End_Value - Start_Value + Net_Trades, so the PnLs add up to the NAV change."""
    columns = ["Ticker", "Company", "Start_Value", "End_Value", "Net_Trades", "PnL", "Contribution"]
    if eq_curve.empty or daily_units.empty:
        return pd.DataFrame(columns=columns)

    trading_dates = sorted(eq_curve["Date"])
    first, last = trading_dates[0], trading_dates[-1]
    nav_first = eq_curve["Portfolio_Value"].iloc[0] + eq_curve["Cash_Balance"].iloc[0]
    # A ticker without market data has no close: like the equity curve, value it at 0.
    close = _filled_closes(market, trading_dates).reindex(columns=sorted(daily_units["Ticker"].unique())).fillna(0)
    units = daily_units.pivot_table(index="Date", columns="Ticker", values="Units", fill_value=0)
    names = dict(zip(reference["Ticker"], reference["Name"])) if not reference.empty else {}
    # Like Daily_Cash, only trades on trading days after the first one move the NAV.
    later = trades[(trades["Date"] > first) & (trades["Date"] <= last) & trades["Date"].isin(trading_dates)]
    net_trades = later.groupby("Ticker")["Signed_Cash"].sum()

    rows = []
    for ticker in units.columns:
        start = float(units.loc[first, ticker]) * float(close.loc[first, ticker]) if first in units.index else 0.0
        end = float(units.loc[last, ticker]) * float(close.loc[last, ticker]) if last in units.index else 0.0
        net = float(net_trades.get(ticker, 0.0))
        pnl = end - start + net
        rows.append([ticker, names.get(ticker) or ticker, start, end, net, pnl, pnl / nav_first])
    return pd.DataFrame(rows, columns=columns).sort_values("Contribution", ascending=False)


def _write_contribution(wb, contribution: pd.DataFrame) -> None:
    ws = wb["Contribution"]
    _clear_sheet(ws)

    rows = []
    for row_idx, (_, c) in enumerate(contribution.iterrows(), start=2):
        rows.append([
            c["Ticker"], c["Company"], c["Start_Value"], c["End_Value"], c["Net_Trades"],
            f"=D{row_idx}-C{row_idx}+E{row_idx}",
            f"=IFERROR(F{row_idx}/Equity_Curve!$D$2,0)",
        ])

    fmt = {3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00", 6: "#,##0.00", 7: "0.00%"}
    _write_table(ws, "tbl_Contribution", ["Ticker", "Company", "Start_Value", "End_Value", "Net_Trades",
                                         "PnL", "Contribution"], rows, number_formats=fmt)
    if not rows:
        return
    _apply_pos_neg_cf(ws, ["F", "G"], len(rows) + 1)

    # The total sits right below the table, outside it, so sorting and the chart ignore it.
    total_row = len(rows) + 2
    ws.cell(row=total_row, column=1, value="Total").font = KPI_LABEL_FONT
    for col, letter in ((3, "C"), (4, "D"), (5, "E"), (6, "F"), (7, "G")):
        cell = ws.cell(row=total_row, column=col, value=f"=SUM({letter}2:{letter}{total_row - 1})")
        cell.font = KPI_LABEL_FONT
        cell.number_format = fmt[col]


def _write_exposure(wb, sheet: str, table_name: str, dimension: str, positions: pd.DataFrame,
                    exposure: pd.DataFrame) -> None:
    """Look-through exposure: sum of position value x fund weight per bucket."""
    ws = wb[sheet]
    _clear_sheet(ws)

    rows = []
    if not positions.empty and not exposure.empty:
        held = exposure[(exposure["Dimension"] == dimension) & exposure["Ticker"].isin(positions["Ticker"])]
        last = len(positions) + 1
        for row_idx, bucket in enumerate(sorted(held["Bucket"].unique()), start=2):
            rows.append([
                bucket,
                f"=SUMPRODUCT(Positions!$J$2:$J${last},SUMIFS(Reference_Exposure!$D:$D,"
                f"Reference_Exposure!$A:$A,Positions!$A$2:$A${last},"
                f'Reference_Exposure!$B:$B,"{dimension}",Reference_Exposure!$C:$C,A{row_idx}))',
                f"=IFERROR(B{row_idx}/SUM($B:$B),0)",
            ])

    _write_table(ws, table_name, [dimension, "Market_Value", "Weight"], rows,
                 number_formats={2: "#,##0.00", 3: "0.00%"})


def compute_currency_exposure(positions: pd.DataFrame, trades: pd.DataFrame) -> pd.Series:
    """Position value (units x last price, already in base currency) per listing currency."""
    if positions.empty:
        return pd.Series(dtype=float)
    value = positions["Units"] * positions["Last_Price"].round(4)  # Positions stores 4 decimals
    currency = positions["Ticker"].map(_ticker_currencies(trades)).fillna("Unknown")
    return value.groupby(currency).sum().sort_values(ascending=False)


def _write_currency_exposure(wb, by_currency: pd.Series) -> None:
    ws = wb["Currency_Exposure"]
    _clear_sheet(ws)

    rows = [[ccy, float(value), f"=IFERROR(B{row_idx}/SUM($B:$B),0)"]
            for row_idx, (ccy, value) in enumerate(by_currency.items(), start=2)]
    _write_table(ws, "tbl_CurrencyExposure", ["Currency", "Market_Value", "Weight"], rows,
                 number_formats={2: "#,##0.00", 3: "0.00%"})
    ws["E1"] = "Listing currency of each position, valued in base currency (not look-through exposure)"


def _read_targets(wb) -> dict[str, float]:
    """Target weights the user typed into Rebalancing, by ticker; blank or non-numeric cells are skipped."""
    df = _read_table_df(wb, "tbl_Rebalancing")
    if df.empty:
        return {}
    df["Target_Weight"] = pd.to_numeric(df["Target_Weight"], errors="coerce")
    df = df[df["Ticker"].str.strip().astype(bool)].dropna(subset=["Target_Weight"])
    return dict(zip(df["Ticker"], df["Target_Weight"].astype(float)))


def _write_rebalancing(wb, positions: pd.DataFrame, targets: dict[str, float]) -> int:
    """Targets are user input and `_clear_sheet` wipes them, so they are passed in and written back.
    Returns the number of table rows."""
    ws = wb["Rebalancing"]
    _clear_sheet(ws)

    held = positions["Ticker"].tolist() if not positions.empty else []
    tickers = held + sorted(t for t in targets if t not in held)  # saved target, no longer held
    value = "SUM(Positions!$J:$J)"
    rows = []
    for row_idx, ticker in enumerate(tickers, start=2):
        rows.append([
            ticker,
            f"=IFERROR(INDEX(Positions!$M:$M,MATCH(A{row_idx},Positions!$A:$A,0)),0)",
            targets.get(ticker),
            f'=IF(C{row_idx}="","",B{row_idx}-C{row_idx})',
            f'=IF(C{row_idx}="","",(C{row_idx}-B{row_idx})*{value})',
        ])

    _write_table(ws, "tbl_Rebalancing", ["Ticker", "Current_Weight", "Target_Weight", "Drift", "Trade_Value"],
                 rows, number_formats={2: "0.0%", 3: "0.0%", 4: "+0.0%;-0.0%;0.0%", 5: "#,##0.00"})
    ws["G1"] = "Current_Weight = share of invested securities, excluding cash"
    ws["G2"] = "Fill Target_Weight (e.g. 25%); targets should sum to 100%; positive Trade_Value = buy"
    if not rows:
        return 0

    last = len(rows) + 1
    for row_idx in range(2, last + 1):
        ws.cell(row=row_idx, column=3).fill = INPUT_FILL
    # Drift is "" without a target, and Excel ranks text above 0, so CellIsRule would colour it green.
    rng = f"D2:D{last}"
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=["AND(ISNUMBER(D2),D2>0)"], fill=GREEN_FILL, font=GREEN_FONT))
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=["AND(ISNUMBER(D2),D2<0)"], fill=RED_FILL, font=RED_FONT))

    # Total below the table, outside it, like the Contribution total.
    ws.cell(row=last + 1, column=1, value="Targets total").font = KPI_LABEL_FONT
    total = ws.cell(row=last + 1, column=3, value=f"=SUM(C2:C{last})")
    total.font = KPI_LABEL_FONT
    total.number_format = "0.0%"
    return len(rows)


# (Type, Rule, input key, fires when value is ... the limit, number format)
EXIT_RULES = [
    ("Thesis wrong", "Revenue growth y/y, latest quarter", "Revenue_Growth", "<", "0.0%"),
    ("Thesis wrong", "Deferred revenue growth y/y", "Deferred_Revenue_Growth", "<", "0.0%"),
    ("Thesis wrong", "Gross margin, latest quarter", "Gross_Margin", "<", "0.0%"),
    ("Thesis wrong", "Operating margin, last 4 quarters", "Operating_Margin_TTM", "<", "0.0%"),
    ("Thesis wrong", "Next-year EPS estimate, change in 90 days", "EPS_Revision_90d", "<", "+0.0%;-0.0%;0.0%"),
    ("Played out", "Forward P/E (limit = your fair P/E)", "Forward_PE", ">=", "0.0"),
    ("Price stop", "Fall from peak since first held buy", "Fall_From_Peak", ">=", "0.0%"),
]
FIRES_WHEN = {"<": "below limit", ">=": "at or above limit"}


def _read_exit_limits(wb) -> dict[tuple[str, str], float]:
    """Limits the user typed into Exit_Monitor, by (ticker, rule); blank cells are skipped."""
    df = _read_table_df(wb, "tbl_ExitMonitor")
    if df.empty:
        return {}
    df["Limit"] = pd.to_numeric(df["Limit"], errors="coerce")
    df = df.dropna(subset=["Limit"])
    return {(str(t), str(r)): float(v) for t, r, v in zip(df["Ticker"], df["Rule"], df["Limit"])}


def _first_held_buy(trades: pd.DataFrame) -> pd.Series | None:
    """The oldest buy of one ticker that sells have not used up (first in, first out)."""
    lots: list[list] = []  # [trade row, shares left]
    for _, t in trades.sort_values("Date", kind="stable").iterrows():
        if t["Signed_Shares"] > 0:
            lots.append([t, t["Signed_Shares"]])
            continue
        sold = -t["Signed_Shares"]
        while lots and sold > 1e-9:
            used = min(lots[0][1], sold)
            lots[0][1] -= used
            sold -= used
            if lots[0][1] <= 1e-9:
                lots.pop(0)
    return lots[0][0] if lots else None


def compute_exit_inputs(fundamentals: pd.DataFrame, trades: pd.DataFrame, local_market: pd.DataFrame,
                        held: list[str]) -> list[dict[str, Any]]:
    """Rule values per held single stock. Prices stay in the listing currency, like the EPS estimates."""
    if fundamentals.empty:
        return []
    out = []
    for _, f in fundamentals[fundamentals["Ticker"].astype(str).isin(held)].iterrows():
        ticker = f["Ticker"]
        values = {key: (None if pd.isna(f.get(key)) else float(f[key]))
                  for _, _, key, _, _ in EXIT_RULES if key in f}
        closes = local_market[local_market["Ticker"] == ticker].set_index("Date")["Close"].dropna().sort_index()
        last = float(closes.iloc[-1]) if not closes.empty else None
        eps = None if pd.isna(f.get("Forward_EPS")) else float(f["Forward_EPS"])
        values["Forward_PE"] = last / eps if last and eps and eps > 0 else None
        returns = closes.pct_change().dropna().tail(252)
        volatility = float(returns.std() * math.sqrt(252)) if len(returns) >= 20 else None

        buy = _first_held_buy(trades[trades["Ticker"] == ticker])
        # A bootstrap row carries a placeholder date, so the peak since buying is unknown.
        bootstrap = buy is not None and str(buy.get("IB_ExecId", "")).startswith("BOOTSTRAP_")
        peak, peak_date = None, None
        if buy is not None and not bootstrap and last:
            since = closes[closes.index >= buy["Date"]]
            if not since.empty:
                peak, peak_date = float(since.max()), since.idxmax()
                values["Fall_From_Peak"] = 1 - last / peak
        out.append({
            "Ticker": ticker, "values": values, "volatility": volatility, "bootstrap": bootstrap,
            "peak": peak, "peak_date": peak_date, "eps": eps, "quarter_end": f.get("Quarter_End"),
            "target": None if pd.isna(f.get("Analyst_Target")) else float(f["Analyst_Target"]),
        })
    return out


def _exit_note(rule_key: str, stock: dict[str, Any], row_idx: int) -> str | None:
    if rule_key == "Forward_PE":
        target = f"; analyst target {stock['target']:.2f}" if stock["target"] else ""
        if not stock["eps"]:
            return f"No forward EPS estimate{target}"
        return (f'=IF(F{row_idx}="","Fill in your fair P/E{target}",'
                f'"Fair price "&TEXT(F{row_idx}*{stock["eps"]},"0.00")&"{target}")')
    if rule_key == "Fall_From_Peak":
        if stock["bootstrap"]:
            return "Purchase date unknown (bootstrap row): import your IBKR trades first"
        vol = f"; blank limit = annual volatility {stock['volatility']:.1%}" if stock["volatility"] else ""
        peak = f"Peak {stock['peak']:.2f} on {stock['peak_date']}" if stock["peak"] else "No prices since the buy"
        return peak + vol
    if rule_key == "EPS_Revision_90d":
        return "Yahoo consensus for next fiscal year"
    return f"Quarter ending {stock['quarter_end']}" if stock["quarter_end"] else None


def _write_exit_monitor(wb, stocks: list[dict[str, Any]], limits: dict[tuple[str, str], float]) -> None:
    """One row per stock and rule. Limits are user input and `_clear_sheet` wipes them, so they are
    passed in and written back. A rule with a blank limit is off, except the price stop."""
    ws = wb["Exit_Monitor"]
    _clear_sheet(ws)

    rows, formats = [], []
    for stock in stocks:
        for rule_type, rule, key, op, fmt in EXIT_RULES:
            r = len(rows) + 2
            limit = f"F{r}"
            off = f'F{r}=""'
            if key == "Fall_From_Peak" and stock["volatility"]:
                limit, off = f'IF(F{r}="",{stock["volatility"]:.4f},F{r})', "FALSE"
            rows.append([
                stock["Ticker"], rule_type, rule, stock["values"].get(key), FIRES_WHEN[op],
                limits.get((stock["Ticker"], rule)),
                f'=IF(OR(D{r}="",{off}),"",IF(D{r}{op}{limit},"YES","no"))',
                _exit_note(key, stock, r),
            ])
            formats.append(fmt)

    _write_table(ws, "tbl_ExitMonitor", ["Ticker", "Type", "Rule", "Value", "Fires_When", "Limit", "Fires", "Note"],
                 rows)
    ws["J1"] = "Yellow Limit cells are yours: fill one to switch a rule on. Limits survive rebuilds."
    ws["J2"] = "Action: price stop or 2+ thesis-wrong rules = sell all; played out = trim 1/2; 1 thesis-wrong = trim 1/3"
    if not rows:
        return

    last = len(rows) + 1
    for row_idx, fmt in enumerate(formats, start=2):
        ws.cell(row=row_idx, column=4).number_format = fmt
        ws.cell(row=row_idx, column=6).number_format = fmt
        ws.cell(row=row_idx, column=6).fill = INPUT_FILL
    ws.conditional_formatting.add(f"G2:G{last}", FormulaRule(formula=['G2="YES"'], fill=RED_FILL, font=RED_FONT))

    # Suggested action per stock below the table, outside it, like the Contribution total.
    for i, stock in enumerate(stocks):
        row_idx = last + 2 + i

        def fired(rule_type: str) -> str:
            return f'COUNTIFS($A$2:$A${last},"{stock["Ticker"]}",$B$2:$B${last},"{rule_type}",$G$2:$G${last},"YES")'

        ws.cell(row=row_idx, column=1, value=stock["Ticker"]).font = KPI_LABEL_FONT
        ws.cell(row=row_idx, column=2, value="Suggested action").font = KPI_LABEL_FONT
        action = ws.cell(row=row_idx, column=3, value=(
            f'=IF(OR({fired("Price stop")}>0,{fired("Thesis wrong")}>=2),"Sell all",'
            f'IF({fired("Played out")}>0,"Trim 1/2",IF({fired("Thesis wrong")}=1,"Trim 1/3","Hold")))'))
        action.font = KPI_LABEL_FONT
    actions = f"C{last + 2}:C{last + 1 + len(stocks)}"
    ws.conditional_formatting.add(actions, FormulaRule(formula=[f'C{last + 2}<>"Hold"'], fill=RED_FILL, font=RED_FONT))
    ws.conditional_formatting.add(actions, FormulaRule(formula=[f'C{last + 2}="Hold"'], fill=GREEN_FILL, font=GREEN_FONT))


def compute_total_commissions(trades: pd.DataFrame, eq_curve: pd.DataFrame) -> float:
    """Commissions that move the NAV: same trades as Net_Trades in compute_contribution."""
    if eq_curve.empty or trades.empty:
        return 0.0
    trading_dates = sorted(eq_curve["Date"])
    first, last = trading_dates[0], trading_dates[-1]
    later = trades[(trades["Date"] > first) & (trades["Date"] <= last) & trades["Date"].isin(trading_dates)]
    return float(later["Commission"].sum())


def _write_dashboard(wb, eq_curve: pd.DataFrame, positions: pd.DataFrame,
                     market: pd.DataFrame, contribution: pd.DataFrame, commissions: float,
                     bench_ticker: str, drift_rows: int) -> None:
    ws = wb["Dashboard"]
    _clear_sheet(ws, max_col_override=30)
    ws.delete_rows(1, ws.max_row)  # also drops cell styles left by an older layout
    ws.column_dimensions.clear()
    ws._charts.clear()

    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.freeze_panes = "A3"
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 4

    ws.merge_cells("B2:E2")
    ws["B2"] = "Portfolio Dashboard"
    ws["B2"].font = TITLE_FONT
    ws["B2"].alignment = Alignment(horizontal="left")

    # Risk KPIs use daily returns from row 3 on: row 2 has no prior day, its 0 is not a return.
    last_eq_row = len(eq_curve) + 1
    ret = f"Equity_Curve!$E$3:$E${last_eq_row}"
    total_ret = f"Equity_Curve!$F${last_eq_row}"

    kpis = [
        ("NAV", '=IFERROR(LOOKUP(2,1/(Equity_Curve!$D:$D<>""),Equity_Curve!$D:$D),0)', "#,##0.00"),
        ("Total Return", '=IFERROR(LOOKUP(2,1/(Equity_Curve!$F:$F<>""),Equity_Curve!$F:$F),0)', SIGNED_PCT),
        ("Daily Return", '=IFERROR(LOOKUP(2,1/(Equity_Curve!$E:$E<>""),Equity_Curve!$E:$E),0)', SIGNED_PCT),
        ("Volatility (Ann.)", f"=IFERROR(STDEV({ret})*SQRT(252),0)", "0.00%"),
        (
            "Sharpe Ratio",
            f"=IFERROR((AVERAGE({ret})*252-RiskFreeRate)"
            f"/(STDEV({ret})*SQRT(252)),0)",
            "0.00",
        ),
        (
            # Downside deviation: target 0, sqrt(mean of squared negative returns over all days).
            "Sortino (target 0)",
            f"=IFERROR((AVERAGE({ret})*252-RiskFreeRate)"
            f"/(SQRT(SUMPRODUCT(({ret}<0)*{ret}^2)/COUNT({ret}))*SQRT(252)),0)",
            "0.00",
        ),
        ("Max Drawdown", "=IFERROR(MIN(Equity_Curve!$H:$H),0)", "0.00%"),
        (
            "Calmar Ratio",
            f"=IFERROR(((1+{total_ret})^(252/COUNT({ret}))-1)/ABS(MIN(Equity_Curve!$H:$H)),0)",
            "0.00",
        ),
        ("VaR (95% Daily)", "=IFERROR(PERCENTILE(Equity_Curve!$E:$E,0.05),0)", "0.00%"),
        ('# Positions', '=COUNTIF(Positions!$E:$E,">0")', "0"),
        # Text headers and the "" of an empty table add nothing to the SUMIF.
        ("Non-Base Currency", '=SUMIF(Currency_Exposure!$A:$A,"<>"&BaseCcy,Currency_Exposure!$C:$C)', "0.00%"),
    ]
    # Drag = commissions / starting NAV. Total Commissions lands on row 4 + len(kpis).
    kpis += [
        ("Total Commissions", commissions, "#,##0.00"),
        ("Commission Drag", f"=IFERROR(C{4 + len(kpis)}/Equity_Curve!$D$2,0)", "0.00%"),
    ]
    # Beta = slope of portfolio on benchmark daily returns; Alpha (Jensen, annualised) reads the Beta cell.
    bench_ret = f"Equity_Curve!$J$3:$J${last_eq_row}"
    beta_cell = f"C{4 + len(kpis) + 2}"
    rf_daily = "RiskFreeRate/252"
    kpis += [
        ("Benchmark", bench_ticker, "@"),
        ("Benchmark Return", f'=IF(COUNT({bench_ret})=0,"n/a",Equity_Curve!$K${last_eq_row})', SIGNED_PCT),
        ("Beta", f'=IFERROR(SLOPE({ret},{bench_ret}),"n/a")', "0.00"),
        (
            "Alpha (Ann.)",
            f'=IFERROR((AVERAGE({ret})-{rf_daily}-{beta_cell}*(AVERAGE({bench_ret})-{rf_daily}))*252,"n/a")',
            SIGNED_PCT,
        ),
        ("Start Date", "=StartDate", "@"),
    ]

    for idx, (label, formula, fmt) in enumerate(kpis):
        row = 4 + idx
        ws.cell(row=row, column=2, value=label).font = KPI_LABEL_FONT
        val_cell = ws.cell(row=row, column=3, value=formula)
        val_cell.font = KPI_VALUE_FONT
        val_cell.number_format = fmt

    for label in ("Total Return", "Daily Return"):
        cell = ws.cell(row=4 + [k[0] for k in kpis].index(label), column=3)
        ws.conditional_formatting.add(cell.coordinate, CellIsRule(operator="greaterThan", formula=["0"], font=GREEN_FONT))
        ws.conditional_formatting.add(cell.coordinate, CellIsRule(operator="lessThan", formula=["0"], font=RED_FONT))

    matrix_last_row = _write_correlation_matrix(ws, market, start_col=5, start_row=4)
    # No separate NAV chart: its line is the portfolio's cumulative return, rescaled.
    return_row = max(4 + len(kpis) - 1, matrix_last_row) + 2
    _write_return_chart(wb, ws, eq_curve, bench_ticker, anchor_row=return_row)
    allocation_row = return_row + _rows_for(RETURN_CHART_HEIGHT_CM) + 1
    _write_allocation_chart(wb, ws, positions, allocation_row)
    # Start in column E: B-D are too narrow/wide for a month grid.
    monthly_row = allocation_row + _rows_for(_hbar_height(len(positions))) + 1
    _write_monthly_returns(ws, eq_curve, start_col=5, start_row=monthly_row)
    # The grid takes a title row, a header row and one row per year; leave one blank row below it.
    years = len(compute_monthly_returns(eq_curve)) if not eq_curve.empty else 0
    contribution_row = monthly_row + 2 + years + 1
    _write_contribution_chart(wb, ws, contribution, anchor_row=contribution_row)
    contribution_rows = _rows_for(_hbar_height(len(contribution))) if not contribution.empty else 0
    # The drift chart is only drawn when targets exist.
    if drift_rows:
        _write_drift_chart(wb, ws, drift_rows, anchor_row=contribution_row + contribution_rows + 1)


def compute_monthly_returns(eq_curve: pd.DataFrame) -> pd.DataFrame:
    """Years x months (1..12) of NAV returns plus a compounded "Year" column."""
    nav = (eq_curve["Portfolio_Value"] + eq_curve["Cash_Balance"]).set_axis(pd.to_datetime(eq_curve["Date"]))
    month_end = nav.groupby(nav.index.to_period("M")).last()
    # Each month is measured from the previous month-end; the first month from the first NAV row.
    monthly = month_end / month_end.shift(1).fillna(nav.iloc[0]) - 1
    grid = monthly.groupby([monthly.index.year, monthly.index.month]).first().unstack()
    grid = grid.reindex(columns=range(1, 13))
    grid["Year"] = (1 + monthly).groupby(monthly.index.year).prod() - 1
    return grid


def _write_monthly_returns(ws, eq_curve: pd.DataFrame, start_col: int, start_row: int) -> None:
    if eq_curve.empty:
        return
    grid = compute_monthly_returns(eq_curve)
    last_date = pd.to_datetime(eq_curve["Date"]).max()

    ws.cell(row=start_row, column=start_col, value="Monthly Returns").font = KPI_LABEL_FONT
    note = f"Year: months compounded, own colour scale. Data through {last_date.day} {last_date:%b %Y}."
    ws.cell(row=start_row, column=start_col + 2, value=note).font = Font(name="Segoe UI", size=10, color="595959")

    # Columns: year label | Jan..Dec | narrow blank spacer | Year. The spacer sets the Year column apart.
    first_row, last_row = start_row + 2, start_row + 1 + len(grid)
    year_col = start_col + 14
    spacer = get_column_letter(start_col + 13)
    headers = {start_col + 1 + i: m for i, m in enumerate(
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"])}
    headers[year_col] = "Year"
    for col, label in headers.items():
        cell = ws.cell(row=start_row + 1, column=col, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    for ri, (year, row) in enumerate(grid.iterrows()):
        ws.cell(row=first_row + ri, column=start_col, value=int(year)).font = Font(name="Segoe UI", bold=True, size=10)
        for col, val in zip(list(headers), row):
            if pd.notna(val):
                cell = ws.cell(row=first_row + ri, column=col, value=float(val))
                cell.number_format = "0.0%"

    # Fixed scales, symmetric around 0, so a colour means the same on every rebuild.
    # Months saturate at +-6 %; years at +-20 % (about sqrt(12) times the monthly range).
    def diverging(limit: float) -> ColorScaleRule:
        return ColorScaleRule(
            start_type="num", start_value=-limit, start_color=NEG_COLOR,
            mid_type="num", mid_value=0, mid_color=MID_COLOR,
            end_type="num", end_value=limit, end_color=POS_COLOR,
        )
    ws.conditional_formatting.add(
        f"{get_column_letter(start_col + 1)}{first_row}:{get_column_letter(start_col + 12)}{last_row}", diverging(0.06))
    year_letter = get_column_letter(year_col)
    ws.conditional_formatting.add(f"{year_letter}{first_row}:{year_letter}{last_row}", diverging(0.20))

    for col in headers:
        letter = get_column_letter(col)
        ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0, 9)
    ws.column_dimensions[spacer].width = 2


def _write_correlation_matrix(ws, market: pd.DataFrame,
                              start_col: int, start_row: int) -> int:
    """Write the matrix and return the last row it occupies."""
    ws.cell(row=start_row - 1, column=start_col, value="Correlation Matrix").font = KPI_LABEL_FONT
    ws.cell(row=start_row - 1, column=start_col + 2, value="Daily returns")

    if market.empty:
        return start_row - 1

    wide = market.pivot_table(index="Date", columns="Ticker", values="Close")
    if wide.shape[1] < 2:
        return start_row - 1

    returns = wide.pct_change().dropna()
    if returns.empty:
        return start_row - 1

    corr = returns.corr()
    n = len(corr)
    # Order by mean correlation with the others: the diversifiers end up in the bottom rows.
    tickers = list(((corr.sum() - 1) / (n - 1)).sort_values(ascending=False, kind="stable").index)
    corr = corr.loc[tickers, tickers]
    # Lower triangle only: the upper one repeats it and the diagonal is always 1.
    rows, cols = tickers[1:], tickers[:-1]

    for ci, t in enumerate(cols):
        cell = ws.cell(row=start_row, column=start_col + 1 + ci, value=t)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    for ri, t_row in enumerate(rows):
        ws.cell(row=start_row + 1 + ri, column=start_col, value=t_row).font = Font(name="Segoe UI", bold=True, size=10)
        for ci, t_col in enumerate(cols[:ri + 1]):
            cell = ws.cell(row=start_row + 1 + ri, column=start_col + 1 + ci,
                           value=round(float(corr.loc[t_row, t_col]), 2))
            cell.number_format = "0.00"
            cell.alignment = Alignment(horizontal="center")

    rng = (f"{get_column_letter(start_col + 1)}{start_row + 1}:"
           f"{get_column_letter(start_col + len(cols))}{start_row + len(rows)}")
    ws.conditional_formatting.add(
        rng,
        ColorScaleRule(
            start_type="num", start_value=-1, start_color=NEG_COLOR,
            mid_type="num", mid_value=0, mid_color=MID_COLOR,
            end_type="num", end_value=1, end_color=POS_COLOR,
        ),
    )

    ws.column_dimensions[get_column_letter(start_col)].width = max(len(t) for t in rows) + 3
    for ci in range(start_col + 1, start_col + len(cols) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = max(
            ws.column_dimensions[get_column_letter(ci)].width or 0, 9,
        )
    return start_row + len(rows)


def _hbar_height(num_rows: int) -> float:
    return max(8, 1 + 0.8 * num_rows)


def _hbar_chart(title: str, num_rows: int) -> BarChart:
    """Horizontal bars, first row on top, each bar labelled with its value instead of a value axis."""
    chart = BarChart()
    chart.type = "bar"
    chart.title = title
    chart.style = 10
    chart.width = 18
    chart.height = _hbar_height(num_rows)
    chart.legend = None
    chart.varyColors = False
    chart.gapWidth = 60
    chart.x_axis.scaling.orientation = "maxMin"  # first row on top
    chart.x_axis.delete = False
    chart.x_axis.tickLblPos = "low"  # tickers stay left of the bars when values go negative
    chart.y_axis.delete = True  # the labels carry the values (Wilke ch. 6, 23)
    chart.y_axis.majorGridlines = None
    return chart


def _bar_series(chart: BarChart, values, tickers, color: str, num_fmt: str | None = None):
    chart.add_data(values, titles_from_data=True)
    chart.set_categories(tickers)
    series = chart.series[0]
    series.graphicalProperties.solidFill = color
    series.graphicalProperties.line.noFill = True
    # Every flag set: LibreOffice treats an unset flag as on.
    series.dLbls = DataLabelList(showVal=True, dLblPos="outEnd", numFmt=num_fmt, showSerName=False,
                                 showCatName=False, showLegendKey=False, showPercent=False,
                                 showBubbleSize=False, showLeaderLines=False)
    return series


def _write_allocation_chart(wb, ws, positions: pd.DataFrame, anchor_row: int) -> None:
    if positions.empty:
        return

    # Sorted bars, not a pie: 9 shares of very different size compare better by length (Wilke ch. 10).
    # Positions is sorted largest first, so the plain range is already in order.
    p_ws = wb["Positions"]
    n = len(positions)
    chart = _hbar_chart("Portfolio Allocation (excl. cash)", n)
    chart.y_axis.scaling.min = 0
    # M = Weight, the share the pie showed; A = Ticker.
    _bar_series(chart, ChartRef(p_ws, min_col=13, min_row=1, max_row=n + 1),
                ChartRef(p_ws, min_col=1, min_row=2, max_row=n + 1), PORTFOLIO_COLOR)
    ws.add_chart(chart, f"B{anchor_row}")


def _write_contribution_chart(wb, ws, contribution: pd.DataFrame, anchor_row: int) -> None:
    if contribution.empty:
        return

    c_ws = wb["Contribution"]
    n = len(contribution)
    chart = _hbar_chart("Contribution to Return", n)
    # G = Contribution, A = Ticker.
    series = _bar_series(chart, ChartRef(c_ws, min_col=7, min_row=1, max_row=n + 1),
                         ChartRef(c_ws, min_col=1, min_row=2, max_row=n + 1), POS_COLOR)
    series.invertIfNegative = False
    # The sheet holds formulas of build-time data, so the sign comes from the frame (same row order).
    for idx, value in enumerate(contribution["Contribution"].to_numpy()):
        if value < 0:
            point = DataPoint(idx=idx)
            point.graphicalProperties.solidFill = NEG_COLOR
            point.graphicalProperties.line.noFill = True
            series.dPt.append(point)
    ws.add_chart(chart, f"B{anchor_row}")


def _write_return_chart(wb, ws, eq_curve: pd.DataFrame, bench_ticker: str, anchor_row: int) -> None:
    """Cumulative return of the portfolio, and of the benchmark when it could be fetched."""
    if eq_curve.empty:
        return

    eq_ws = wb["Equity_Curve"]
    last = len(eq_curve) + 1
    chart = LineChart()
    chart.title = "Cumulative Return"
    chart.style = 10
    chart.width = 32
    chart.height = RETURN_CHART_HEIGHT_CM
    chart.legend = None  # each line is labelled at its right end (Wilke ch. 13)
    # A date axis labels every third month instead of all trading days (Wilke ch. 3, 13).
    chart.x_axis = DateAxis(crossAx=100, majorTimeUnit="months", majorUnit=3, numFmt="mmm yy",
                            delete=False, axPos="b", tickLblPos="low", majorTickMark="out")
    # The x axis crosses y at 0, so its line doubles as the 0 % reference (Wilke ch. 3).
    chart.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="595959"))
    chart.y_axis.crossAx = 500
    chart.y_axis.delete = False
    chart.y_axis.numFmt = "0%"
    chart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill=GRID_COLOR)))

    # Benchmark first, so the portfolio is drawn on top; grey context, blue highlight (ch. 4, 23).
    # K = Benchmark_Cumulative, F = Cumulative_Return.
    lines = [(11, bench_ticker, CONTEXT_COLOR, 19050)] if _has_benchmark(eq_curve) else []
    lines.append((6, "Portfolio", PORTFOLIO_COLOR, 28575))
    flags = dict(showVal=False, showCatName=False, showLegendKey=False, showPercent=False, showBubbleSize=False)
    for col, name, color, width in lines:
        s = Series(ChartRef(eq_ws, min_col=col, min_row=2, max_row=last), title=name)
        s.smooth = False
        s.marker.symbol = "none"
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = width
        s.dLbls = DataLabelList(dLbl=[DataLabel(idx=last - 2, showSerName=True, dLblPos="r", **flags)],
                                showSerName=False, **flags)
        chart.series.append(s)
    chart.set_categories(ChartRef(eq_ws, min_col=1, min_row=2, max_row=last))
    ws.add_chart(chart, f"B{anchor_row}")


def _write_drift_chart(wb, ws, num_rows: int, anchor_row: int) -> None:
    r_ws = wb["Rebalancing"]
    chart = _hbar_chart("Drift from Target (+ = overweight)", num_rows)
    # Grey, not blue/red: drift is a live formula on user-edited targets, so build-time sign colours
    # would go stale; blue would also read as "positive". Direction and signed label show the sign.
    # The empty zero section hides "0.0%" for a ticker without a target. D = Drift, A = Ticker.
    _bar_series(chart, ChartRef(r_ws, min_col=4, min_row=1, max_row=num_rows + 1),
                ChartRef(r_ws, min_col=1, min_row=2, max_row=num_rows + 1), CONTEXT_COLOR,
                num_fmt="+0.0%;-0.0%;")
    ws.add_chart(chart, f"B{anchor_row}")


# Sheets the readable sheets are calculated from; hidden so readers see only results.
HELPER_SHEETS = ["Trade_Log", "Market_Data", "Daily_Units", "Daily_Cash", "Equity_Curve",
                 "Reference_Data", "Reference_Exposure", "Fundamentals"]


def _hide_helper_sheets(wb) -> None:
    for ws in wb.worksheets:
        if ws.title in HELPER_SHEETS:
            ws.sheet_state = "hidden"
        ws.sheet_view.tabSelected = False
    wb.active = wb["Dashboard"]  # Excel needs the active sheet to be visible
    wb.active.sheet_view.tabSelected = True


def main() -> None:
    args = parse_args()
    workbook_path = Path(args.workbook)
    if not workbook_path.exists():
        raise FileNotFoundError(f"Workbook not found: {workbook_path}")

    wb = load_workbook(workbook_path)

    start_capital = float(_read_setting(wb, "Start Capital", 100000))

    raw_trades = _read_table_df(wb, "tbl_TradeLog")
    raw_market = _read_table_df(wb, "tbl_MarketData")
    raw_reference = _read_table_df(wb, "tbl_ReferenceData")
    exposure = _read_table_df(wb, "tbl_ReferenceExposure")
    targets = _read_targets(wb)  # read before the sheet is rebuilt
    exit_limits = _read_exit_limits(wb)  # likewise
    fundamentals = _read_table_df(wb, "tbl_Fundamentals")

    trades = _prepare_trades(raw_trades)
    market = _prepare_market(raw_market)
    local_market = market.copy()  # listing currency, to compare with EPS estimates
    base = str(_read_setting(wb, "Base Currency", "USD")).upper()
    convert_to_base(trades, market, base)
    reference = _prepare_reference(raw_reference)

    if trades.empty:
        print("Trade_Log is empty, writing empty analytics sheets")

    trading_dates = sorted(market["Date"].unique()) if not market.empty else []

    daily_units = compute_daily_units(trades, trading_dates)
    daily_cash = compute_daily_cash(trades, trading_dates, start_capital)
    positions = compute_positions(trades, market, reference)
    eq_curve = compute_equity_curve(daily_units, daily_cash, market)
    bench_ticker = str(_read_setting(wb, "Benchmark", "URTH")).strip().upper()
    if not eq_curve.empty:
        eq_curve["Benchmark_Close"] = fetch_benchmark(bench_ticker, base, list(eq_curve["Date"])).to_numpy()
    contribution = compute_contribution(trades, market, daily_units, eq_curve, reference)
    by_currency = compute_currency_exposure(positions, trades)
    commissions = compute_total_commissions(trades, eq_curve)

    _write_daily_units(wb, daily_units)
    _write_daily_cash(wb, daily_cash)
    _write_positions(wb, positions)
    _write_equity_curve(wb, eq_curve)
    _write_exposure(wb, "Sector_Exposure", "tbl_SectorExposure", "Sector", positions, exposure)
    _write_exposure(wb, "Geographic_Exposure", "tbl_GeoExposure", "Region", positions, exposure)
    if "Contribution" not in wb.sheetnames:
        wb.create_sheet("Contribution", wb.sheetnames.index("Geographic_Exposure") + 1)
    _write_contribution(wb, contribution)
    if "Currency_Exposure" not in wb.sheetnames:
        wb.create_sheet("Currency_Exposure", wb.sheetnames.index("Geographic_Exposure") + 1)
    _write_currency_exposure(wb, by_currency)
    if "Rebalancing" not in wb.sheetnames:
        wb.create_sheet("Rebalancing", wb.sheetnames.index("Currency_Exposure") + 1)
    rebalancing_rows = _write_rebalancing(wb, positions, targets)
    if "Exit_Monitor" not in wb.sheetnames:
        wb.create_sheet("Exit_Monitor", wb.sheetnames.index("Rebalancing") + 1)
    held = positions["Ticker"].tolist() if not positions.empty else []
    _write_exit_monitor(wb, compute_exit_inputs(fundamentals, trades, local_market, held), exit_limits)
    drift_rows = rebalancing_rows if targets else 0  # no chart without a target
    _write_dashboard(wb, eq_curve, positions, market, contribution, commissions, bench_ticker, drift_rows)
    _hide_helper_sheets(wb)

    wb.save(workbook_path)
    n_dates = len(trading_dates)
    n_tickers = len(positions) if not positions.empty else 0
    print(f"Analytics rebuilt: {n_tickers} positions, {n_dates} trading days -> {workbook_path}")


if __name__ == "__main__":
    main()
