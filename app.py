"""
GrowwLens — upload trades (CSV or Excel), visualize every symbol together with price lines and buy/sell markers.

Run: streamlit run app.py

Dependencies: streamlit pandas yfinance plotly openpyxl (and xlrd for legacy .xls)
"""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st
import yfinance as yf

REQUIRED_COLUMNS = {"symbol", "date", "type", "price", "quantity"}

# Display: Indian market trades and Yahoo India listings quote in INR.
CURRENCY_LABEL = "INR"
CURRENCY_SYMBOL = "₹"

_UPLOAD_EXCEL_SUFFIXES = (".xlsx", ".xlsm")
_UPLOAD_LEGACY_EXCEL_SUFFIX = ".xls"

# Groww "Stocks order history" Excel: preamble rows, then a header row with these labels.
_GROWW_ORDER_HISTORY_MARKERS = frozenset(
    {
        "symbol",
        "type",
        "quantity",
        "value",
        "execution date and time",
        "order status",
    }
)


def _upload_is_excel(uploaded_file: Any) -> bool:
    name = (getattr(uploaded_file, "name", "") or "").lower()
    return name.endswith(_UPLOAD_EXCEL_SUFFIXES + (_UPLOAD_LEGACY_EXCEL_SUFFIX,))


def _excel_engine_for_upload(uploaded_file: Any) -> str:
    name = (getattr(uploaded_file, "name", "") or "").lower()
    return "xlrd" if name.endswith(_UPLOAD_LEGACY_EXCEL_SUFFIX) else "openpyxl"


def _read_uploaded_file(uploaded_file: Any) -> pd.DataFrame:
    """Load the first sheet / table from CSV or Excel (Groww and similar exports)."""
    name = (getattr(uploaded_file, "name", "") or "").lower()
    if name.endswith(_UPLOAD_EXCEL_SUFFIXES):
        return pd.read_excel(uploaded_file, engine="openpyxl")
    if name.endswith(_UPLOAD_LEGACY_EXCEL_SUFFIX):
        return pd.read_excel(uploaded_file, engine="xlrd")
    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)
    return pd.read_csv(uploaded_file)


def _row_cell_tokens(row: pd.Series) -> set[str]:
    out: set[str] = set()
    for x in row:
        if pd.isna(x):
            continue
        s = str(x).strip().lower()
        if s:
            out.add(s)
    return out


def _header_names_from_row(row: pd.Series) -> list[str]:
    names: list[str] = []
    for j, x in enumerate(row):
        if pd.isna(x) or str(x).strip() == "":
            names.append(f"_col{j}")
        else:
            names.append(str(x).strip().lower())
    return names


def _persisted_trades_path() -> Path:
    return Path(__file__).resolve().parent / ".growwlens_saved_trades.csv"


def save_persisted_trades(df: pd.DataFrame) -> None:
    path = _persisted_trades_path()
    df.to_csv(path, index=False)


def load_persisted_trades() -> pd.DataFrame | None:
    path = _persisted_trades_path()
    if not path.exists():
        return None

    try:
        df = pd.read_csv(path, parse_dates=["date"])
    except Exception:
        return None

    if df.empty or not REQUIRED_COLUMNS <= set(df.columns):
        return None

    df["symbol"] = df["symbol"].astype(str).str.strip().str.upper()
    df["type"] = df["type"].astype(str).str.strip().str.upper()
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    df["price"] = pd.to_numeric(df["price"], errors="coerce")
    df["quantity"] = pd.to_numeric(df["quantity"], errors="coerce")
    df = df.loc[~(df["date"].isna() | df["price"].isna() | df["quantity"].isna())].copy()
    df = df.loc[df["type"].isin({"BUY", "SELL"})].copy()
    if df.empty:
        return None

    df["quantity"] = df["quantity"].astype(int)
    return df.reset_index(drop=True)


def _read_groww_stocks_order_history(uploaded_file: Any) -> pd.DataFrame | None:
    """
    Groww app stock order history .xlsx: metadata on top, then columns including
    Symbol, Type, Quantity, Value, Execution date and time, Order status.
    Per-share price is Value / Quantity.
    """
    if not _upload_is_excel(uploaded_file):
        return None
    engine = _excel_engine_for_upload(uploaded_file)
    if hasattr(uploaded_file, "seek"):
        uploaded_file.seek(0)
    try:
        headless = pd.read_excel(uploaded_file, header=None, engine=engine)
    except Exception:
        return None

    header_idx: int | None = None
    scan = min(50, len(headless))
    for i in range(scan):
        if _GROWW_ORDER_HISTORY_MARKERS <= _row_cell_tokens(headless.iloc[i]):
            header_idx = i
            break
    if header_idx is None:
        return None

    names = _header_names_from_row(headless.iloc[header_idx])
    body = headless.iloc[header_idx + 1 :].copy()
    if body.empty:
        return None
    ncols = min(len(names), body.shape[1])
    body = body.iloc[:, :ncols].copy()
    body.columns = names[:ncols]

    need = {"symbol", "type", "quantity", "value", "execution date and time", "order status"}
    if not need <= set(body.columns):
        return None

    body = body.dropna(how="all")
    st = body["order status"].astype(str).str.strip().str.lower()
    body = body.loc[st == "executed"].copy()
    if body.empty:
        return None

    qty = pd.to_numeric(body["quantity"], errors="coerce")
    val = pd.to_numeric(body["value"], errors="coerce")
    ts_raw = body["execution date and time"].astype(str).str.strip()
    dt = pd.to_datetime(ts_raw, format="%d-%m-%Y %I:%M %p", errors="coerce")
    miss = dt.isna()
    if miss.any():
        dt = dt.copy()
        dt.loc[miss] = pd.to_datetime(ts_raw.loc[miss], dayfirst=True, errors="coerce")
    sym = body["symbol"].astype(str).str.strip().str.upper()
    typ = body["type"].astype(str).str.strip().str.upper()

    out = pd.DataFrame(
        {
            "symbol": sym,
            "date": dt,
            "type": typ,
            "price": val / qty.replace(0, pd.NA),
            "quantity": qty,
        }
    )
    return out


def load_data(uploaded_file: Any) -> tuple[pd.DataFrame | None, str | None]:
    """
    Parse an uploaded CSV or Excel file into a normalized DataFrame.
    Supports a simple CSV/Excel with columns symbol, date, type, price, quantity,
    or a Groww "Stocks order history" Excel export (Value → per-share price).
    Returns (df, error_message). On success error_message is None.
    """
    if uploaded_file is None:
        return None, None

    try:
        raw = _read_uploaded_file(uploaded_file)
    except Exception as exc:
        return None, f"Could not read file: {exc}"

    if raw.empty:
        return None, "The file has no rows (first sheet is empty)."

    raw.columns = [str(c).strip().lower() for c in raw.columns]
    missing = REQUIRED_COLUMNS - set(raw.columns)
    if missing:
        groww_df = _read_groww_stocks_order_history(uploaded_file)
        if groww_df is None:
            hint = ""
            if _upload_is_excel(uploaded_file):
                hint = (
                    " For Groww stock order history Excel, use the export that includes "
                    "Symbol, Type, Quantity, Value, Execution date and time, and Order status."
                )
            return None, f"Missing required columns: {', '.join(sorted(missing))}.{hint}"
        raw = groww_df

    df = raw[list(REQUIRED_COLUMNS)].copy()
    df["symbol"] = df["symbol"].astype(str).str.strip().str.upper()
    df["type"] = df["type"].astype(str).str.strip().str.upper()

    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    bad_dates = df["date"].isna()
    if bad_dates.all():
        return None, "No valid dates found in the 'date' column (expected YYYY-MM-DD)."
    if bad_dates.any():
        df = df.loc[~bad_dates].copy()

    for col in ("price", "quantity"):
        df[col] = pd.to_numeric(df[col], errors="coerce")
    bad_nums = df["price"].isna() | df["quantity"].isna()
    if bad_nums.any():
        df = df.loc[~bad_nums].copy()

    if df.empty:
        return None, "No valid rows after parsing dates and numeric fields."

    valid_types = {"BUY", "SELL"}
    df = df[df["type"].isin(valid_types)].copy()
    if df.empty:
        return None, "No rows with type BUY or SELL."

    df["quantity"] = df["quantity"].astype(int)
    df = df.sort_values("date").reset_index(drop=True)
    return df, None


def _yahoo_ticker_candidates(user_symbol: str) -> list[str]:
    """Map broker symbols (e.g. Groww) to Yahoo tickers — NSE/BSE suffixes usually required."""
    s = user_symbol.strip().upper()
    if not s:
        return []
    if "." in s:
        return [s]
    return [f"{s}.NS", f"{s}.BO", s]


def _normalize_yahoo_history_df(hist: pd.DataFrame) -> pd.DataFrame:
    hist = hist.reset_index()
    date_col = "Date" if "Date" in hist.columns else hist.columns[0]
    hist = hist.rename(columns={date_col: "date"})
    _dt = pd.to_datetime(hist["date"])
    if getattr(_dt.dtype, "tz", None) is not None:
        _dt = _dt.dt.tz_convert("UTC").dt.tz_localize(None)
    hist["date"] = _dt
    return hist


def _try_yahoo_history(yahoo_symbol: str, start: date, end: date) -> pd.DataFrame | None:
    """One Yahoo download attempt; normalized columns or None."""
    try:
        end_exclusive = pd.Timestamp(end) + pd.Timedelta(days=1)
        hist = yf.Ticker(yahoo_symbol).history(
            start=start.isoformat(),
            end=end_exclusive.date().isoformat(),
            auto_adjust=True,
        )
    except Exception:
        return None

    if hist is None or hist.empty or "Close" not in hist.columns:
        return None
    return _normalize_yahoo_history_df(hist)


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_price_data(symbol: str, start: date, end: date) -> tuple[pd.DataFrame | None, str | None, str | None]:
    """Download OHLCV from Yahoo Finance. Tries .NS then .BO then plain symbol."""
    if not symbol:
        return None, "No symbol selected.", None

    tried: list[str] = []
    for ysym in _yahoo_ticker_candidates(symbol):
        df = _try_yahoo_history(ysym, start, end)
        tried.append(ysym)
        if df is not None:
            return df, None, ysym

    return (
        None,
        f"No price data for “{symbol}” in the selected range (tried Yahoo: {', '.join(tried)}).",
        None,
    )


def close_for_chart_axis(trades_df: pd.DataFrame, price_df: pd.DataFrame) -> pd.Series:
    """
    Y-values for trade markers so they sit on the Close line (same visual scale as the chart).

    Uses linear interpolation on the downloaded series so non-trading days (e.g. holidays)
    align with the segment Plotly draws between surrounding sessions.
    Falls back to the trade's CSV price if there is no price history.
    """
    if trades_df.empty or price_df is None or price_df.empty or "Close" not in price_df.columns:
        return trades_df["price"].copy()

    p = price_df.sort_values("date").drop_duplicates(subset=["date"], keep="last")
    px = pd.to_datetime(p["date"])
    # Numeric time for interpolation (nanoseconds, monotonic with sorted dates)
    x_line = px.astype("int64").to_numpy(dtype=np.float64)
    y_line = p["Close"].to_numpy(dtype=np.float64)

    tx = pd.to_datetime(trades_df["date"]).astype("int64").to_numpy(dtype=np.float64)
    chart_y = np.interp(tx, x_line, y_line)

    mask_oob = (tx < x_line[0]) | (tx > x_line[-1])
    out = pd.Series(np.where(mask_oob, trades_df["price"].to_numpy(), chart_y), index=trades_df.index)
    return out


def compute_metrics(trades: pd.DataFrame) -> dict[str, float]:
    """
    Cash-flow style metrics for the filtered trades.
    total_invested: sum of buy notional; total_sold: sum of sell notional; net_pnl: sold - invested.
    """
    if trades.empty:
        return {"total_invested": 0.0, "total_sold": 0.0, "net_pnl": 0.0}

    buys = trades.loc[trades["type"] == "BUY"]
    sells = trades.loc[trades["type"] == "SELL"]
    total_invested = float((buys["price"] * buys["quantity"]).sum())
    total_sold = float((sells["price"] * sells["quantity"]).sum())
    net_pnl = total_sold - total_invested
    return {
        "total_invested": total_invested,
        "total_sold": total_sold,
        "net_pnl": net_pnl,
    }


LINE_COL_PALETTE = ["#2563eb", "#7c3aed", "#0891b2", "#c2410c", "#059669", "#b45309", "#9333ea", "#be185d"]


def plot_multi_symbol_chart(
    bundles: list[tuple[str, pd.DataFrame, pd.DataFrame]],
) -> go.Figure:
    """
    Plot all symbols together on one shared chart: Close lines plus BUY/SELL markers.
    bundles: ordered (display_symbol, price_df or empty, trades in date range).
    """
    marker_symbols = [
        "circle",
        "square",
        "diamond",
        "star",
        "x",
        "cross",
        "triangle-up",
        "triangle-down",
        "pentagon",
        "hexagon",
        "hourglass",
        "triangle-left",
        "triangle-right",
    ]

    fig = go.Figure()
    if not bundles:
        fig.update_layout(template="plotly_white", title="No symbols to plot")
        return fig

    any_trade = False
    for idx, (sym, price_df, trades_df) in enumerate(bundles):
        lc = LINE_COL_PALETTE[idx % len(LINE_COL_PALETTE)]
        marker_symbol = marker_symbols[idx % len(marker_symbols)]
        if price_df is not None and not price_df.empty and "Close" in price_df.columns:
            fig.add_trace(
                go.Scatter(
                    x=price_df["date"],
                    y=price_df["Close"],
                    mode="lines",
                    name=f"{sym}",
                    line=dict(color=lc, width=2),
                    hovertemplate=(
                        f"%{{x|%Y-%m-%d}} ({sym})<br>Close: {CURRENCY_SYMBOL}%{{y:.2f}}"
                        "<extra></extra>"
                    ),
                )
            )

        if trades_df.empty:
            continue

        any_trade = True
        buys = trades_df[trades_df["type"] == "BUY"].copy()
        sells = trades_df[trades_df["type"] == "SELL"].copy()

        if not buys.empty:
            buys_y = close_for_chart_axis(buys, price_df)
            buys_text = [f"{sym}: {CURRENCY_SYMBOL}{price:.2f}" for price in buys["price"].values]
            fig.add_trace(
                go.Scatter(
                    x=buys["date"],
                    y=buys_y,
                    mode="markers+text",
                    text=buys_text,
                    textposition="top center",
                    textfont=dict(size=10, color="#ffffff"),
                    name=f"{sym} BUY",
                    marker=dict(
                        color="#16a34a",
                        size=14,
                        symbol=marker_symbol,
                        line=dict(color="#0f3d1f", width=2),
                    ),
                    showlegend=False,
                    customdata=np.column_stack([buys["price"].values, buys["quantity"].values, buys_y.values]),
                    hovertemplate=(
                        f"<b>BUY ({sym})</b><br>"
                        "Date: %{x|%Y-%m-%d}<br>"
                        f"Close (chart): {CURRENCY_SYMBOL}%{{customdata[2]:.2f}}<br>"
                        f"Fill (file): {CURRENCY_SYMBOL}%{{customdata[0]:.2f}}<br>"
                        "Qty: %{customdata[1]}<extra></extra>"
                    ),
                )
            )
        if not sells.empty:
            sells_y = close_for_chart_axis(sells, price_df)
            sells_text = [f"{sym}: {CURRENCY_SYMBOL}{price:.2f}" for price in sells["price"].values]
            fig.add_trace(
                go.Scatter(
                    x=sells["date"],
                    y=sells_y,
                    mode="markers+text",
                    text=sells_text,
                    textposition="bottom center",
                    textfont=dict(size=10, color="#ffffff"),
                    name=f"{sym} SELL",
                    marker=dict(
                        color="#dc2626",
                        size=14,
                        symbol=marker_symbol,
                        line=dict(color="#7f1d1d", width=2),
                    ),
                    showlegend=False,
                    customdata=np.column_stack([sells["price"].values, sells["quantity"].values, sells_y.values]),
                    hovertemplate=(
                        f"<b>SELL ({sym})</b><br>"
                        "Date: %{x|%Y-%m-%d}<br>"
                        f"Close (chart): {CURRENCY_SYMBOL}%{{customdata[2]:.2f}}<br>"
                        f"Fill (file): {CURRENCY_SYMBOL}%{{customdata[0]:.2f}}<br>"
                        "Qty: %{customdata[1]}<extra></extra>"
                    ),
                )
            )

    if any_trade:
        fig.add_trace(
            go.Scatter(
                x=[None],
                y=[None],
                mode="markers",
                marker=dict(color="#16a34a", size=14, symbol="circle", line=dict(color="#0f3d1f", width=2)),
                name="BUY",
            )
        )
        fig.add_trace(
            go.Scatter(
                x=[None],
                y=[None],
                mode="markers",
                marker=dict(color="#dc2626", size=14, symbol="circle", line=dict(color="#7f1d1d", width=2)),
                name="SELL",
            )
        )

    fig.update_layout(
        title="All symbols on one chart",
        hovermode="x unified",
        template="plotly_white",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(l=56, r=20, t=96, b=52),
        height=700,
    )
    fig.update_xaxes(title_text="Date", showgrid=True, gridcolor="#e5e7eb")
    fig.update_yaxes(title_text=f"Price ({CURRENCY_LABEL})", showgrid=True, gridcolor="#e5e7eb")
    return fig


def main() -> None:
    st.set_page_config(page_title="GrowwLens", layout="wide")
    st.title("GrowwLens")

    if "trades_df" not in st.session_state:
        st.session_state.trades_df = None
    if "trades_upload_sig" not in st.session_state:
        st.session_state.trades_upload_sig = None

    if st.session_state.trades_df is None:
        persisted_df = load_persisted_trades()
        if persisted_df is not None:
            st.session_state.trades_df = persisted_df
            st.session_state.trades_upload_sig = "persisted"
            if "growwlens_date_range" not in st.session_state:
                today_u = date.today()
                tmin = persisted_df["date"].dt.date.min()
                tmax = persisted_df["date"].dt.date.max()
                st.session_state.growwlens_date_range = (tmin, max(today_u, tmax))

    with st.sidebar:
        st.header("Data")
        uploaded = st.file_uploader(
            "Upload trades (CSV or Excel)",
            type=["csv", "xlsx", "xlsm", "xls"],
            help=(
                "Simple template: symbol, date, type, price, quantity. "
                "Groww **Stocks order history** Excel (Symbol, Type, Quantity, Value, "
                "Execution date and time, Order status) is detected automatically."
            ),
        )

        if uploaded is not None:
            df, err = load_data(uploaded)
            if err:
                st.session_state.trades_df = None
                st.error(err)
            else:
                st.session_state.trades_df = df
                save_persisted_trades(df)
                st.success(f"Loaded {len(df)} trade row(s). Saved upload for future refreshes.")
                # New file: default chart range to full trade history (not rolling 1 year).
                sig = f"{uploaded.name}:{getattr(uploaded, 'size', '')}"
                if st.session_state.trades_upload_sig != sig:
                    st.session_state.trades_upload_sig = sig
                    today_u = date.today()
                    tmin = df["date"].dt.date.min()
                    tmax = df["date"].dt.date.max()
                    end_u = max(today_u, tmax)
                    st.session_state.growwlens_date_range = (tmin, end_u)

        if st.button("Clear saved upload"):
            persisted_path = _persisted_trades_path()
            if persisted_path.exists():
                persisted_path.unlink()
            st.session_state.trades_df = None
            st.session_state.trades_upload_sig = None
            st.success("Saved trade upload cleared. Please upload your file again.")

        trades_all = st.session_state.trades_df
        symbol_options: list[str] = []
        if trades_all is not None and not trades_all.empty:
            symbol_options = sorted(trades_all["symbol"].unique().tolist())
            joined = "** · **".join(symbol_options)
            st.caption(f"{len(symbol_options)} symbols plotted together: **{joined}**.")

        today = date.today()
        default_start = today - timedelta(days=365)
        # Persist range in session_state + key so Streamlit does not reset the widget every
        # rerun to value=(last 365 days, today), which was clipping multi-year selections.
        if "growwlens_date_range" not in st.session_state:
            st.session_state.growwlens_date_range = (default_start, today)

        date_range = st.date_input(
            "Date range",
            key="growwlens_date_range",
            help="Price history and displayed trades use this range. Your selection is kept across reruns.",
        )

    # Normalize date range from widget (single date or tuple)
    if isinstance(date_range, tuple) and len(date_range) == 2:
        start_d, end_d = date_range[0], date_range[1]
    else:
        dr = date_range
        start_d, end_d = dr, dr

    if start_d > end_d:
        start_d, end_d = end_d, start_d

    if not symbol_options:
        st.info(
            "Upload a **CSV** or **Excel** trade list, or a **Groww stocks order history** export "
            "to plot **all symbols together on one chart**."
        )
        return

    trades_all = st.session_state.trades_df
    assert trades_all is not None

    mask_dates = (trades_all["date"].dt.date >= start_d) & (trades_all["date"].dt.date <= end_d)
    symbols_ordered = sorted(trades_all["symbol"].unique().tolist())

    bundles: list[tuple[str, pd.DataFrame, pd.DataFrame]] = []
    price_issues: list[str] = []
    yahoo_hints: list[str] = []

    for sym in symbols_ordered:
        price_df, price_err, yq = fetch_price_data(sym, start_d, end_d)
        if price_err:
            price_issues.append(f"**{sym}:** {price_err}")
        elif yq and yq.strip().upper() != sym.strip().upper():
            yahoo_hints.append(f"`{sym}` → `{yq}`")

        trades_view = trades_all.loc[(trades_all["symbol"] == sym) & mask_dates].copy()
        p = price_df if price_df is not None else pd.DataFrame()
        bundles.append((sym, p, trades_view))

    if price_issues:
        st.warning("Some symbols had no Yahoo price line:\n\n" + "\n\n".join(price_issues))
    if yahoo_hints:
        st.caption("Yahoo ticker mapping — " + " · ".join(yahoo_hints))

    fig = plot_multi_symbol_chart(bundles)
    st.plotly_chart(fig, use_container_width=True)

    trades_in_range = trades_all.loc[mask_dates].copy()
    metrics = compute_metrics(trades_in_range)
    c1, c2, c3 = st.columns(3)
    with c1:
        st.metric("Total invested", f"{CURRENCY_SYMBOL}{metrics['total_invested']:,.2f}")
    with c2:
        st.metric("Total sold", f"{CURRENCY_SYMBOL}{metrics['total_sold']:,.2f}")
    with c3:
        delta_color = "normal" if metrics["net_pnl"] >= 0 else "inverse"
        st.metric("Net P&L (cash flow)", f"{CURRENCY_SYMBOL}{metrics['net_pnl']:,.2f}", delta_color=delta_color)

    st.caption(
        "Net P&L is sell proceeds minus buy costs for **all listed symbols** in the selected date range "
        "(simplified; not tax or FIFO)."
    )


if __name__ == "__main__":
    main()
