# GrowwLens

Minimal Streamlit app: upload a CSV of stock trades and visualize them on a price chart with buy/sell markers (yfinance + Plotly).

## Setup

```powershell
cd C:\Users\temp1\TradeLens
python -m pip install -r requirements.txt
```

## Run

```powershell
python -m streamlit run app.py
```

Then open the URL shown in the terminal (usually http://localhost:8501).

## CSV format

Required columns: `symbol`, `date` (YYYY-MM-DD), `type` (`BUY` or `SELL`), `price`, `quantity`.

See `sample_trades.csv` for an example.

## Notes

- Historical prices come from Yahoo Finance; connectivity or rate limits can occasionally affect downloads.
- Net P&L shown is a simple cash-flow style metric for trades in the selected range (not FIFO or tax advice).
