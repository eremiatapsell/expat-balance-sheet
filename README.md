# Expat Personal Balance Sheet (Streamlit)

A tidy, expat-focused net worth tracker. Enter **assets** and **liabilities** across many **locations** (banks, brokers, exchanges, wallets), with **automatic FX** for fiat and crypto.

## Highlights
- **Locations**: Manage a list of where your money lives (e.g., "HSBC HK", "Interactive Brokers", "Binance", "Ledger").
- **Excel import**: Reads `BS!C` (Column C) to pre-fill your locations; reads `SETUP` -> `Days_yr`.
- **Auto FX**:
  - **Fiat** via exchangerate.host
  - **Crypto** via CoinGecko (BTC, ETH, USDT, USDC, etc.)
- **Base currency conversion** everywhere.
- **Autosave** to `storage/networth.json` and load on startup.
- Overview charts: Assets by category, Liabilities by category, Top locations.

## Run locally

```bash
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## Notes
- If your Python is older and can't install `pandas==2.2.2`, either upgrade Python (recommended) or change pandas to `==2.0.3` in `requirements.txt`.
- The FX endpoints require Internet connectivity when you click **Refresh FX** (or on first run).

*Generated on 2025-08-30*