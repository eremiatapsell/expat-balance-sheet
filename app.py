import streamlit as st
import pandas as pd
import altair as alt
import json, os, time
from io import BytesIO
import requests

st.set_page_config(page_title="Expat Personal Balance Sheet", page_icon="🌍", layout="wide")

FIAT_CCY = ["AED","USD","EUR","GBP","INR","CAD","AUD","SGD","CHF","JPY","HKD","CNY","ZAR"]
CRYPTO_ASSETS = [
    ("bitcoin","BTC"),
    ("ethereum","ETH"),
    ("tether","USDT"),
    ("usd-coin","USDC"),
    ("binancecoin","BNB"),
    ("ripple","XRP"),
    ("cardano","ADA"),
    ("dogecoin","DOGE"),
    ("solana","SOL"),
    ("tron","TRX"),
]
DEFAULT_BASE = "AED"
STORAGE_PATH = "storage/networth.json"

DEFAULT_ASSET_CATS = ["Cash","Bank Deposits","Brokerage","Retirement","Real Estate","Vehicles","Crypto","Other Assets"]
DEFAULT_LIAB_CATS = ["Credit Cards","Loans","Mortgage","Student Loans","Taxes Due","Other Liabilities"]

def ensure_storage_dir():
    os.makedirs("storage", exist_ok=True)

def save_all():
    ensure_storage_dir()
    payload = {
        "meta": {
            "base_currency": st.session_state.base_currency,
            "days_year": st.session_state.days_year,
            "locations": st.session_state.locations,
            "last_fx_refresh": st.session_state.get("last_fx_refresh"),
        },
        "exchange_rates": st.session_state.exchange_rates,
        "assets": st.session_state.assets_df.to_dict(orient="records"),
        "liabilities": st.session_state.liabs_df.to_dict(orient="records"),
    }
    with open(STORAGE_PATH, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)

def load_all():
    if os.path.exists(STORAGE_PATH):
        try:
            with open(STORAGE_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            st.session_state.base_currency = data["meta"].get("base_currency", DEFAULT_BASE)
            st.session_state.days_year = data["meta"].get("days_year", 365)
            st.session_state.locations = data["meta"].get("locations", [])
            st.session_state.last_fx_refresh = data["meta"].get("last_fx_refresh")
            st.session_state.exchange_rates = data.get("exchange_rates", {})
            st.session_state.assets_df = pd.DataFrame(data.get("assets", []))
            st.session_state.liabs_df = pd.DataFrame(data.get("liabilities", []))
            return True
        except Exception as e:
            st.warning(f"Could not load saved data: {e}")
    return False

def init_state():
    if "initialized" in st.session_state:
        return
    st.session_state.initialized = True
    st.session_state.base_currency = DEFAULT_BASE
    st.session_state.days_year = 365
    st.session_state.locations = []

    st.session_state.exchange_rates = {c: (1.0 if c==DEFAULT_BASE else 1.0) for c in FIAT_CCY}
    for _, sym in CRYPTO_ASSETS:
        st.session_state.exchange_rates[sym] = 1.0

    st.session_state.assets_df = pd.DataFrame([
        {"name":"","location":"","category":"Cash","currency":DEFAULT_BASE,"amount":0.0,"owner":"","notes":""}
    ])
    st.session_state.liabs_df = pd.DataFrame([
        {"name":"","location":"","category":"Credit Cards","currency":DEFAULT_BASE,"amount":0.0,"owner":"","notes":""}
    ])

    load_all()

init_state()

def fetch_fiat_rates(base_ccy, symbols):
    try:
        url = f"https://api.exchangerate.host/latest"
        params = {"base": base_ccy, "symbols": ",".join(symbols)}
        r = requests.get(url, params=params, timeout=10)
        r.raise_for_status()
        data = r.json()
        out = {}
        for sym, v in data.get("rates", {}).items():
            if v and v != 0:
                out[sym] = 1.0/float(v)
        out[base_ccy] = 1.0
        return out
    except Exception as e:
        st.error(f"Fiat FX fetch failed: {e}")
        return {}

def fetch_crypto_prices(base_ccy):
    try:
        ids = ",".join([cid for cid, _ in CRYPTO_ASSETS])
        vs = base_ccy.lower()
        url = "https://api.coingecko.com/api/v3/simple/price"
        params = {"ids": ids, "vs_currencies": vs}
        r = requests.get(url, params=params, timeout=10)
        r.raise_for_status()
        data = r.json()
        out = {}
        for cid, sym in CRYPTO_ASSETS:
            price = data.get(cid, {}).get(vs)
            if price is not None:
                out[sym] = float(price)
        return out
    except Exception as e:
        st.error(f"Crypto price fetch failed: {e}")
        return {}

def refresh_all_rates():
    base = st.session_state.base_currency
    fiat_syms = [c for c in FIAT_CCY if c != base]
    fiat = fetch_fiat_rates(base, fiat_syms)
    crypto = fetch_crypto_prices(base)
    for k, v in {**fiat, **crypto}.items():
        st.session_state.exchange_rates[k] = v
    st.session_state.exchange_rates[base] = 1.0
    st.session_state.last_fx_refresh = time.strftime("%Y-%m-%d %H:%M:%S")
    save_all()

if not st.session_state.get("last_fx_refresh"):
    refresh_all_rates()

def to_base(amount, currency):
    rates = st.session_state.exchange_rates
    if currency not in rates:
        return float(amount) if amount is not None else 0.0
    return float(amount or 0.0) * float(rates[currency])

def import_from_excel(xls_bytes):
    try:
        xl = pd.ExcelFile(xls_bytes)
        sheets = xl.sheet_names
        if "SETUP" in sheets:
            setup = pd.read_excel(xl, sheet_name="SETUP")
            for _, row in setup.iterrows():
                row_str = [str(x).strip() for x in row.values if str(x) != "nan"]
                if any("Days_yr" in cell for cell in row_str):
                    nums = [pd.to_numeric(v, errors="coerce") for v in row.values]
                    nums = [n for n in nums if pd.notnull(n)]
                    if nums:
                        st.session_state.days_year = int(nums[-1])
                        break

        imported_locations = []
        if "BS" in sheets:
            bs = pd.read_excel(xl, sheet_name="BS", header=None)
            if bs.shape[1] >= 3:
                col_c = bs.iloc[:, 2].dropna().astype(str).str.strip()
                for val in col_c.unique():
                    if val and val.lower() not in ["location","locations","place","places"]:
                        imported_locations.append(val)

        locset = set(st.session_state.locations) | set(imported_locations)
        st.session_state.locations = sorted([l for l in locset if l])

        st.success("Imported settings (Days_yr) and locations from Excel. Review below.")
        save_all()
    except Exception as e:
        st.error(f"Excel import failed: {e}")

def compute_summary():
    a = st.session_state.assets_df.copy()
    l = st.session_state.liabs_df.copy()

    for df in (a, l):
        if "amount" in df.columns:
            df["amount"] = pd.to_numeric(df["amount"], errors="coerce").fillna(0.0)
        if "currency" not in df.columns:
            df["currency"] = st.session_state.base_currency
        df["amount_base"] = df.apply(lambda r: to_base(r.get("amount", 0.0), r.get("currency", st.session_state.base_currency)), axis=1)

    total_assets = a["amount_base"].sum() if len(a) else 0.0
    total_liabs = l["amount_base"].sum() if len(l) else 0.0
    net_worth = total_assets - total_liabs

    assets_by_cat = a.groupby(["category"], dropna=False)["amount_base"].sum().reset_index().sort_values("amount_base", ascending=False)
    liabs_by_cat = l.groupby(["category"], dropna=False)["amount_base"].sum().reset_index().sort_values("amount_base", ascending=False)
    assets_by_loc = a.groupby(["location"], dropna=False)["amount_base"].sum().reset_index().sort_values("amount_base", ascending=False)

    return {
        "assets": a,
        "liabs": l,
        "total_assets": total_assets,
        "total_liabs": total_liabs,
        "net_worth": net_worth,
        "assets_by_cat": assets_by_cat,
        "liabs_by_cat": liabs_by_cat,
        "assets_by_loc": assets_by_loc,
    }

st.title("🌍 Expat Personal Balance Sheet")
st.caption("Track assets & liabilities across bank accounts, countries, and crypto — in one base currency.")

with st.sidebar:
    st.header("⚙️ Settings")
    st.session_state.base_currency = st.selectbox("Base currency", options=FIAT_CCY, index=FIAT_CCY.index(st.session_state.base_currency) if st.session_state.base_currency in FIAT_CCY else 0)
    st.number_input("Days in Year", value=int(st.session_state.days_year), step=1, key="days_year")

    st.subheader("🌐 Exchange Rates")
    st.caption("Rates update automatically using exchangerate.host (fiat) and CoinGecko (crypto).")
    if st.button("🔄 Refresh FX now"):
        refresh_all_rates()
        st.success(f"Rates updated at {st.session_state.last_fx_refresh}")
    if st.session_state.get("last_fx_refresh"):
        st.text(f"Last refresh: {st.session_state.last_fx_refresh}")

    rate_items = [{"symbol": k, "per_base": v} for k, v in sorted(st.session_state.exchange_rates.items())]
    st.dataframe(pd.DataFrame(rate_items), hide_index=True, use_container_width=True)

    st.divider()
    st.subheader("📥 Import / Export")
    data_json = {
        "meta": {"base_currency": st.session_state.base_currency, "days_year": st.session_state.days_year, "locations": st.session_state.locations},
        "exchange_rates": st.session_state.exchange_rates,
        "assets": st.session_state.assets_df.to_dict(orient="records"),
        "liabilities": st.session_state.liabs_df.to_dict(orient="records"),
    }
    st.download_button("⬇️ Download JSON snapshot", json.dumps(data_json, indent=2), file_name="net_worth_data.json", mime="application/json")

    uploaded_json = st.file_uploader("⬆️ Upload JSON snapshot", type=["json"], key="json_uploader")
    if uploaded_json is not None:
        try:
            content = json.loads(uploaded_json.read().decode("utf-8"))
            st.session_state.base_currency = content.get("meta", {}).get("base_currency", st.session_state.base_currency)
            st.session_state.days_year = content.get("meta", {}).get("days_year", st.session_state.days_year)
            st.session_state.locations = content.get("meta", {}).get("locations", st.session_state.locations)
            st.session_state.exchange_rates = content.get("exchange_rates", st.session_state.exchange_rates)
            st.session_state.assets_df = pd.DataFrame(content.get("assets", []))
            st.session_state.liabs_df = pd.DataFrame(content.get("liabilities", []))
            save_all()
            st.success("Loaded snapshot.")
        except Exception as e:
            st.error(f"Could not load JSON: {e}")

    uploaded_excel = st.file_uploader("⬆️ Import Locations/Settings from Excel (.xls/.xlsx/.xlsm)", type=["xls","xlsx","xlsm"], key="excel_uploader")
    if uploaded_excel is not None:
        import_from_excel(uploaded_excel)

tab_overview, tab_assets, tab_liabs, tab_locations = st.tabs(["Overview","Assets","Liabilities","Locations"])

with tab_locations:
    st.subheader("Locations (banks, exchanges, wallets, custodians)")
    st.caption("These populate the **location** picker in Assets/Liabilities. Import from Excel (BS!C) or add manually.")
    loc_df = pd.DataFrame({"location": st.session_state.locations})
    loc_df = st.data_editor(loc_df, num_rows="dynamic", hide_index=True, use_container_width=True)
    st.session_state.locations = sorted([x for x in loc_df["location"].astype(str).str.strip().tolist() if x])
    save_all()

with tab_assets:
    st.subheader("Assets")
    st.caption("Add your holdings. Choose a **location** and **currency**; crypto uses its ticker (BTC, ETH…). Amounts convert to base currency automatically.")
    if st.button("➕ Add Asset Row"):
        st.session_state.assets_df.loc[len(st.session_state.assets_df)] = {"name":"","location":"","category":"Cash","currency":st.session_state.base_currency,"amount":0.0,"owner":"","notes":""}
    ccy_options = FIAT_CCY + [sym for _, sym in CRYPTO_ASSETS]
    st.session_state.assets_df = st.data_editor(
        st.session_state.assets_df,
        num_rows="dynamic",
        column_config={
            "name": st.column_config.TextColumn("Name", width="medium"),
            "location": st.column_config.SelectboxColumn("Location", options=[""] + st.session_state.locations, width="medium"),
            "category": st.column_config.SelectboxColumn("Category", options=DEFAULT_ASSET_CATS, width="medium"),
            "currency": st.column_config.SelectboxColumn("Currency", options=ccy_options, width="small"),
            "amount": st.column_config.NumberColumn("Amount", step=0.01, format="%.8f"),
            "owner": st.column_config.TextColumn("Owner", width="small"),
            "notes": st.column_config.TextColumn("Notes", width="large"),
        },
        use_container_width=True,
        hide_index=True,
        key="assets_editor"
    )
    save_all()

with tab_liabs:
    st.subheader("Liabilities")
    st.caption("Add debts/obligations. Positive amounts = amount owed. Choose a **location** (bank/lender) and **currency**.")
    if st.button("➕ Add Liability Row"):
        st.session_state.liabs_df.loc[len(st.session_state.liabs_df)] = {"name":"","location":"","category":"Credit Cards","currency":st.session_state.base_currency,"amount":0.0,"owner":"","notes":""}
    ccy_options = FIAT_CCY
    st.session_state.liabs_df = st.data_editor(
        st.session_state.liabs_df,
        num_rows="dynamic",
        column_config={
            "name": st.column_config.TextColumn("Name", width="medium"),
            "location": st.column_config.SelectboxColumn("Location", options=[""] + st.session_state.locations, width="medium"),
            "category": st.column_config.SelectboxColumn("Category", options=DEFAULT_LIAB_CATS, width="medium"),
            "currency": st.column_config.SelectboxColumn("Currency", options=ccy_options, width="small"),
            "amount": st.column_config.NumberColumn("Amount", step=0.01, format="%.2f"),
            "owner": st.column_config.TextColumn("Owner", width="small"),
            "notes": st.column_config.TextColumn("Notes", width="large"),
        },
        use_container_width=True,
        hide_index=True,
        key="liabs_editor"
    )
    save_all()

with tab_overview:
    st.subheader("Overview")
    summary = compute_summary()

    c1, c2, c3 = st.columns(3)
    c1.metric("Total Assets", f"{summary['total_assets']:,.2f} {st.session_state.base_currency}")
    c2.metric("Total Liabilities", f"{summary['total_liabs']:,.2f} {st.session_state.base_currency}")
    c3.metric("Net Worth", f"{summary['net_worth']:,.2f} {st.session_state.base_currency}")

    st.divider()
    col1, col2 = st.columns(2)
    with col1:
        st.markdown("**Assets by Category**")
        if len(summary["assets_by_cat"]):
            chart = alt.Chart(summary["assets_by_cat"]).mark_arc().encode(
                theta="amount_base",
                color="category",
                tooltip=["category", alt.Tooltip("amount_base", format=",.2f")]
            )
            st.altair_chart(chart, use_container_width=True)
        st.dataframe(summary["assets_by_cat"].rename(columns={"amount_base": f"amount ({st.session_state.base_currency})"}), use_container_width=True)

    with col2:
        st.markdown("**Liabilities by Category**")
        if len(summary["liabs_by_cat"]):
            chart2 = alt.Chart(summary["liabs_by_cat"]).mark_bar().encode(
                x=alt.X("category", sort="-y"),
                y="amount_base",
                tooltip=["category", alt.Tooltip("amount_base", format=",.2f")]
            )
            st.altair_chart(chart2, use_container_width=True)
        st.dataframe(summary["liabs_by_cat"].rename(columns={"amount_base": f"amount ({st.session_state.base_currency})"}), use_container_width=True)

    st.divider()
    st.markdown("**Top Locations (Assets)**")
    st.dataframe(summary["assets_by_loc"].rename(columns={"amount_base": f"amount ({st.session_state.base_currency})"}), use_container_width=True)

    st.divider()
    st.markdown("**Detail Tables (converted to base currency)**")
    st.write("Assets")
    a_disp = summary["assets"].copy()
    a_disp["amount_base"] = a_disp["amount_base"].map(lambda x: f"{x:,.2f}")
    st.dataframe(a_disp, use_container_width=True)
    st.write("Liabilities")
    l_disp = summary["liabs"].copy()
    l_disp["amount_base"] = l_disp["amount_base"].map(lambda x: f"{x:,.2f}")
    st.dataframe(l_disp, use_container_width=True)