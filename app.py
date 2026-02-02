import streamlit as st
from pathlib import Path

from imf_core import (
    iso3_candidates_from_query,
    fetch_indicators_catalog,
    build_indicator_index,
    series_year_bounds,
    generate_excel_report,
)

st.set_page_config(page_title="IMF DataMapper → Excel Builder", layout="wide")
st.title("IMF DataMapper → Excel Report Builder (Local UI)")

# -----------------------
# Session state init
# -----------------------
if "cart" not in st.session_state:
    # cart: code -> record dict
    st.session_state.cart = {}

# -----------------------
# Load indicators catalog
# -----------------------
@st.cache_data(ttl=24 * 3600)
def load_indicators():
    catalog = fetch_indicators_catalog()
    return build_indicator_index(catalog)

ind_list = load_indicators()


def disp(r: dict) -> str:
    ds = r.get("dataset", "")
    unit = r.get("unit", "")
    suffix = ""
    if ds and unit:
        suffix = f" ({ds}, {unit})"
    elif ds:
        suffix = f" ({ds})"
    elif unit:
        suffix = f" ({unit})"
    return f'{r["code"]} — {r["label"]}{suffix}'


# -----------------------
# 1) Country picker
# -----------------------
st.subheader("1) Country")

col1, col2 = st.columns([2, 3])

with col1:
    country_query = st.text_input("Type country name (English) or ISO3", value="Grenada")

with col2:
    cands = iso3_candidates_from_query(country_query, topn=8)
    if not cands:
        st.warning("No matches. Try another country name or ISO3.")
        st.stop()

    options_country = [f"{nm} ({a3})" for nm, a3 in cands]
    pick = st.selectbox("Select country", options_country, index=0)
    idx = options_country.index(pick)
    country_name, country_code = cands[idx]
    st.success(f"Selected: {country_name} ({country_code})")

# -----------------------
# 2) Year range
# -----------------------
st.subheader("2) Year range")

c1, c2, c3 = st.columns([1, 1, 2])

with c1:
    year_from = st.number_input("From year", min_value=1900, max_value=2100, value=2000, step=1)

with c2:
    year_to_raw = st.text_input("To year (optional)", value="")
    year_to = None
    if year_to_raw.strip():
        try:
            year_to = int(year_to_raw.strip())
        except Exception:
            st.error("To year must be an integer or blank.")
            st.stop()

with c3:
    st.caption(
        "Tip: availability varies by indicator and country. "
        "You can show min/max available years per selected indicator."
    )

show_bounds = st.checkbox("Show available year bounds for selected indicators", value=False)

st.divider()

# -----------------------
# 3) Indicator search + add to cart (FORM clears selection safely)
# -----------------------
st.subheader("3) Search indicators (full IMF catalog)")

q_ind = st.text_input("Search indicator by name or code", value="gdp")
limit = st.slider("Max results shown", 50, 500, 200, 50)

q_lower = q_ind.strip().lower()
filtered = [r for r in ind_list if (q_lower in r["search"])] if q_lower else ind_list
filtered = filtered[:limit]

if not filtered:
    st.warning("No indicators match your search.")
    st.stop()

options = [disp(r) for r in filtered]
disp_to_rec = {disp(r): r for r in filtered}

with st.form("add_form", clear_on_submit=True):
    to_add = st.multiselect("Search results (select one or more)", options=options)
    add_clicked = st.form_submit_button("Add selected")

if add_clicked:
    for d in to_add:
        r = disp_to_rec[d]
        st.session_state.cart[r["code"]] = r
    st.success(f"Added {len(to_add)} indicator(s).")

cclr1, cclr2 = st.columns([1, 3])
with cclr1:
    if st.button("Clear all selected indicators"):
        st.session_state.cart = {}
        st.rerun()
with cclr2:
    st.caption("Keep searching and adding; your selection list stays below.")

st.divider()

# -----------------------
# Selected indicators (cart)
# -----------------------
st.subheader("Selected indicators")

if not st.session_state.cart:
    st.info("No indicators selected yet. Search above and click 'Add selected'.")
    st.stop()

cart_records = sorted(
    st.session_state.cart.values(),
    key=lambda r: (r.get("label", "").lower(), r.get("code", "").lower()),
)
cart_display = [disp(r) for r in cart_records]
cart_disp_to_code = {disp(r): r["code"] for r in cart_records}

remove = st.multiselect("Remove indicators (optional)", options=cart_display)

if st.button("Remove selected"):
    for d in remove:
        code = cart_disp_to_code[d]
        st.session_state.cart.pop(code, None)
        st.session_state.pop(f"growth_{code}", None)
        st.session_state.pop(f"chart_{code}", None)
    st.rerun()

st.divider()

# -----------------------
# 4) Options per indicator
# -----------------------
st.subheader("4) Options per indicator (Growth / Chart)")

selections = []
for r in cart_records:
    code = r["code"]
    label = r["label"]
    dataset = r.get("dataset", "") or "IMF"

    with st.expander(f"{code} — {label}", expanded=False):
        if show_bounds:
            miny, maxy = series_year_bounds(code, country_code)
            if miny is None:
                st.warning("No data for this indicator/country.")
            else:
                st.info(f"Available years for {country_code}: {miny} … {maxy}")

        growth = st.checkbox("Add Growth (% YoY)", value=st.session_state.get(f"growth_{code}", False), key=f"growth_{code}")
        chart = st.checkbox("Add Chart (embed in Excel)", value=st.session_state.get(f"chart_{code}", False), key=f"chart_{code}")

    selections.append(
        {
            "category": dataset,
            "label": label,
            "code": code,
            "growth": growth,
            "chart": chart,
        }
    )

st.divider()

# -----------------------
# Generate Excel
# -----------------------
if st.button("Generate Excel", type="primary"):
    out_dir = Path.cwd()

    with st.spinner("Fetching data & building Excel..."):
        out_path = generate_excel_report(
            country_name=country_name,
            country_code=country_code,
            year_from=int(year_from),
            year_to=year_to,
            selections=selections,
            out_dir=out_dir,
        )

    st.success(f"Excel generated: {out_path.name}")

    data = out_path.read_bytes()
    st.download_button(
        label="Download Excel",
        data=data,
        file_name=out_path.name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
