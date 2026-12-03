"""
Dashboard Analisis Penjualan HP / Phone Sales Analytics Dashboard — Jayz Studio
Dibangun dari coding_exam1.py (analisis SmartphonesDataset).

Menjawab pertanyaan:
  1. Brand mana yang paling banyak terjual?
  2. Warna apa yang paling diminati?
  3. Berapa rata-rata harga HP?
  4. Apakah kapasitas storage memengaruhi harga dan penjualan?
  5. Model mana yang paling populer?

Teks dua bahasa (Indonesia / English) ada di i18n.py.
Jalankan:  python -m streamlit run app.py
"""
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

from i18n import LANGUAGES, translator
from report import build_report

st.set_page_config(page_title="Dashboard HP · Jayz Studio", page_icon="📱", layout="wide")

SAMPLE_FILE = Path(__file__).parent / "SmartphonesDataset.csv"
NONE = "—"  # pilihan "tidak ada" di pencocokan kolom (sama di semua bahasa)

# ---------- Bahasa ----------
lang = st.sidebar.radio(
    "🌐 Bahasa / Language", list(LANGUAGES), format_func=LANGUAGES.get,
    horizontal=True, key="lang",
)
t = translator(lang)


def fint(x) -> str:
    """Angka bulat: 1.258 (Indonesia) / 1,258 (English)."""
    s = f"{int(x):,}"
    return s.replace(",", ".") if lang == "id" else s


def fmt(x) -> str:
    """Angka uang/desimal, ringkas untuk tampilan."""
    if abs(x) >= 1000:
        return fint(round(x))
    s = f"{x:,.2f}"
    return s.replace(".", ",") if lang == "id" else s


# ---------- Password (opsional) ----------
# Password aktif hanya jika APP_PASSWORD diisi di Streamlit Cloud:
#   App settings -> Secrets ->  APP_PASSWORD = "passwordmu"
# Jika tidak diisi, dashboard terbuka untuk umum (mode demo).
def get_app_password():
    try:
        return st.secrets.get("APP_PASSWORD")
    except Exception:  # belum ada file secrets (misalnya saat dijalankan di laptop)
        return None


def check_password() -> bool:
    password = get_app_password()
    if not password or st.session_state.get("logged_in"):
        return True
    st.title("🔒 " + t("page_title"))
    st.caption(t("pw_prompt"))
    with st.form("login"):
        entered = st.text_input("Password", type="password")
        submitted = st.form_submit_button(t("pw_button"))
    if submitted:
        if entered == password:
            st.session_state["logged_in"] = True
            st.rerun()
        st.error(t("pw_wrong"))
    return False


if not check_password():
    st.stop()

# Kolom yang dipakai analisis + nama-nama yang biasa muncul di file klien
FIELDS = {
    "Brand":  ["brand", "merek", "merk"],
    "Model":  ["model", "tipe", "type", "produk", "product"],
    "Color":  ["color", "colour", "warna"],
    "Storage": ["storage", "rom", "memori", "penyimpanan", "kapasitas"],
    "RAM":    ["ram"],
    "Price":  ["final price", "price", "harga", "harga jual"],
    "Qty":    ["qty", "quantity", "jumlah", "unit", "terjual", "sold"],
}
OPTIONAL = {"RAM", "Qty"}


# ---------- Memuat data ----------
@st.cache_data
def read_file(content: bytes, name: str) -> pd.DataFrame:
    if name.lower().endswith((".xlsx", ".xls")):
        return pd.read_excel(BytesIO(content))
    try:
        return pd.read_csv(BytesIO(content))
    except UnicodeDecodeError:
        return pd.read_csv(BytesIO(content), encoding="latin-1")


def guess_column(columns, aliases):
    lower = {c.lower().strip(): c for c in columns}
    for alias in aliases:
        if alias in lower:
            return lower[alias]
    for alias in aliases:
        for low, original in lower.items():
            if alias in low:
                return original
    return None


def remove_outliers(df: pd.DataFrame, col: str) -> pd.DataFrame:
    q1, q3 = df[col].quantile([0.25, 0.75])
    iqr = q3 - q1
    return df[df[col].between(q1 - 1.5 * iqr, q3 + 1.5 * iqr)]


# ---------- Sidebar: data & pengaturan ----------
st.sidebar.title(t("sidebar_title"))
if get_app_password() and st.sidebar.button(t("logout"), key="logout"):
    st.session_state["logged_in"] = False
    st.rerun()
uploaded = st.sidebar.file_uploader(t("upload"), type=["csv", "xlsx", "xls"], key="upload")

if uploaded is not None:
    raw = read_file(uploaded.getvalue(), uploaded.name)
    source = uploaded.name
elif SAMPLE_FILE.exists():
    raw = read_file(SAMPLE_FILE.read_bytes(), SAMPLE_FILE.name)
    source = t("sample_data")
else:
    st.info(t("upload_hint"))
    st.stop()

with st.sidebar.expander(t("col_mapping"), expanded=uploaded is not None):
    st.caption(t("col_mapping_hint"))
    mapping = {}
    for field, aliases in FIELDS.items():
        options = [NONE] + list(raw.columns)
        guess = guess_column(raw.columns, aliases)
        default = options.index(guess) if guess in options else 0
        choice = st.selectbox(t(f"f_{field}"), options, index=default, key=f"map_{field}")
        mapping[field] = None if choice == NONE else choice

missing = [t(f"f_{f}") for f in FIELDS if f not in OPTIONAL and mapping[f] is None]
if missing:
    st.error(t("missing_cols") + ", ".join(missing))
    st.stop()

# Susun dataframe dengan nama kolom standar
df = pd.DataFrame({f: raw[c] for f, c in mapping.items() if c is not None})
df["Price"] = pd.to_numeric(df["Price"], errors="coerce")
df["Storage"] = pd.to_numeric(df["Storage"], errors="coerce")
if "RAM" in df:
    df["RAM"] = pd.to_numeric(df["RAM"], errors="coerce")
df["Qty"] = pd.to_numeric(df["Qty"], errors="coerce").fillna(1) if "Qty" in df else 1

# Kualitas data (langkah cleaning dari kode asli)
n_raw = len(df)
n_missing = int(df.isna().any(axis=1).sum())
n_dup = int(df.duplicated().sum())

st.sidebar.subheader(t("cleaning"))
drop_na = st.sidebar.checkbox(t("drop_na"), value=True, key="drop_na")
drop_dup = st.sidebar.checkbox(t("drop_dup"), value=False, key="drop_dup")
drop_out = st.sidebar.checkbox(t("drop_out"), value=True, key="drop_out")

clean = df.copy()
cleaning_log = [(t("log_start"), n_raw)]
if drop_na:
    clean = clean.dropna()
    cleaning_log.append((t("log_na"), n_raw - len(clean)))
if drop_dup:
    before = len(clean)
    clean = clean.drop_duplicates()
    cleaning_log.append((t("log_dup"), before - len(clean)))
if drop_out and len(clean) > 4:
    before = len(clean)
    clean = remove_outliers(clean, "Price")
    cleaning_log.append((t("log_out"), before - len(clean)))
cleaning_log.append((t("log_end"), len(clean)))
clean["Storage"] = clean["Storage"].astype("Int64")

st.sidebar.subheader(t("filter"))
brands = sorted(clean["Brand"].astype(str).unique())
sel_brands = st.sidebar.multiselect("Brand", brands, default=brands, key="f_brand")
storages = sorted(clean["Storage"].dropna().unique())
sel_storage = st.sidebar.multiselect("Storage (GB)", storages, default=storages, key="f_storage")
if len(clean):
    pmin, pmax = float(clean["Price"].min()), float(clean["Price"].max())
    if pmin < pmax:
        sel_price = st.sidebar.slider(t("price_range"), pmin, pmax, (pmin, pmax), key="f_price")
    else:
        sel_price = (pmin, pmax)

data = clean[
    clean["Brand"].astype(str).isin(sel_brands)
    & clean["Storage"].isin(sel_storage)
    & clean["Price"].between(*sel_price)
] if len(clean) else clean

if data.empty:
    st.warning(t("no_match"))
    st.stop()


# ---------- Perhitungan ----------
def count_by(col):
    out = data.groupby(col, as_index=False)["Qty"].sum().rename(columns={"Qty": "Unit"})
    return out.sort_values("Unit", ascending=False)


brand_sales = count_by("Brand")
color_demand = count_by("Color")
model_sales = count_by("Model")
storage_pricing = (
    data.groupby("Storage")
    .agg(Unit=("Qty", "sum"), Avg=("Price", "mean"), Median=("Price", "median"),
         Min=("Price", "min"), Max=("Price", "max"))
    .reset_index().sort_values("Storage")
)
storage_pricing["Storage"] = storage_pricing["Storage"].astype(str) + " GB"
avg_price = float(np.average(data["Price"], weights=data["Qty"]))
total_units = int(data["Qty"].sum())
revenue = float((data["Price"] * data["Qty"]).sum())

# Temuan utama (dipakai di dashboard dan laporan Excel)
top_b = brand_sales.iloc[0]
top_m = model_sales.iloc[0]
best_storage = storage_pricing.loc[storage_pricing["Unit"].idxmax(), "Storage"]
priciest_storage = storage_pricing.loc[storage_pricing["Avg"].idxmax(), "Storage"]
storage_corr = data[["Storage", "Price"]].astype(float).corr().iloc[0, 1]
corr_label = t("corr_strong") if abs(storage_corr) >= 0.5 else \
    t("corr_medium") if abs(storage_corr) >= 0.3 else t("corr_weak")
top_colors = ", ".join(color_demand.head(3)["Color"].astype(str))
brand_share = top_b["Unit"] / total_units

insights = [
    t("ins_brand", brand=top_b["Brand"], units=fint(top_b["Unit"]), share=brand_share),
    t("ins_model", model=top_m["Model"], units=fint(top_m["Unit"])),
    t("ins_color", colors=top_colors),
    t("ins_avg", avg=fmt(avg_price)),
    t("ins_storage", best=best_storage, priciest=priciest_storage, corr=storage_corr, label=corr_label),
]


def make_report() -> bytes:
    """Kumpulkan semua hasil analisis untuk laporan Excel (lihat report.py)."""
    with_rev = data.assign(Revenue=data["Price"] * data["Qty"])

    brand_tbl = with_rev.groupby("Brand", as_index=False).agg(
        Unit=("Qty", "sum"), Revenue=("Revenue", "sum"))
    brand_tbl["Avg price"] = brand_tbl["Revenue"] / brand_tbl["Unit"]
    brand_tbl["Share"] = brand_tbl["Unit"] / total_units
    brand_tbl = brand_tbl.sort_values("Unit", ascending=False)[
        ["Brand", "Unit", "Share", "Avg price", "Revenue"]]

    model_tbl = with_rev.groupby(["Model", "Brand"], as_index=False).agg(
        Unit=("Qty", "sum"), Revenue=("Revenue", "sum"))
    model_tbl["Avg price"] = model_tbl["Revenue"] / model_tbl["Unit"]
    model_tbl = model_tbl.sort_values("Unit", ascending=False)[
        ["Model", "Brand", "Unit", "Avg price"]]

    color_tbl = color_demand.copy()
    color_tbl["Share"] = color_tbl["Unit"] / total_units
    color_brand = data.pivot_table(index="Brand", columns="Color", values="Qty",
                                   aggfunc="sum", fill_value=0)
    color_brand = color_brand[color_demand["Color"]]  # kolom: warna terlaris di kiri
    color_brand = color_brand.loc[brand_tbl["Brand"]]  # baris: brand terlaris di atas
    color_brand.columns.name = None
    color_brand.index.name = t("Brand")

    storage_tbl = storage_pricing.rename(columns={
        "Avg": "Avg price", "Median": "Median price"})

    num_cols = [c for c in ["RAM", "Storage", "Price"] if c in data]
    names = {c: t(c) for c in num_cols}
    corr = (data[num_cols].astype(float).corr().rename(index=names, columns=names)
            if len(num_cols) >= 2 else None)

    # Data klien (semua kolom aslinya) untuk baris yang lolos pembersihan & filter,
    # diurutkan per brand -> model -> storage -> harga
    sort_cols = [mapping[f] for f in ["Brand", "Model", "Storage", "Price"]]
    clean_data = (raw.loc[data.index]
                  .sort_values(sort_cols, kind="stable", key=lambda s: s.astype(str).str.lower()
                               if s.dtype == object or pd.api.types.is_string_dtype(s) else s)
                  .reset_index(drop=True))

    def translate_cols(frame):
        return frame.rename(columns={c: t(c) for c in frame.columns})

    yes_no = lambda flag: t("yes") if flag else t("no")
    filters = [
        ("Brand", t("all") if len(sel_brands) == len(brands) else ", ".join(map(str, sel_brands))),
        ("Storage (GB)", t("all") if len(sel_storage) == len(storages)
         else ", ".join(map(str, sel_storage))),
        (t("price_range"), f"{fmt(sel_price[0])} – {fmt(sel_price[1])}"),
        (t("drop_na"), yes_no(drop_na)),
        (t("r_drop_dup"), yes_no(drop_dup)),
        (t("r_drop_out"), yes_no(drop_out)),
    ]
    kpis = [
        (t("k_units"), total_units),
        (t("k_revenue"), round(revenue, 2)),
        (t("k_avg"), round(avg_price, 2)),
        (t("k_top_brand"), str(top_b["Brand"])),
        (t("k_top_model"), str(top_m["Model"])),
        (t("k_top_color"), str(color_demand.iloc[0]["Color"])),
        (t("k_n_brand"), int(data["Brand"].nunique())),
        (t("k_n_model"), int(data["Model"].nunique())),
    ]
    missing_cols = raw.isna().sum().rename_axis(t("Column")).reset_index(name=t("r_missing_col"))

    return build_report(
        t=t, source=source, filters=filters, kpis=kpis, insights=insights,
        cleaning=cleaning_log, missing_per_col=missing_cols,
        brand=translate_cols(brand_tbl), model=translate_cols(model_tbl),
        color=translate_cols(color_tbl), color_by_brand=color_brand,
        storage=translate_cols(storage_tbl), corr=corr, clean_data=clean_data,
    )


# ---------- Tampilan ----------
st.title(t("app_title"))
st.caption(t("source_caption", source=source, rows=fint(len(data)), raw=fint(n_raw)))

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric(t("k_units"), fint(total_units))
k2.metric(t("k_revenue"), fmt(revenue))
k3.metric(t("k_avg"), fmt(avg_price))
k4.metric(t("k_top_brand"), str(top_b["Brand"]))
k5.metric(t("k_top_color"), str(color_demand.iloc[0]["Color"]))

tab1, tab2, tab3, tab4, tab5 = st.tabs(t("tabs"))
axis = {"Unit": t("Unit"), "Brand": t("Brand"), "Model": t("Model"),
        "Color": t("Color"), "Storage": t("Storage")}

with tab1:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader(t("best_brands"))
        fig = px.bar(brand_sales, x="Unit", y="Brand", orientation="h", text="Unit",
                     labels=axis, color_discrete_sequence=["#2563eb"])
        fig.update_layout(yaxis={"categoryorder": "total ascending"}, height=420)
        st.plotly_chart(fig, width="stretch")
    with c2:
        st.subheader(t("top_models"))
        fig = px.bar(model_sales.head(10), x="Unit", y="Model", orientation="h", text="Unit",
                     labels=axis, color_discrete_sequence=["#0d9488"])
        fig.update_layout(yaxis={"categoryorder": "total ascending"}, height=420)
        st.plotly_chart(fig, width="stretch")
    st.info(t("info_brand", brand=top_b["Brand"], units=fint(top_b["Unit"]),
              share=brand_share, model=top_m["Model"]))

with tab2:
    c1, c2 = st.columns([3, 2])
    with c1:
        st.subheader(t("top_colors"))
        fig = px.bar(color_demand, x="Color", y="Unit", text="Unit",
                     labels=axis, color_discrete_sequence=["#7c3aed"])
        fig.update_layout(height=420)
        st.plotly_chart(fig, width="stretch")
    with c2:
        st.subheader(t("color_by_brand"))
        pivot = data.pivot_table(index="Color", columns="Brand", values="Qty",
                                 aggfunc="sum", fill_value=0)
        pivot.index.name = t("Color")
        st.dataframe(pivot, width="stretch")
    st.info(t("info_color", colors=top_colors))

with tab3:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader(t("units_by_storage"))
        fig = px.bar(storage_pricing, x="Storage", y="Unit", text="Unit",
                     labels=axis, color_discrete_sequence=["#2563eb"])
        st.plotly_chart(fig, width="stretch")
    with c2:
        st.subheader(t("avg_by_storage"))
        fig = px.bar(storage_pricing, x="Storage", y="Avg",
                     text=storage_pricing["Avg"].map(fmt),
                     labels={**axis, "Avg": t("Avg price")},
                     color_discrete_sequence=["#ea580c"])
        st.plotly_chart(fig, width="stretch")

    st.subheader(t("price_dist"))
    fig = px.histogram(data, x="Price", nbins=30, color_discrete_sequence=["#f59e0b"])
    fig.update_layout(xaxis_title=t("Price"), yaxis_title=t("Count"), bargap=0.05)
    st.plotly_chart(fig, width="stretch")

    price_cols = ["Avg", "Median", "Min", "Max"]
    shown = storage_pricing.copy()
    for c in price_cols:
        shown[c] = shown[c].map(fmt)
    shown = shown.rename(columns={"Storage": t("Storage"), "Unit": t("Unit"),
                                  "Avg": t("Avg price"), "Median": t("Median price"),
                                  "Min": t("Min"), "Max": t("Max")})
    st.dataframe(shown, width="stretch", hide_index=True)

    st.info(t("info_storage", best=best_storage, priciest=priciest_storage,
              corr=storage_corr, label=corr_label))

    num_cols = [c for c in ["RAM", "Storage", "Price"] if c in data]
    if len(num_cols) >= 2:
        with st.expander(t("corr_heatmap")):
            names = {c: t(c) for c in num_cols}
            corr_m = data[num_cols].astype(float).corr().round(2).rename(index=names, columns=names)
            fig = px.imshow(corr_m, text_auto=True, color_continuous_scale="RdBu_r",
                            zmin=-1, zmax=1)
            st.plotly_chart(fig, width="stretch")

with tab4:
    c1, c2, c3 = st.columns(3)
    c1.metric(t("q_rows"), fint(n_raw))
    c2.metric(t("q_missing"), fint(n_missing))
    c3.metric(t("q_dup"), fint(n_dup))
    st.subheader(t("q_missing_per_col"))
    miss = df.isna().sum().rename(t("Missing")).to_frame().T
    st.dataframe(miss.rename(columns=lambda c: t(c) if c != "Qty" else t("f_Qty")), width="stretch")
    st.subheader(t("q_boxplot"))
    num = [c for c in ["RAM", "Storage", "Price"] if c in df]
    long = df[num].rename(columns={c: t(c) for c in num}) \
        .melt(var_name=t("Column"), value_name=t("Value")).dropna()
    fig = px.box(long, x=t("Column"), y=t("Value"), color=t("Column"))
    st.plotly_chart(fig, width="stretch")
    st.subheader(t("q_describe"))
    st.dataframe(clean.describe(), width="stretch")

with tab5:
    st.subheader(t("data_title"))
    st.dataframe(data.rename(columns=lambda c: t(c) if c != "Qty" else t("f_Qty")),
                 width="stretch", height=400)
    st.caption(t("report_caption"))
    report = make_report()
    c1, c2 = st.columns(2)
    c1.download_button(t("dl_excel"), report, t("file_excel"),
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       width="stretch")
    c2.download_button(t("dl_csv"), data.to_csv(index=False).encode(),
                       t("file_csv"), "text/csv", width="stretch")

st.caption(t("made_by"))
