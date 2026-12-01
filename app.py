"""
Dashboard Analisis Penjualan HP — Jayz Studio
Dibangun dari coding_exam1.py (analisis SmartphonesDataset).

Menjawab pertanyaan:
  1. Brand mana yang paling banyak terjual?
  2. Warna apa yang paling diminati?
  3. Berapa rata-rata harga HP?
  4. Apakah kapasitas storage memengaruhi harga dan penjualan?
  5. Model mana yang paling populer?

Jalankan:  streamlit run app.py
"""
from io import BytesIO
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

from report import build_report

st.set_page_config(page_title="Dashboard Penjualan HP", page_icon="📱", layout="wide")

SAMPLE_FILE = Path(__file__).parent / "SmartphonesDataset.csv"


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
    st.title("🔒 Dashboard Penjualan HP")
    st.caption("Masukkan password untuk membuka dashboard.")
    with st.form("login"):
        entered = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Masuk")
    if submitted:
        if entered == password:
            st.session_state["logged_in"] = True
            st.rerun()
        st.error("Password salah.")
    return False


if not check_password():
    st.stop()

# Kolom yang dipakai analisis + nama-nama yang biasa muncul di file klien
FIELDS = {
    "Brand":  ["brand", "merek", "merk"],
    "Model":  ["model", "tipe", "type", "produk"],
    "Color":  ["color", "colour", "warna"],
    "Storage": ["storage", "rom", "memori", "penyimpanan", "kapasitas"],
    "RAM":    ["ram"],
    "Price":  ["final price", "price", "harga", "harga jual"],
    "Qty":    ["qty", "quantity", "jumlah", "unit", "terjual"],
}
OPTIONAL = {"RAM", "Qty"}
LABELS = {
    "Brand": "Brand / merek", "Model": "Model / tipe", "Color": "Warna",
    "Storage": "Storage (GB)", "RAM": "RAM (GB)", "Price": "Harga",
    "Qty": "Jumlah unit terjual",
}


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
st.sidebar.title("📱 Dashboard HP")
if get_app_password() and st.sidebar.button("Keluar"):
    st.session_state["logged_in"] = False
    st.rerun()
uploaded = st.sidebar.file_uploader("Upload data penjualan (CSV / Excel)", type=["csv", "xlsx", "xls"])

if uploaded is not None:
    raw = read_file(uploaded.getvalue(), uploaded.name)
    source = uploaded.name
elif SAMPLE_FILE.exists():
    raw = read_file(SAMPLE_FILE.read_bytes(), SAMPLE_FILE.name)
    source = "data contoh"
else:
    st.info("Upload file CSV atau Excel di sidebar untuk memulai.")
    st.stop()

with st.sidebar.expander("Pencocokan kolom", expanded=uploaded is not None):
    st.caption("Sesuaikan jika nama kolom di file berbeda.")
    mapping = {}
    for field, aliases in FIELDS.items():
        options = ["(tidak ada)"] + list(raw.columns)
        guess = guess_column(raw.columns, aliases)
        default = options.index(guess) if guess in options else 0
        choice = st.selectbox(LABELS[field], options, index=default, key=f"map_{field}")
        mapping[field] = None if choice == "(tidak ada)" else choice

missing = [LABELS[f] for f in FIELDS if f not in OPTIONAL and mapping[f] is None]
if missing:
    st.error("Kolom wajib belum dipilih: " + ", ".join(missing))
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

st.sidebar.subheader("Pembersihan data")
drop_na = st.sidebar.checkbox("Hapus baris kosong", value=True)
drop_dup = st.sidebar.checkbox("Hapus data duplikat", value=False)
drop_out = st.sidebar.checkbox("Buang outlier harga (IQR)", value=True)

clean = df.copy()
cleaning_log = [("Baris data awal", n_raw)]
if drop_na:
    clean = clean.dropna()
    cleaning_log.append(("Dihapus: baris dengan nilai kosong", n_raw - len(clean)))
if drop_dup:
    before = len(clean)
    clean = clean.drop_duplicates()
    cleaning_log.append(("Dihapus: baris duplikat", before - len(clean)))
if drop_out and len(clean) > 4:
    before = len(clean)
    clean = remove_outliers(clean, "Price")
    cleaning_log.append(("Dihapus: outlier harga (IQR)", before - len(clean)))
cleaning_log.append(("Baris setelah dibersihkan", len(clean)))
clean["Storage"] = clean["Storage"].astype("Int64")

st.sidebar.subheader("Filter")
brands = sorted(clean["Brand"].astype(str).unique())
sel_brands = st.sidebar.multiselect("Brand", brands, default=brands)
storages = sorted(clean["Storage"].dropna().unique())
sel_storage = st.sidebar.multiselect("Storage (GB)", storages, default=storages)
if len(clean):
    pmin, pmax = float(clean["Price"].min()), float(clean["Price"].max())
    if pmin < pmax:
        sel_price = st.sidebar.slider("Rentang harga", pmin, pmax, (pmin, pmax))
    else:
        sel_price = (pmin, pmax)

data = clean[
    clean["Brand"].astype(str).isin(sel_brands)
    & clean["Storage"].isin(sel_storage)
    & clean["Price"].between(*sel_price)
] if len(clean) else clean

if data.empty:
    st.warning("Tidak ada data yang cocok dengan filter.")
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
    .agg(Unit=("Qty", "sum"), Rata_rata=("Price", "mean"), Median=("Price", "median"),
         Termurah=("Price", "min"), Termahal=("Price", "max"))
    .reset_index().sort_values("Storage")
)
storage_pricing["Storage"] = storage_pricing["Storage"].astype(str) + " GB"
avg_price = np.average(data["Price"], weights=data["Qty"])
total_units = int(data["Qty"].sum())
revenue = float((data["Price"] * data["Qty"]).sum())


def fmt(x):
    return f"{x:,.0f}".replace(",", ".") if abs(x) >= 1000 else f"{x:,.2f}"


# Temuan utama (dipakai di dashboard dan laporan Excel)
top_b = brand_sales.iloc[0]
best_storage = storage_pricing.loc[storage_pricing["Unit"].idxmax()]
priciest_storage = storage_pricing.loc[storage_pricing["Rata_rata"].idxmax()]
storage_corr = data[["Storage", "Price"]].astype(float).corr().iloc[0, 1]
corr_label = "kuat" if abs(storage_corr) >= 0.5 else "sedang" if abs(storage_corr) >= 0.3 else "lemah"
top_colors = color_demand.head(3)["Color"].astype(str).tolist()
insights = [
    f"{top_b['Brand']} adalah brand terlaris dengan {int(top_b['Unit']):,} unit "
    f"({top_b['Unit'] / total_units:.0%} dari total).",
    f"Model terpopuler adalah {model_sales.iloc[0]['Model']} "
    f"({int(model_sales.iloc[0]['Unit']):,} unit).",
    f"3 warna paling diminati: {', '.join(top_colors)}. Prioritaskan stok warna ini saat restock.",
    f"Rata-rata harga HP adalah {fmt(avg_price)}.",
    f"Storage {best_storage['Storage']} paling banyak terjual, sedangkan {priciest_storage['Storage']} "
    f"punya harga rata-rata tertinggi. Korelasi storage dengan harga {storage_corr:.2f} ({corr_label}).",
]


def make_report() -> bytes:
    """Kumpulkan semua hasil analisis untuk laporan Excel (lihat report.py)."""
    brand_tbl = (data.assign(Omzet=data["Price"] * data["Qty"])
                 .groupby("Brand", as_index=False)
                 .agg(Unit=("Qty", "sum"), Omzet=("Omzet", "sum")))
    brand_tbl["Rata-rata harga"] = brand_tbl["Omzet"] / brand_tbl["Unit"]
    brand_tbl["Persentase"] = brand_tbl["Unit"] / total_units
    brand_tbl = brand_tbl.sort_values("Unit", ascending=False)[
        ["Brand", "Unit", "Persentase", "Rata-rata harga", "Omzet"]]

    model_tbl = (data.assign(Omzet=data["Price"] * data["Qty"])
                 .groupby(["Model", "Brand"], as_index=False)
                 .agg(Unit=("Qty", "sum"), Omzet=("Omzet", "sum")))
    model_tbl["Rata-rata harga"] = model_tbl["Omzet"] / model_tbl["Unit"]
    model_tbl = model_tbl.sort_values("Unit", ascending=False)[
        ["Model", "Brand", "Unit", "Rata-rata harga"]]

    color_tbl = color_demand.rename(columns={"Color": "Warna"}).copy()
    color_tbl["Persentase"] = color_tbl["Unit"] / total_units
    color_brand = data.pivot_table(index="Brand", columns="Color", values="Qty",
                                   aggfunc="sum", fill_value=0)
    color_brand = color_brand[color_demand["Color"]]  # kolom: warna terlaris di kiri
    color_brand = color_brand.loc[brand_tbl["Brand"]]  # baris: brand terlaris di atas
    color_brand.columns.name = None

    storage_tbl = storage_pricing.rename(columns={
        "Rata_rata": "Rata-rata harga", "Median": "Median harga"})

    names = {"RAM": "RAM", "Storage": "Storage", "Price": "Harga"}
    num_cols = [c for c in names if c in data]
    corr = (data[num_cols].astype(float).corr().rename(index=names, columns=names)
            if len(num_cols) >= 2 else None)

    # Data klien (semua kolom aslinya) untuk baris yang lolos pembersihan & filter,
    # diurutkan per brand -> model -> storage -> harga
    sort_cols = [mapping[f] for f in ["Brand", "Model", "Storage", "Price"]]
    clean_data = (raw.loc[data.index]
                  .sort_values(sort_cols, kind="stable", key=lambda s: s.astype(str).str.lower()
                               if s.dtype == object or pd.api.types.is_string_dtype(s) else s)
                  .reset_index(drop=True))

    all_brands = len(sel_brands) == len(brands)
    all_storage = len(sel_storage) == len(storages)
    filters = [
        ("Brand", "Semua" if all_brands else ", ".join(map(str, sel_brands))),
        ("Storage (GB)", "Semua" if all_storage else ", ".join(map(str, sel_storage))),
        ("Rentang harga", f"{fmt(sel_price[0])} – {fmt(sel_price[1])}"),
        ("Hapus baris kosong", "Ya" if drop_na else "Tidak"),
        ("Hapus duplikat", "Ya" if drop_dup else "Tidak"),
        ("Buang outlier harga", "Ya" if drop_out else "Tidak"),
    ]
    kpis = [
        ("Unit terjual", total_units),
        ("Total omzet", round(revenue, 2)),
        ("Rata-rata harga", round(float(avg_price), 2)),
        ("Brand terlaris", str(top_b["Brand"])),
        ("Model terpopuler", str(model_sales.iloc[0]["Model"])),
        ("Warna terfavorit", str(color_demand.iloc[0]["Color"])),
        ("Jumlah brand", int(data["Brand"].nunique())),
        ("Jumlah model", int(data["Model"].nunique())),
    ]
    missing = raw.isna().sum().rename_axis("Kolom").reset_index(name="Jumlah kosong")

    return build_report(
        source=source, filters=filters, kpis=kpis, insights=insights,
        cleaning=cleaning_log, missing_per_col=missing, brand=brand_tbl,
        model=model_tbl, color=color_tbl, color_by_brand=color_brand,
        storage=storage_tbl, corr=corr, clean_data=clean_data,
    )


# ---------- Tampilan ----------
st.title("Dashboard Analisis Penjualan HP")
st.caption(f"Sumber: **{source}** · {len(data):,} baris setelah dibersihkan & difilter (dari {n_raw:,} baris awal)")

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Unit terjual", f"{total_units:,}".replace(",", "."))
k2.metric("Total omzet", fmt(revenue))
k3.metric("Rata-rata harga", fmt(avg_price))
k4.metric("Brand terlaris", str(brand_sales.iloc[0]["Brand"]))
k5.metric("Warna terfavorit", str(color_demand.iloc[0]["Color"]))

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    ["🏷️ Brand & Model", "🎨 Warna", "💾 Storage & Harga", "🧹 Kualitas Data", "📄 Data & Laporan"]
)

with tab1:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Brand paling laku")
        fig = px.bar(brand_sales, x="Unit", y="Brand", orientation="h", text="Unit",
                     color_discrete_sequence=["#2563eb"])
        fig.update_layout(yaxis={"categoryorder": "total ascending"}, height=420)
        st.plotly_chart(fig, width="stretch")
    with c2:
        st.subheader("10 model terpopuler")
        top = model_sales.head(10)
        fig = px.bar(top, x="Unit", y="Model", orientation="h", text="Unit",
                     color_discrete_sequence=["#0d9488"])
        fig.update_layout(yaxis={"categoryorder": "total ascending"}, height=420)
        st.plotly_chart(fig, width="stretch")
    top_b = brand_sales.iloc[0]
    st.info(f"**{top_b['Brand']}** adalah brand terlaris dengan **{int(top_b['Unit']):,} unit** "
            f"({top_b['Unit'] / total_units:.0%} dari total). Model terpopuler: "
            f"**{model_sales.iloc[0]['Model']}**.")

with tab2:
    c1, c2 = st.columns([3, 2])
    with c1:
        st.subheader("Warna paling diminati")
        fig = px.bar(color_demand, x="Color", y="Unit", text="Unit",
                     color_discrete_sequence=["#7c3aed"])
        fig.update_layout(xaxis_title="Warna", height=420)
        st.plotly_chart(fig, width="stretch")
    with c2:
        st.subheader("Warna per brand")
        pivot = data.pivot_table(index="Color", columns="Brand", values="Qty",
                                 aggfunc="sum", fill_value=0)
        st.dataframe(pivot, width="stretch")
    top_c = color_demand.head(3)["Color"].tolist()
    st.info("3 warna teratas: **" + ", ".join(map(str, top_c)) +
            "**. Prioritaskan stok warna ini saat restock.")

with tab3:
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Unit terjual per storage")
        fig = px.bar(storage_pricing, x="Storage", y="Unit", text="Unit",
                     color_discrete_sequence=["#2563eb"])
        st.plotly_chart(fig, width="stretch")
    with c2:
        st.subheader("Rata-rata harga per storage")
        fig = px.bar(storage_pricing, x="Storage", y="Rata_rata",
                     text=storage_pricing["Rata_rata"].map(fmt),
                     color_discrete_sequence=["#ea580c"])
        fig.update_layout(yaxis_title="Rata-rata harga")
        st.plotly_chart(fig, width="stretch")

    st.subheader("Sebaran harga")
    fig = px.histogram(data, x="Price", nbins=30, color_discrete_sequence=["#f59e0b"])
    fig.update_layout(xaxis_title="Harga", yaxis_title="Jumlah", bargap=0.05)
    st.plotly_chart(fig, width="stretch")

    st.dataframe(storage_pricing.style.format(
        {c: fmt for c in ["Rata_rata", "Median", "Termurah", "Termahal"]}),
        width="stretch", hide_index=True)

    best = storage_pricing.loc[storage_pricing["Unit"].idxmax()]
    priciest = storage_pricing.loc[storage_pricing["Rata_rata"].idxmax()]
    corr = data[["Storage", "Price"]].astype(float).corr().iloc[0, 1]
    st.info(f"Storage **{best['Storage']}** paling banyak terjual, sedangkan **{priciest['Storage']}** "
            f"punya harga rata-rata tertinggi. Korelasi storage dengan harga: **{corr:.2f}** "
            f"({'kuat' if abs(corr) >= 0.5 else 'sedang' if abs(corr) >= 0.3 else 'lemah'}).")

    num_cols = [c for c in ["RAM", "Storage", "Price"] if c in data]
    if len(num_cols) >= 2:
        with st.expander("Heatmap korelasi"):
            corr_m = data[num_cols].astype(float).corr().round(2)
            fig = px.imshow(corr_m, text_auto=True, color_continuous_scale="RdBu_r",
                            zmin=-1, zmax=1)
            st.plotly_chart(fig, width="stretch")

with tab4:
    c1, c2, c3 = st.columns(3)
    c1.metric("Baris awal", f"{n_raw:,}")
    c2.metric("Baris ada nilai kosong", f"{n_missing:,}")
    c3.metric("Baris duplikat", f"{n_dup:,}")
    st.subheader("Nilai kosong per kolom")
    st.dataframe(df.isna().sum().rename("Kosong").to_frame().T, width="stretch")
    st.subheader("Box plot (sebelum outlier dibuang)")
    num = [c for c in ["RAM", "Storage", "Price"] if c in df]
    long = df[num].melt(var_name="Kolom", value_name="Nilai").dropna()
    fig = px.box(long, x="Kolom", y="Nilai", color="Kolom")
    st.plotly_chart(fig, width="stretch")
    st.subheader("Statistik deskriptif (data bersih)")
    st.dataframe(clean.describe(), width="stretch")

with tab5:
    st.subheader("Data setelah dibersihkan & difilter")
    st.dataframe(data, width="stretch", height=400)
    st.caption("Laporan Excel berisi: Ringkasan & temuan, Brand, Model, Warna, Storage & Harga "
               "(lengkap dengan grafik), Kualitas Data, dan Data Bersih (urut per brand).")
    report = make_report()
    c1, c2 = st.columns(2)
    c1.download_button("⬇️ Download laporan Excel", report, "laporan_penjualan_hp.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       width="stretch")
    c2.download_button("⬇️ Download data (CSV)", data.to_csv(index=False).encode(),
                       "data_bersih.csv", "text/csv", width="stretch")

st.caption("Dibuat oleh Jayz Studio")
