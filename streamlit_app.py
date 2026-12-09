import pandas as pd
import numpy as np
import streamlit as st
import plotly.graph_objects as go
from io import BytesIO
from openpyxl.styles import Font, PatternFill, Alignment

# =====================================================
# 1. KONFIGURASI DASHBOARD
# =====================================================

st.set_page_config(
    page_title="Dashboard Mapping Spesialis",
    page_icon="🏥",
    layout="wide"
)

st.title("Dashboard Mapping Dokter Spesialis")
st.caption(
    "Analisis persebaran dokter spesialis berdasarkan "
    "rumah sakit, SIP, dan domisili."
)

NAMA_RSWH = "rs umum wava husada"

DOMISILI_TARGET = [
    "kota batu",
    "kota malang",
    "kabupaten malang"
]

URL_KOORDINAT = (
    "https://raw.githubusercontent.com/junwatu/"
    "geocode-wilayah-indonesia/main/"
    "kabupaten-kota-dengan-koordinat.csv"
)


# =====================================================
# 2. FUNGSI NORMALISASI NAMA
# =====================================================

def normalisasi_nama(x):

    if pd.isna(x):
        return None

    x = str(x).replace('\xa0', ' ')
    x = ' '.join(x.split())

    return x.casefold()


# =====================================================
# 3. FUNGSI NORMALISASI NAMA WILAYAH
# =====================================================

def kunci_wilayah(x):

    nama = normalisasi_nama(x)

    if nama is None:
        return None

    # Menghilangkan awalan Kabupaten
    if nama.startswith("kabupaten administrasi "):
        nama = nama.replace(
            "kabupaten administrasi ",
            "",
            1
        )

    elif nama.startswith("kabupaten "):
        nama = nama.replace(
            "kabupaten ",
            "",
            1
        )

    elif nama.startswith("kab. "):
        nama = nama.replace(
            "kab. ",
            "",
            1
        )

    elif nama.startswith("kab "):
        nama = nama.replace(
            "kab ",
            "",
            1
        )

    # Menyamakan penulisan Kota Administrasi
    elif nama.startswith("kota administrasi "):
        nama = nama.replace(
            "kota administrasi ",
            "kota ",
            1
        )

    return nama.strip()


# =====================================================
# 4. FUNGSI MEMUAT KOORDINAT KABUPATEN/KOTA
# =====================================================

@st.cache_data(show_spinner=False, ttl=86400)
def muat_koordinat_wilayah():

    koordinat = pd.read_csv(
        URL_KOORDINAT
    )

    kolom_wajib = [
        'name',
        'latitude',
        'longitude'
    ]

    kolom_hilang = [
        kolom for kolom in kolom_wajib
        if kolom not in koordinat.columns
    ]

    if kolom_hilang:

        raise ValueError(
            f"Kolom koordinat tidak ditemukan: {kolom_hilang}"
        )

    koordinat = koordinat[
        kolom_wajib
    ].copy()

    koordinat['kunci'] = koordinat['name'].apply(
        normalisasi_nama
    )

    koordinat['latitude'] = pd.to_numeric(
        koordinat['latitude'],
        errors='coerce'
    )

    koordinat['longitude'] = pd.to_numeric(
        koordinat['longitude'],
        errors='coerce'
    )

    koordinat = koordinat.dropna(
        subset=[
            'kunci',
            'latitude',
            'longitude'
        ]
    )

    koordinat = koordinat.drop_duplicates(
        subset='kunci'
    )

    return koordinat


# =====================================================
# 5. FUNGSI MEMBUAT FILE EXCEL
# =====================================================

def buat_excel(dataframe, nama_sheet):

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine='openpyxl'
    ) as writer:

        dataframe.to_excel(
            writer,
            index=False,
            sheet_name=nama_sheet
        )

        worksheet = writer.sheets[nama_sheet]

        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        # Format header
        for cell in worksheet[1]:

            cell.font = Font(
                bold=True,
                color="FFFFFF"
            )

            cell.fill = PatternFill(
                fill_type="solid",
                fgColor="00AAC4"
            )

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        # Lebar kolom otomatis
        for column_cells in worksheet.columns:

            max_length = 0
            column_letter = column_cells[0].column_letter

            for cell in column_cells:

                if cell.value is not None:

                    max_length = max(
                        max_length,
                        len(str(cell.value))
                    )

            worksheet.column_dimensions[column_letter].width = min(
                max_length + 4,
                45
            )

        # Format angka
        for column_cells in worksheet.columns:

            nama_kolom = column_cells[0].value

            for cell in column_cells[1:]:

                if nama_kolom in [
                    'Total Dokter',
                    'Jumlah Dokter RSWH',
                    'Jumlah Dokter'
                ]:

                    cell.number_format = '#,##0'

                elif nama_kolom == '% Serapan':

                    cell.number_format = '0.00"%"'

        worksheet.row_dimensions[1].height = 25

    output.seek(0)

    return output.getvalue()


# =====================================================
# 6. UPLOAD FILE EXCEL
# =====================================================

st.subheader("Upload Dataset")

uploaded_file = st.file_uploader(
    "Unggah file Excel Mapping Spesialis",
    type=["xlsx", "xls"],
    help="File harus memiliki sheet OLAH dan DOMISILI."
)

if uploaded_file is None:

    st.info(
        "Silakan unggah file Excel untuk menampilkan dashboard."
    )

    st.stop()


# =====================================================
# 7. MEMBACA DAN MENGOLAH DATA
# =====================================================

@st.cache_data
def proses_data(file_bytes):

    # Membaca sheet OLAH
    file_excel = BytesIO(file_bytes)

    df = pd.read_excel(
        file_excel,
        sheet_name="OLAH"
    )

    # Membaca sheet DOMISILI
    file_excel = BytesIO(file_bytes)

    df_dom = pd.read_excel(
        file_excel,
        sheet_name="DOMISILI"
    )

    # Membersihkan nama kolom
    df.columns = df.columns.astype(str).str.strip()
    df_dom.columns = df_dom.columns.astype(str).str.strip()

    # Validasi kolom wajib
    kolom_wajib_olah = [
        'No',
        'Nama',
        'Spesialis 1',
        'Spesialis 2',
        'SIP 1',
        'SIP 2',
        'SIP 3',
        'SIP 4',
        'KET'
    ]

    kolom_wajib_dom = [
        'Nama Faskes',
        'Domisili'
    ]

    kolom_hilang_olah = [
        kolom for kolom in kolom_wajib_olah
        if kolom not in df.columns
    ]

    kolom_hilang_dom = [
        kolom for kolom in kolom_wajib_dom
        if kolom not in df_dom.columns
    ]

    if kolom_hilang_olah:

        raise ValueError(
            f"Kolom berikut tidak ditemukan di sheet OLAH: "
            f"{kolom_hilang_olah}"
        )

    if kolom_hilang_dom:

        raise ValueError(
            f"Kolom berikut tidak ditemukan di sheet DOMISILI: "
            f"{kolom_hilang_dom}"
        )

    kolom_sip = [
        'SIP 1',
        'SIP 2',
        'SIP 3',
        'SIP 4'
    ]

    # Membersihkan kolom SIP
    for kolom in kolom_sip:

        df[kolom] = df[kolom].apply(
            lambda x: ' '.join(str(x).split())
            if pd.notna(x) else np.nan
        )

        df[kolom] = df[kolom].replace('', np.nan)

    # Hanya mengambil data dengan SIP 1 terisi
    df = df[
        df['SIP 1'].notna()
    ].copy()

    # Membuat referensi domisili
    df_dom['kunci'] = df_dom['Nama Faskes'].apply(
        normalisasi_nama
    )

    referensi_dom = (
        df_dom.dropna(subset=['kunci', 'Domisili'])
        .drop_duplicates(subset='kunci')
        .set_index('kunci')['Domisili']
        .to_dict()
    )

    # Menambahkan domisili SIP 1-4
    for kolom in kolom_sip:

        kolom_dom = 'Domisili ' + kolom

        df[kolom_dom] = (
            df[kolom]
            .apply(normalisasi_nama)
            .map(referensi_dom)
        )

    # Menghapus baris jika SIP terisi tetapi domisili
    # tidak ditemukan
    for kolom in kolom_sip:

        kolom_dom = 'Domisili ' + kolom

        kondisi = (
            df[kolom].notna() &
            df[kolom_dom].isna()
        )

        df = df.loc[~kondisi].copy()

    # Hanya mengambil KET Valid
    df = df[
        df['KET']
        .astype(str)
        .str.strip()
        .str.casefold()
        .eq('valid')
    ].copy()

    # Membersihkan nama dan spesialis
    for kolom in [
        'Nama',
        'Spesialis 1',
        'Spesialis 2'
    ]:

        df[kolom] = df[kolom].apply(
            lambda x: ' '.join(str(x).split())
            if pd.notna(x) else x
        )

    # Menghapus data tanpa nama atau spesialis utama
    df = df.dropna(
        subset=['No', 'Nama', 'Spesialis 1']
    ).copy()

    return df


# =====================================================
# 8. LOAD DATA DARI FILE UPLOAD
# =====================================================

try:

    df = proses_data(uploaded_file.getvalue())

except Exception as e:

    st.error(
        f"Gagal membaca atau mengolah file Excel: {e}"
    )

    st.stop()


if df.empty:

    st.warning(
        "Tidak ada data valid yang dapat ditampilkan."
    )

    st.stop()


st.success(
    f"File berhasil dibaca: {uploaded_file.name}"
)


# =====================================================
# 9. MEMBUAT DATA LONG FORMAT BERDASARKAN SIP
# =====================================================

data_sip = []

for kolom in [
    'SIP 1',
    'SIP 2',
    'SIP 3',
    'SIP 4'
]:

    kolom_dom = 'Domisili ' + kolom

    temp = df[
        [
            'No',
            'Nama',
            'Spesialis 1',
            kolom,
            kolom_dom
        ]
    ].copy()

    temp = temp.rename(columns={
        kolom: 'Rumah Sakit',
        kolom_dom: 'Domisili'
    })

    temp = temp.dropna(
        subset=['Rumah Sakit']
    )

    temp['Rumah Sakit'] = (
        temp['Rumah Sakit']
        .astype(str)
        .str.strip()
    )

    temp = temp[
        temp['Rumah Sakit'] != ''
    ]

    data_sip.append(
        temp[
            [
                'No',
                'Nama',
                'Spesialis 1',
                'Rumah Sakit',
                'Domisili'
            ]
        ]
    )


df_long = pd.concat(
    data_sip,
    ignore_index=True
)

# Satu dokter dihitung sekali pada fasilitas yang sama
df_long = df_long.drop_duplicates(
    subset=['No', 'Rumah Sakit']
)

df_long = df_long.rename(columns={
    'Spesialis 1': 'Spesialis'
})


if df_long.empty:

    st.warning(
        "Tidak ditemukan data praktik dari kolom SIP."
    )

    st.stop()


# =====================================================
# 10. RINGKASAN DATA
# =====================================================

total_dokter = df['No'].nunique()
total_spesialis = df['Spesialis 1'].nunique()
total_rs = df_long['Rumah Sakit'].nunique()
total_domisili = df_long['Domisili'].nunique()

col1, col2, col3, col4 = st.columns(4)

col1.metric(
    "Total Dokter Valid",
    f"{total_dokter:,}"
)

col2.metric(
    "Jenis Spesialis",
    f"{total_spesialis:,}"
)

col3.metric(
    "Total Fasilitas",
    f"{total_rs:,}"
)

col4.metric(
    "Total Domisili",
    f"{total_domisili:,}"
)


# =====================================================
# 11. DATA UTAMA HASIL PENGOLAHAN
# =====================================================

st.divider()

st.subheader(
    "Data Utama Hasil Pengolahan"
)

st.caption(
    "Menampilkan seluruh data dokter yang telah melalui "
    "proses pembersihan, validasi, dan penambahan domisili "
    "SIP 1 sampai SIP 4."
)

df_utama = df.reset_index(drop=True).copy()

st.write(
    f"Total data utama: **{len(df_utama):,} dokter**"
)

st.dataframe(
    df_utama,
    use_container_width=True,
    hide_index=True,
    height=450
)

# Download data utama XLSX
excel_utama = buat_excel(
    df_utama,
    "Data Utama"
)

st.download_button(
    label="📥 Download Data Utama (.xlsx)",
    data=excel_utama,
    file_name="data_utama_hasil_pengolahan.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="download_data_utama"
)


# =====================================================
# 12. PERSEBARAN DOKTER BERDASARKAN SPESIALIS
# =====================================================

st.divider()

st.subheader(
    "1. Persebaran Dokter Berdasarkan Spesialis"
)

st.caption(
    "Menampilkan total dokter untuk setiap spesialis yang "
    "praktik di Kota Batu, Kota Malang, dan Kabupaten Malang, "
    "jumlah dokter yang praktik di RS Umum Wava Husada, "
    "serta persentase serapannya."
)


# -----------------------------------------------------
# 12A. MENGOLAH DATA BERDASARKAN DOMISILI
# -----------------------------------------------------

kolom_domisili = [
    'Domisili SIP 1',
    'Domisili SIP 2',
    'Domisili SIP 3',
    'Domisili SIP 4'
]

data_domisili = []

for kolom in kolom_domisili:

    temp = df[
        ['No', 'Spesialis 1', kolom]
    ].copy()

    temp = temp.rename(columns={
        kolom: 'Domisili'
    })

    temp = temp.dropna(
        subset=['Domisili']
    )

    data_domisili.append(temp)


df_domisili_gabung = pd.concat(
    data_domisili,
    ignore_index=True
)

# Membatasi tiga domisili target
df_cakupan = df_domisili_gabung[
    df_domisili_gabung['Domisili']
    .apply(normalisasi_nama)
    .isin(DOMISILI_TARGET)
].copy()


# -----------------------------------------------------
# 12B. MENGHITUNG TOTAL DOKTER PER SPESIALIS
# -----------------------------------------------------

total_per_spesialis = (
    df_cakupan.groupby('Spesialis 1')['No']
    .nunique()
    .reset_index(name='Total Dokter')
    .rename(columns={
        'Spesialis 1': 'Spesialis'
    })
)


# -----------------------------------------------------
# 12C. MENGAMBIL DATA RSWH
# -----------------------------------------------------

df_rswh = df_long[
    df_long['Rumah Sakit']
    .apply(normalisasi_nama)
    .eq(NAMA_RSWH)
].copy()

# Membatasi domisili RSWH
df_rswh = df_rswh[
    df_rswh['Domisili']
    .apply(normalisasi_nama)
    .isin(DOMISILI_TARGET)
].copy()


# -----------------------------------------------------
# 12D. MENGHITUNG JUMLAH DOKTER RSWH PER SPESIALIS
# -----------------------------------------------------

jumlah_dokter_rswh = (
    df_rswh
    .drop_duplicates(subset=['No', 'Spesialis'])
    .groupby('Spesialis')['No']
    .nunique()
    .reset_index(name='Jumlah Dokter RSWH')
)


# -----------------------------------------------------
# 12E. MENGGABUNGKAN DATA DAN MENGHITUNG SERAPAN
# -----------------------------------------------------

tabel_spesialis = total_per_spesialis.merge(
    jumlah_dokter_rswh,
    on='Spesialis',
    how='left'
)

# Menghitung persentase serapan
tabel_spesialis['% Serapan'] = (
    tabel_spesialis['Jumlah Dokter RSWH']
    / tabel_spesialis['Total Dokter'] * 100
)


# -----------------------------------------------------
# 12F. FILTER SPESIALIS
# -----------------------------------------------------

daftar_spesialis = sorted(
    tabel_spesialis['Spesialis']
    .dropna()
    .unique()
    .tolist()
)

filter_spesialis = st.multiselect(
    "Pilih Spesialis",
    options=daftar_spesialis,
    default=[],
    placeholder="Pilih satu atau beberapa spesialis...",
    key="filter_spesialis_tabel1"
)

if filter_spesialis:

    tabel_spesialis = tabel_spesialis[
        tabel_spesialis['Spesialis']
        .isin(filter_spesialis)
    ].copy()

tabel_spesialis = tabel_spesialis.sort_values(
    'Spesialis'
).reset_index(drop=True)

tabel_spesialis.insert(
    0,
    'No',
    range(1, len(tabel_spesialis) + 1)
)

tabel_spesialis = tabel_spesialis[[
    'No',
    'Spesialis',
    'Total Dokter',
    'Jumlah Dokter RSWH',
    '% Serapan'
]]


# =====================================================
# 13. VISUALISASI SERAPAN DOKTER RSWH
# =====================================================

st.markdown(
    "### Visualisasi Serapan Dokter RSWH"
)

st.caption(
    "Grafik membandingkan jumlah dokter yang praktik di "
    "RS Umum Wava Husada dengan jumlah dokter di fasilitas "
    "lain pada Kota Batu, Kota Malang, dan Kabupaten Malang."
)


if not tabel_spesialis.empty:

    # Menyiapkan data grafik
    df_grafik = tabel_spesialis.copy()

    # Nilai kosong menjadi nol khusus untuk grafik
    df_grafik['Jumlah Dokter RSWH'] = (
        df_grafik['Jumlah Dokter RSWH']
        .fillna(0)
    )

    # Menghitung jumlah dokter di fasilitas lain
    df_grafik['Fasilitas Lain'] = (
        df_grafik['Total Dokter']
        - df_grafik['Jumlah Dokter RSWH']
    )

    # Menghitung persentase serapan
    df_grafik['Persentase Serapan'] = (
        df_grafik['Jumlah Dokter RSWH']
        / df_grafik['Total Dokter'] * 100
    )

    # Mengurutkan dari total dokter terbanyak
    df_grafik = df_grafik.sort_values(
        'Total Dokter',
        ascending=False
    ).copy()

    custom_data = df_grafik[
        [
            'Total Dokter',
            'Jumlah Dokter RSWH',
            'Fasilitas Lain',
            'Persentase Serapan'
        ]
    ].to_numpy()

    # Membuat grafik vertikal bertumpuk
    fig_jumlah = go.Figure()

    # Dokter RSWH
    fig_jumlah.add_trace(
        go.Bar(
            name='RS Umum Wava Husada',
            x=df_grafik['Spesialis'],
            y=df_grafik['Jumlah Dokter RSWH'],
            customdata=custom_data,
            hovertemplate=(
                '<b>%{x}</b><br>'
                'Dokter RSWH: %{y:,.0f}<br>'
                'Total dokter: %{customdata[0]:,.0f}<br>'
                'Persentase serapan: %{customdata[3]:.2f}%'
                '<extra></extra>'
            )
        )
    )

    # Dokter fasilitas lain
    fig_jumlah.add_trace(
        go.Bar(
            name='Fasilitas Lain',
            x=df_grafik['Spesialis'],
            y=df_grafik['Fasilitas Lain'],
            customdata=custom_data,
            hovertemplate=(
                '<b>%{x}</b><br>'
                'Dokter di fasilitas lain: %{y:,.0f}<br>'
                'Total dokter: %{customdata[0]:,.0f}<br>'
                'Dokter RSWH: %{customdata[1]:,.0f}<br>'
                '<extra></extra>'
            )
        )
    )

    fig_jumlah.update_layout(
        title={
            'text': 'Perbandingan Jumlah Dokter RSWH dan Fasilitas Lain',
            'x': 0.02,
            'xanchor': 'left'
        },
        barmode='stack',
        height=700,
        xaxis_title='Spesialis',
        yaxis_title='Jumlah Dokter',
        legend_title='Lokasi Praktik',
        template='plotly_white',
        margin=dict(
            l=30,
            r=30,
            t=80,
            b=180
        ),
        xaxis=dict(
            tickangle=-55,
            automargin=True,
            tickfont=dict(size=10)
        ),
        yaxis=dict(
            rangemode='tozero',
            automargin=True
        ),
        hovermode='x unified',
        bargap=0.25
    )

    st.plotly_chart(
        fig_jumlah,
        use_container_width=True,
        config={
            'displaylogo': False
        }
    )

else:

    st.info(
        "Tidak ada data spesialis untuk divisualisasikan. "
        "Silakan ubah pilihan filter spesialis."
    )


# =====================================================
# 14. TABEL 1 - RINCIAN SPESIALIS
# =====================================================

st.markdown(
    "### Rincian Data Spesialis"
)

if not tabel_spesialis.empty:

    st.dataframe(
        tabel_spesialis.style.format(
            {
                'Total Dokter': '{:,.0f}',
                'Jumlah Dokter RSWH': '{:,.0f}',
                '% Serapan': '{:.2f}%'
            },
            na_rep=''
        ),
        use_container_width=True,
        hide_index=True,
        height=600
    )

    excel_spesialis = buat_excel(
        tabel_spesialis,
        "Data Spesialis"
    )

    st.download_button(
        label="📥 Download Tabel Spesialis (.xlsx)",
        data=excel_spesialis,
        file_name="tabel_spesialis.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_tabel_spesialis"
    )

else:

    st.info(
        "Tidak ada data untuk spesialis yang dipilih."
    )


st.caption(
    f"Jumlah dokter unik RSWH dalam tiga domisili: "
    f"{df_rswh['No'].nunique():,} dokter."
)


# =====================================================
# 15. PENGECEKAN DATA RSWH
# =====================================================

if not df_rswh.empty:

    with st.expander(
        "Pengecekan Data RS Umum Wava Husada"
    ):

        st.write("Nama fasilitas yang cocok:")

        st.write(
            sorted(
                df_rswh['Rumah Sakit']
                .dropna()
                .unique()
                .tolist()
            )
        )

        st.write("Daftar dokter RSWH:")

        df_rswh_detail = (
            df_rswh[
                [
                    'No',
                    'Nama',
                    'Spesialis',
                    'Rumah Sakit',
                    'Domisili'
                ]
            ]
            .drop_duplicates(
                subset=['No', 'Spesialis']
            )
            .reset_index(drop=True)
        )

        st.dataframe(
            df_rswh_detail,
            use_container_width=True,
            hide_index=True
        )

        excel_rswh = buat_excel(
            df_rswh_detail,
            "Detail RSWH"
        )

        st.download_button(
            label="📥 Download Detail RSWH (.xlsx)",
            data=excel_rswh,
            file_name="detail_dokter_rswh.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_detail_rswh"
        )

else:

    st.warning(
        "Tidak ditemukan dokter RSWH dalam cakupan Kota Batu, "
        "Kota Malang, dan Kabupaten Malang."
    )


# =====================================================
# 16. TABEL 2 - BERDASARKAN RUMAH SAKIT
# =====================================================

st.divider()

st.subheader(
    "2. Persebaran Dokter Berdasarkan Rumah Sakit"
)

st.caption(
    "Menampilkan rincian jenis spesialis dan jumlah dokter "
    "pada masing-masing fasilitas."
)

daftar_rs = sorted(
    df_long['Rumah Sakit']
    .dropna()
    .unique()
    .tolist()
)

filter_rs = st.multiselect(
    "Pilih Rumah Sakit",
    options=daftar_rs,
    default=[],
    placeholder="Pilih satu atau beberapa rumah sakit...",
    key="filter_rs_tabel2"
)

if filter_rs:

    df_rs = df_long[
        df_long['Rumah Sakit'].isin(filter_rs)
    ].copy()

else:

    df_rs = df_long.copy()


tabel_rs = (
    df_rs.groupby(
        ['Rumah Sakit', 'Spesialis']
    )['No']
    .nunique()
    .reset_index(name='Jumlah Dokter')
)

tabel_rs = tabel_rs.sort_values(
    ['Rumah Sakit', 'Spesialis']
).reset_index(drop=True)

tabel_rs.insert(
    0,
    'No',
    range(1, len(tabel_rs) + 1)
)

tabel_rs = tabel_rs[[
    'No',
    'Rumah Sakit',
    'Spesialis',
    'Jumlah Dokter'
]]

if not tabel_rs.empty:

    st.dataframe(
        tabel_rs,
        use_container_width=True,
        hide_index=True
    )

    excel_rs = buat_excel(
        tabel_rs,
        "Data Rumah Sakit"
    )

    st.download_button(
        label="📥 Download Tabel Rumah Sakit (.xlsx)",
        data=excel_rs,
        file_name="tabel_rumah_sakit.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_tabel_rs"
    )

else:

    st.info(
        "Tidak ada data untuk rumah sakit yang dipilih."
    )


# =====================================================
# 17. TABEL 3 - BERDASARKAN DOMISILI
# =====================================================

st.divider()

st.subheader(
    "3. Persebaran Dokter Berdasarkan Domisili"
)

st.caption(
    "Menampilkan jumlah dokter berdasarkan domisili fasilitas "
    "praktik, nama rumah sakit, dan jenis spesialis."
)


# -----------------------------------------------------
# 17A. FILTER DOMISILI
# -----------------------------------------------------

daftar_domisili = sorted(
    df_long['Domisili']
    .dropna()
    .unique()
    .tolist()
)

filter_dom = st.multiselect(
    "Pilih Domisili",
    options=daftar_domisili,
    default=[],
    placeholder="Pilih satu atau beberapa domisili...",
    key="filter_dom_tabel3"
)

if filter_dom:

    df_domisili = df_long[
        df_long['Domisili'].isin(filter_dom)
    ].copy()

else:

    df_domisili = df_long.dropna(
        subset=['Domisili']
    ).copy()


# -----------------------------------------------------
# 17B. MEMBUAT TABEL DOMISILI
# -----------------------------------------------------

tabel_domisili = (
    df_domisili.groupby(
        ['Domisili', 'Rumah Sakit', 'Spesialis']
    )['No']
    .nunique()
    .reset_index(name='Jumlah Dokter')
)

tabel_domisili = tabel_domisili.sort_values(
    ['Domisili', 'Rumah Sakit', 'Spesialis']
).reset_index(drop=True)

tabel_domisili.insert(
    0,
    'No',
    range(1, len(tabel_domisili) + 1)
)

tabel_domisili = tabel_domisili[[
    'No',
    'Domisili',
    'Rumah Sakit',
    'Spesialis',
    'Jumlah Dokter'
]]


# =====================================================
# 18. PETA PERSEBARAN DOKTER BERDASARKAN DOMISILI
# =====================================================

st.markdown(
    "### Peta Persebaran Dokter Indonesia"
)

st.caption(
    "Setiap lingkaran menunjukkan kabupaten/kota tempat "
    "dokter praktik. Ukuran dan warna lingkaran menunjukkan "
    "jumlah dokter unik pada wilayah tersebut. Arahkan kursor "
    "ke lingkaran untuk melihat rincian rumah sakit dan spesialis."
)


if not df_domisili.empty:

    try:

        # Mengambil data koordinat kabupaten/kota
        koordinat_wilayah = muat_koordinat_wilayah()

        # Ringkasan jumlah dokter dan fasilitas per wilayah
        ringkasan_peta = (
            df_domisili.groupby('Domisili')
            .agg(
                **{
                    'Jumlah Dokter': ('No', 'nunique'),
                    'Jumlah Fasilitas': ('Rumah Sakit', 'nunique')
                }
            )
            .reset_index()
        )

        # Membuat kunci wilayah untuk pencocokan koordinat
        ringkasan_peta['kunci'] = (
            ringkasan_peta['Domisili']
            .apply(kunci_wilayah)
        )

        # Menggabungkan dengan koordinat
        df_peta = ringkasan_peta.merge(
            koordinat_wilayah[
                [
                    'kunci',
                    'latitude',
                    'longitude'
                ]
            ],
            on='kunci',
            how='left'
        )

        # Menyiapkan rincian rumah sakit dan spesialis
        def buat_rincian_wilayah(wilayah):

            rincian = tabel_domisili[
                tabel_domisili['Domisili'] == wilayah
            ].sort_values(
                'Jumlah Dokter',
                ascending=False
            )

            jumlah_baris = len(rincian)

            batas_tampilan = 8

            daftar_rincian = []

            for _, baris in rincian.head(batas_tampilan).iterrows():

                teks = (
                    f"{baris['Rumah Sakit']} — "
                    f"{baris['Spesialis']}: "
                    f"{baris['Jumlah Dokter']} dokter"
                )

                daftar_rincian.append(teks)

            if jumlah_baris > batas_tampilan:

                sisa = jumlah_baris - batas_tampilan

                daftar_rincian.append(
                    f"... dan {sisa} rincian lainnya"
                )

            return "<br>".join(daftar_rincian)


        df_peta['Rincian'] = df_peta['Domisili'].apply(
            buat_rincian_wilayah
        )

        # Memisahkan wilayah yang tidak memiliki koordinat
        wilayah_tidak_ditemukan = df_peta[
            df_peta['latitude'].isna()
        ]['Domisili'].tolist()

        # Hanya mengambil wilayah yang memiliki koordinat
        df_peta = df_peta.dropna(
            subset=[
                'latitude',
                'longitude'
            ]
        ).copy()

        if not df_peta.empty:

            # Menghitung ukuran lingkaran
            nilai_maksimum = df_peta['Jumlah Dokter'].max()

            if nilai_maksimum > 0:

                df_peta['Ukuran Marker'] = (
                    12 +
                    np.sqrt(
                        df_peta['Jumlah Dokter'] / nilai_maksimum
                    ) * 35
                )

            else:

                df_peta['Ukuran Marker'] = 12

            # Membuat informasi hover
            hover_text = []

            for _, baris in df_peta.iterrows():

                informasi = (
                    f"<b>{baris['Domisili']}</b><br>"
                    f"Jumlah dokter unik: "
                    f"{baris['Jumlah Dokter']:,}<br>"
                    f"Jumlah fasilitas: "
                    f"{baris['Jumlah Fasilitas']:,}<br>"
                    f"<br><b>Rincian fasilitas:</b><br>"
                    f"{baris['Rincian']}"
                )

                hover_text.append(informasi)

            # Membuat peta
            fig_peta = go.Figure()

            fig_peta.add_trace(
                go.Scattergeo(
                    lon=df_peta['longitude'],
                    lat=df_peta['latitude'],
                    mode='markers',
                    text=df_peta['Domisili'],
                    hovertext=hover_text,
                    hovertemplate=(
                        '%{hovertext}'
                        '<extra></extra>'
                    ),
                    marker=dict(
                        size=df_peta['Ukuran Marker'],
                        sizemode='diameter',
                        color=df_peta['Jumlah Dokter'],
                        colorscale='Blues',
                        showscale=True,
                        colorbar=dict(
                            title='Jumlah Dokter'
                        ),
                        line=dict(
                            color='white',
                            width=1
                        ),
                        opacity=0.85
                    )
                )
            )

            # Pengaturan tampilan peta Indonesia
            fig_peta.update_layout(
                height=650,
                template='plotly_white',
                margin=dict(
                    l=10,
                    r=10,
                    t=20,
                    b=10
                ),
                geo=dict(
                    scope='asia',
                    projection=dict(
                        type='mercator'
                    ),
                    center=dict(
                        lat=-2.5,
                        lon=118
                    ),
                    lataxis=dict(
                        range=[-11.5, 6.5]
                    ),
                    lonaxis=dict(
                        range=[94, 142]
                    ),
                    showland=True,
                    landcolor='rgb(240, 244, 247)',
                    showocean=True,
                    oceancolor='rgb(224, 237, 246)',
                    showcountries=True,
                    countrycolor='rgb(180, 190, 200)',
                    coastlinecolor='rgb(170, 180, 190)',
                    showlakes=True,
                    lakecolor='rgb(224, 237, 246)'
                )
            )

            st.plotly_chart(
                fig_peta,
                use_container_width=True,
                config={
                    'displaylogo': False,
                    'scrollZoom': True
                }
            )

            # Informasi jumlah wilayah pada peta
            col_peta1, col_peta2 = st.columns(2)

            col_peta1.metric(
                "Wilayah pada Peta",
                f"{len(df_peta):,}"
            )

            col_peta2.metric(
                "Total Dokter pada Wilayah Terpilih",
                f"{df_peta['Jumlah Dokter'].sum():,}"
            )

        else:

            st.warning(
                "Tidak ditemukan wilayah yang cocok dengan "
                "data koordinat. Periksa kembali penulisan "
                "nama domisili."
            )

        # Informasi wilayah yang tidak berhasil dicocokkan
        if wilayah_tidak_ditemukan:

            st.warning(
                "Koordinat tidak ditemukan untuk wilayah: "
                + ", ".join(wilayah_tidak_ditemukan)
            )

    except Exception as e:

        st.warning(
            f"Peta belum dapat ditampilkan. Detail kesalahan: {e}"
        )

else:

    st.info(
        "Tidak ada data domisili untuk ditampilkan pada peta."
    )


st.caption(
    "Catatan: titik peta menunjukkan perkiraan titik pusat "
    "kabupaten/kota, bukan koordinat persis rumah sakit."
)

st.caption(
    "Sumber koordinat wilayah: "
    "GitHub - Geocode Wilayah Indonesia."
)


# =====================================================
# 19. TABEL 3 - RINCIAN PERSEBARAN DOKTER
# =====================================================

st.markdown(
    "### Rincian Data Berdasarkan Domisili"
)

if not tabel_domisili.empty:

    st.dataframe(
        tabel_domisili,
        use_container_width=True,
        hide_index=True
    )

    # Download Tabel 3
    excel_dom = buat_excel(
        tabel_domisili,
        "Data Domisili"
    )

    st.download_button(
        label="📥 Download Tabel Domisili (.xlsx)",
        data=excel_dom,
        file_name="tabel_domisili.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_tabel_domisili"
    )

else:

    st.info(
        "Tidak ada data untuk domisili yang dipilih."
    )


# =====================================================
# 20. INFORMASI DATA
# =====================================================

st.divider()

st.caption(
    f"Dataset akhir: {len(df):,} dokter | "
    f"Data praktik: {len(df_long):,} kombinasi dokter dan fasilitas."
)
