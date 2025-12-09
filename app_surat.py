import streamlit as st
import pandas as pd
from datetime import datetime, date
import os
from fpdf import FPDF
import io

# Konfigurasi Halaman
st.set_page_config(page_title="Sistem Penomoran KURI", layout="wide")

# Nama file database
DB_FILE = 'data_surat.csv'

# --- FUNGSI UTAMA ---

def load_data():
    """Memuat data dari CSV"""
    required_columns = ["No", "Jenis", "Tanggal", "Kode_Klasifikasi", "Kepada", "Perihal", "Keterangan", "Nomor_Surat"]
    
    if not os.path.exists(DB_FILE):
        return pd.DataFrame(columns=required_columns)
    
    df = pd.read_csv(DB_FILE)
    # Pastikan kolom Tanggal dikenali sebagai datetime
    df['Tanggal'] = pd.to_datetime(df['Tanggal']).dt.date
    return df

def save_data(df):
    """Menyimpan data ke CSV"""
    df.to_csv(DB_FILE, index=False)

def get_next_number(df, skip_count=0):
    """Menghitung nomor urut dengan opsi skip"""
    if len(df) == 0:
        current_max = 0
    else:
        current_max = df["No"].max()
    return current_max + 1 + skip_count

# --- GENERATE PDF SATUAN (SURAT) ---
def generate_single_pdf(nomor, perihal, tanggal, kepada, keterangan, jenis):
    pdf = FPDF()
    pdf.add_page()
    
    # KOP SURAT
    pdf.set_font("Arial", 'B', 14)
    pdf.cell(0, 10, "KURI - SISTEM ADMINISTRASI", ln=True, align='C') # Updated to KURI
    pdf.set_font("Arial", size=10)
    pdf.cell(0, 5, "Dokumen ini digenerate secara otomatis", ln=True, align='C')
    pdf.line(10, 25, 200, 25)
    pdf.ln(20)

    # JUDUL SURAT 
    if "Keputusan" in jenis or "Perjanjian" in jenis:
        pdf.set_font("Arial", 'B', 12)
        pdf.cell(0, 5, jenis.upper(), ln=True, align='C')
        pdf.cell(0, 5, f"NOMOR: {nomor}", ln=True, align='C')
        pdf.ln(10)
    
    # INFO SURAT
    pdf.set_font("Arial", size=12)
    
    # Tanggal
    tgl_str = tanggal.strftime('%d-%m-%Y')
    pdf.cell(0, 10, f"Tanggal: {tgl_str}", ln=True, align='R')

    if "Keputusan" not in jenis and "Perjanjian" not in jenis:
        pdf.cell(30, 8, "Nomor", 0, 0)
        pdf.cell(5, 8, ":", 0, 0)
        pdf.cell(0, 8, nomor, 0, 1)
        
        pdf.cell(30, 8, "Perihal", 0, 0)
        pdf.cell(5, 8, ":", 0, 0)
        pdf.cell(0, 8, perihal, 0, 1)
        pdf.ln(5)

    if kepada and kepada != "-":
        pdf.cell(0, 8, "Kepada Yth,", ln=True)
        pdf.set_font("Arial", 'B', 12)
        pdf.cell(0, 8, kepada, ln=True)
        pdf.set_font("Arial", size=12)
        pdf.ln(5)

    pdf.ln(5)
    pdf.multi_cell(0, 8, keterangan)
    
    pdf.ln(20)
    pdf.cell(120)
    pdf.cell(0, 8, "( __________________ )", ln=True)
    
    return pdf.output(dest='S').encode('latin-1')

# --- GENERATE PDF REKAP (LAPORAN) ---
def generate_recap_pdf(df, start_date, end_date):
    pdf = FPDF(orientation='L', format='A4') # Landscape agar muat tabel
    pdf.add_page()
    pdf.set_font("Arial", 'B', 16)
    pdf.cell(0, 10, "LAPORAN REKAPITULASI SURAT KURI", ln=True, align='C')
    pdf.set_font("Arial", size=10)
    pdf.cell(0, 10, f"Periode: {start_date} s.d {end_date}", ln=True, align='C')
    pdf.ln(10)

    # Header Tabel
    pdf.set_font("Arial", 'B', 10)
    pdf.set_fill_color(200, 220, 255)
    pdf.cell(15, 10, "No", 1, 0, 'C', 1)
    pdf.cell(30, 10, "Tanggal", 1, 0, 'C', 1)
    pdf.cell(60, 10, "Nomor Surat", 1, 0, 'C', 1)
    pdf.cell(40, 10, "Tujuan", 1, 0, 'C', 1)
    pdf.cell(130, 10, "Perihal", 1, 1, 'C', 1)

    # Isi Data
    pdf.set_font("Arial", size=9)
    for index, row in df.iterrows():
        tgl = row['Tanggal'].strftime('%d-%m-%Y') if isinstance(row['Tanggal'], date) else str(row['Tanggal'])
        
        # Sederhanakan string agar tidak merusak tabel PDF
        perihal_short = (row['Perihal'][:75] + '...') if len(str(row['Perihal'])) > 75 else str(row['Perihal'])
        kepada_short = (row['Kepada'][:20] + '..') if len(str(row['Kepada'])) > 20 else str(row['Kepada'])

        pdf.cell(15, 8, str(row['No']), 1, 0, 'C')
        pdf.cell(30, 8, tgl, 1, 0, 'C')
        pdf.cell(60, 8, str(row['Nomor_Surat']), 1, 0)
        pdf.cell(40, 8, kepada_short, 1, 0)
        pdf.cell(130, 8, perihal_short, 1, 1)

    return pdf.output(dest='S').encode('latin-1')

# --- GENERATE EXCEL ---
def generate_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False, sheet_name='Data Surat')
    return output.getvalue()


# --- UI APLIKASI ---

st.title("🗃️ Sistem Penomoran KURI")

df = load_data()

# --- SIDEBAR: INPUT ---
with st.sidebar:
    st.header("📝 Buat Nomor Baru")
    
    with st.form("main_form"):
        jenis_surat = st.selectbox(
            "1. Jenis Surat", 
            ["Surat Masuk", "Surat Keluar", "Surat Keputusan (SK)", "Perjanjian Kerjasama (MOU)"]
        )
        kode_klasifikasi = st.text_input("2. Kode Klasifikasi", placeholder="Cth: 005, ADM")
        tanggal = st.date_input("3. Tanggal")
        
        st.write("---")
        pakai_skip = st.checkbox("Lewatkan 5 Nomor? (Backdate)")
        
        skip_count = 5 if pakai_skip else 0
        calon_no_urut = get_next_number(df, skip_count)
        
        tahun = tanggal.year
        
        # LOGIKA FORMAT NOMOR BARU (KURI)
        if jenis_surat in ["Surat Masuk", "Surat Keluar"]:
            preview_nomor = f"{kode_klasifikasi}/{calon_no_urut}-KURI"
        elif jenis_surat == "Surat Keputusan (SK)":
            preview_nomor = f"{kode_klasifikasi}/SK-{calon_no_urut}/KURI/{tahun}"
        elif jenis_surat == "Perjanjian Kerjasama (MOU)":
            preview_nomor = f"{kode_klasifikasi}/{calon_no_urut}/KURI/{tahun}"

        st.info(f"🔢 Preview: **{preview_nomor}**")
        if pakai_skip:
            st.warning(f"Nomor {calon_no_urut - 5} s.d {calon_no_urut - 1} akan dikosongkan.")

        kepada = st.text_input("Kepada / Tujuan")
        perihal = st.text_input("Perihal")
        keterangan = st.text_area("Keterangan", height=100)

        st.write("---")
        submit = st.form_submit_button("✅ Simpan")

if submit:
    if not kode_klasifikasi:
        st.error("Kode Klasifikasi wajib diisi!")
    else:
        df = load_data()
        final_no_urut = get_next_number(df, skip_count)
        
        # Generate Final String
        if jenis_surat in ["Surat Masuk", "Surat Keluar"]:
            final_nomor_surat = f"{kode_klasifikasi}/{final_no_urut}-KURI"
        elif jenis_surat == "Surat Keputusan (SK)":
            final_nomor_surat = f"{kode_klasifikasi}/SK-{final_no_urut}/KURI/{tanggal.year}"
        elif jenis_surat == "Perjanjian Kerjasama (MOU)":
            final_nomor_surat = f"{kode_klasifikasi}/{final_no_urut}/KURI/{tanggal.year}"
            
        new_data = pd.DataFrame({
            "No": [final_no_urut],
            "Jenis": [jenis_surat],
            "Tanggal": [tanggal],
            "Kode_Klasifikasi": [kode_klasifikasi],
            "Kepada": [kepada],
            "Perihal": [perihal],
            "Keterangan": [keterangan],
            "Nomor_Surat": [final_nomor_surat]
        })
        
        # Pastikan format tanggal konsisten di dataframe utama
        new_data['Tanggal'] = pd.to_datetime(new_data['Tanggal']).dt.date
        
        df = pd.concat([df, new_data], ignore_index=True)
        save_data(df)
        
        st.sidebar.success(f"Sukses! Nomor: {final_nomor_surat}")
        
        pdf_bytes = generate_single_pdf(final_nomor_surat, perihal, tanggal, kepada, keterangan, jenis_surat)
        st.sidebar.download_button(
            label="📄 Download Surat Ini",
            data=pdf_bytes,
            file_name=f"{jenis_surat[:3]}_{final_nomor_surat.replace('/', '_')}.pdf",
            mime="application/pdf"
        )

# --- MAIN AREA: LAPORAN & EXPORT ---
st.subheader("📊 Laporan & Ekspor Data")

# 1. Filter Tanggal
col_date1, col_date2 = st.columns(2)
with col_date1:
    # Default: 30 hari terakhir
    today = date.today()
    start_date = st.date_input("Dari Tanggal", value=today.replace(day=1))
with col_date2:
    end_date = st.date_input("Sampai Tanggal", value=today)

# Filter DataFrame
df_view = load_data()
mask = (df_view['Tanggal'] >= start_date) & (df_view['Tanggal'] <= end_date)
df_filtered = df_view.loc[mask]

st.info(f"Menampilkan **{len(df_filtered)}** surat dalam periode tersebut.")

# 2. Tombol Ekspor
col_exp1, col_exp2 = st.columns(2)

with col_exp1:
    if not df_filtered.empty:
        excel_data = generate_excel(df_filtered)
        st.download_button(
            label="📥 Download Laporan Excel",
            data=excel_data,
            file_name=f'Laporan_KURI_{start_date}_{end_date}.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )

with col_exp2:
    if not df_filtered.empty:
        pdf_recap = generate_recap_pdf(df_filtered, start_date, end_date)
        st.download_button(
            label="📥 Download Laporan PDF (Rekap)",
            data=pdf_recap,
            file_name=f'Laporan_KURI_{start_date}_{end_date}.pdf',
            mime='application/pdf'
        )

# 3. Tabel Preview
st.dataframe(
    df_filtered.sort_values(by="No", ascending=False), 
    use_container_width=True,
    hide_index=True
)

# Indikator Backdate
st.caption("*Tips: Gunakan filter tanggal di atas untuk membatasi data yang akan didownload sebagai Excel/PDF.*")