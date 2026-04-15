import streamlit as st
import os
import re
import io
import zipfile
from openpyxl import load_workbook
from copy import copy
from datetime import datetime

st.set_page_config(page_title="Split Excel per Pegawai", page_icon="📂", layout="centered")

st.markdown("""
<style>
#MainMenu, footer, header { visibility: hidden; }
.block-container { padding-top: 1.5rem; max-width: 750px; }
.file-item {
    display: flex; align-items: center; gap: 0.6rem;
    background: #f8fafc; border: 1px solid #e2e8f0;
    border-radius: 7px; padding: 0.5rem 0.9rem;
    margin-bottom: 0.35rem; font-size: 0.87rem;
}
.badge {
    background: #2563eb; color: white; font-weight: 700;
    font-size: 0.72rem; padding: 0.12rem 0.45rem;
    border-radius: 4px; min-width: 24px; text-align: center; flex-shrink: 0;
}
.fn   { flex: 1; color: #1e293b; }
.bln  { background: #dbeafe; color: #1d4ed8; font-size: 0.74rem;
        font-weight: 600; padding: 0.1rem 0.45rem; border-radius: 4px; white-space: nowrap; flex-shrink: 0; }
.bln-miss { background: #fef3c7; color: #92400e; font-size: 0.74rem;
            font-weight: 600; padding: 0.1rem 0.45rem; border-radius: 4px; white-space: nowrap; flex-shrink: 0; }
.pgw  { background: #dcfce7; color: #166534; font-size: 0.74rem;
        font-weight: 600; padding: 0.1rem 0.45rem; border-radius: 4px; white-space: nowrap; flex-shrink: 0; }
.pgw-miss { background: #fee2e2; color: #991b1b; font-size: 0.74rem;
            font-weight: 600; padding: 0.1rem 0.45rem; border-radius: 4px; white-space: nowrap; flex-shrink: 0; }
.log-box {
    background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 7px;
    padding: 0.8rem 1rem; font-family: 'Courier New', monospace;
    font-size: 0.82rem; max-height: 260px; overflow-y: auto; line-height: 1.85;
}
.lok  { color: #16a34a; }
.lerr { color: #dc2626; }
.linf { color: #2563eb; }
</style>
""", unsafe_allow_html=True)

# ── KAMUS BULAN ──────────────────────────────────────────────────────────────
BULAN_ID = {
    1:"Januari", 2:"Februari", 3:"Maret", 4:"April",
    5:"Mei", 6:"Juni", 7:"Juli", 8:"Agustus",
    9:"September", 10:"Oktober", 11:"November", 12:"Desember",
}
NAMA_BULAN_MAP = {
    "januari":1,"februari":2,"february":2,"maret":3,"march":3,
    "april":4,"mei":5,"may":5,"juni":6,"june":6,
    "juli":7,"july":7,"agustus":8,"august":8,
    "september":9,"oktober":10,"october":10,
    "november":11,"desember":12,"december":12,
}

# ── HELPERS ──────────────────────────────────────────────────────────────────

def format_size(b):
    if b < 1024: return f"{b} B"
    if b < 1048576: return f"{b/1024:.1f} KB"
    return f"{b/1048576:.1f} MB"

def bersihkan_nama(teks):
    """Hapus karakter yang tidak boleh ada di nama file/folder."""
    teks = str(teks).strip()
    teks = re.sub(r'[\\/*?:"<>|]', '', teks)
    teks = re.sub(r'\s+', ' ', teks)
    return teks.strip()

def deteksi_bulan(ws):
    """
    Cari periode bulan dari semua sel di baris 2.
    Return: (nomor_bulan int|None, tahun int|None)
    """
    import datetime as dt
    for cell in ws[2]:
        val = cell.value
        if val is None:
            continue
        # Objek datetime/date
        if isinstance(val, (datetime, dt.date)):
            return val.month, val.year
        # String
        if isinstance(val, str):
            teks = val.strip().lower()
            for nama, bln in NAMA_BULAN_MAP.items():
                if nama in teks:
                    th = re.search(r'\b(20\d{2}|19\d{2})\b', teks)
                    return bln, int(th.group()) if th else None
            m = re.search(r'\b(0?[1-9]|1[0-2])[\/\-](20\d{2}|19\d{2})\b', teks)
            if m: return int(m.group(1)), int(m.group(2))
            m = re.search(r'\b(20\d{2}|19\d{2})[\/\-](0?[1-9]|1[0-2])\b', teks)
            if m: return int(m.group(2)), int(m.group(1))
        # Serial Excel
        if isinstance(val, (int, float)) and 40000 < val < 60000:
            try:
                from openpyxl.utils.datetime import from_excel
                d = from_excel(int(val))
                return d.month, d.year
            except Exception:
                pass
    return None, None

def ambil_nama_pegawai(ws):
    """Ambil nilai dari sel C5."""
    val = ws["C5"].value
    if val is None:
        return None
    return bersihkan_nama(str(val))

def copy_workbook_bytes(raw_bytes):
    """Return bytes workbook yang sudah di-load ulang (preserve semua sheet)."""
    # Untuk output, kita kembalikan file asli apa adanya (hanya rename)
    return raw_bytes

def preview_semua(files):
    """Baca baris 2 dan C5 semua file untuk preview sebelum proses."""
    hasil = []
    for f in sorted(files, key=lambda x: x.name):
        try:
            wb = load_workbook(io.BytesIO(f.read()), data_only=True, read_only=True)
            ws = wb.worksheets[0]
            bulan, tahun = deteksi_bulan(ws)
            pegawai = ambil_nama_pegawai(ws)
            wb.close()
            f.seek(0)

            bulan_str = (BULAN_ID.get(bulan, "?") + (f" {tahun}" if tahun else "")) if bulan else None
            hasil.append({
                "nama_file": f.name,
                "size": f.size,
                "bulan": bulan,
                "tahun": tahun,
                "bulan_str": bulan_str,
                "pegawai": pegawai,
            })
        except Exception as e:
            f.seek(0)
            hasil.append({
                "nama_file": f.name, "size": f.size,
                "bulan": None, "tahun": None, "bulan_str": None, "pegawai": None,
            })
    return hasil

def proses_dan_zip(files, progress_cb=None):
    """
    Untuk setiap file:
      - Deteksi bulan dari baris 2
      - Ambil nama pegawai dari C5
      - Nama file output: Bulan_NamaPegawai.xlsx
      - Simpan ke folder: NamaBulan/
    Lalu zip semua folder → return bytes ZIP
    """
    logs = []
    zip_buf = io.BytesIO()
    total, errors = 0, 0

    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, f in enumerate(files):
            try:
                raw = f.read()
                wb = load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
                ws = wb.worksheets[0]
                bulan, tahun = deteksi_bulan(ws)
                pegawai = ambil_nama_pegawai(ws)
                wb.close()

                # Nama folder = "1. Januari", "2. Februari", dst.
                if bulan:
                    folder = f"{bulan}. {BULAN_ID[bulan]}"
                    bulan_prefix = BULAN_ID[bulan]
                else:
                    folder = "0. Bulan_Tidak_Diketahui"
                    bulan_prefix = "Bulan"

                # Nama file output
                nama_pegawai_bersih = pegawai if pegawai else f"Pegawai_{idx+1}"
                nama_output = f"{bulan_prefix}_{nama_pegawai_bersih}.xlsx"

                # Path dalam ZIP: Folder/NamaFile.xlsx
                zip_path = f"{folder}/{nama_output}"

                # Tulis file asli ke ZIP (format dipertahankan)
                zf.writestr(zip_path, raw)

                total += 1
                logs.append(("ok",
                    f"✓ {f.name}  →  {zip_path}"))

            except Exception as e:
                errors += 1
                logs.append(("err", f"✗ {f.name}  →  Error: {e}"))

            if progress_cb:
                progress_cb((idx + 1) / len(files))

    zip_buf.seek(0)
    return zip_buf.getvalue(), logs, total, errors


# ── UI ───────────────────────────────────────────────────────────────────────

st.title("📂 Split Excel per Pegawai")
st.caption("Upload 12 file Excel · Deteksi bulan (baris 2) & nama pegawai (C5) · Download ZIP terstruktur")
st.divider()

st.markdown("**Upload File Excel (maks. 12 file)**")
uploaded = st.file_uploader(
    "Pilih file",
    type=["xlsx", "xls", "xlsm"],
    accept_multiple_files=True,
)

if uploaded:
    if len(uploaded) > 12:
        st.warning(f"Terdeteksi {len(uploaded)} file. Hanya 12 file pertama yang akan diproses.")
        uploaded = uploaded[:12]

    # ── Preview ──────────────────────────────────────────────────────────────
    st.markdown("**Preview: Deteksi Bulan & Nama Pegawai**")
    info_list = preview_semua(uploaded)

    html = ""
    for i, info in enumerate(info_list, 1):
        bln_cls  = "bln"      if info["bulan_str"] else "bln-miss"
        bln_txt  = f"📅 {info['bulan_str']}" if info["bulan_str"] else "⚠️ Bulan tidak terdeteksi"
        pgw_cls  = "pgw"      if info["pegawai"]   else "pgw-miss"
        pgw_txt  = f"👤 {info['pegawai']}"   if info["pegawai"]   else "⚠️ C5 kosong"

        html += f"""
        <div class="file-item">
            <span class="badge">{i}</span>
            <span class="fn">{info['nama_file']}</span>
            <span class="{bln_cls}">{bln_txt}</span>
            <span class="{pgw_cls}">{pgw_txt}</span>
        </div>"""
    st.markdown(html, unsafe_allow_html=True)

    # Ringkasan
    n_bulan_ok   = sum(1 for x in info_list if x["bulan_str"])
    n_pegawai_ok = sum(1 for x in info_list if x["pegawai"])
    c1, c2, c3 = st.columns(3)
    c1.metric("Jumlah File", len(uploaded))
    c2.metric("Bulan Terdeteksi", f"{n_bulan_ok}/{len(uploaded)}")
    c3.metric("Nama Pegawai Terdeteksi", f"{n_pegawai_ok}/{len(uploaded)}")

    # Info struktur folder output
    if info_list:
        st.divider()
        st.markdown("**Preview Struktur ZIP Output**")
        folder_map = {}
        for info in info_list:
            if info["bulan"]:
                folder = f"{info['bulan']}. {BULAN_ID[info['bulan']]}"
            else:
                folder = "0. Bulan_Tidak_Diketahui"
            bulan_prefix = BULAN_ID.get(info["bulan"], "Bulan") if info["bulan"] else "Bulan"
            pgw = info["pegawai"] or "Pegawai_?"
            nama_file = f"{bulan_prefix}_{pgw}.xlsx"
            folder_map.setdefault(folder, []).append(nama_file)

        # Urutkan folder berdasarkan nomor bulan
        def sort_folder(k):
            m = re.match(r'^(\d+)\.', k)
            return int(m.group(1)) if m else 99
        folder_map_sorted = dict(sorted(folder_map.items(), key=lambda x: sort_folder(x[0])))

        tree_md = "```\n📦 hasil.zip\n"
        for folder, files_in in folder_map_sorted.items():
            tree_md += f"├── 📁 {folder}/\n"
            for fn in files_in:
                tree_md += f"│   └── 📄 {fn}\n"
        tree_md += "```"
        st.markdown(tree_md)

    st.divider()

    nama_zip = st.text_input("Nama file ZIP output", value="hasil_excel.zip")
    if not nama_zip.endswith(".zip"):
        nama_zip += ".zip"

    if st.button("⚙️ Proses & Buat ZIP", use_container_width=True, type="primary"):
        # Reset seek semua file
        for f in uploaded:
            f.seek(0)

        bar = st.progress(0, text="Memproses file...")
        result_zip, logs, total, errors = proses_dan_zip(
            uploaded,
            progress_cb=lambda v: bar.progress(v, text=f"Memproses... {int(v*100)}%"),
        )
        bar.progress(1.0, text="Selesai!")

        # Log
        st.markdown("**Log Proses**")
        log_html = '<div class="log-box">'
        for level, msg in logs:
            css = "lok" if level == "ok" else "lerr"
            log_html += f'<div class="{css}">{msg}</div>'
        log_html += '<div class="linf">─────────────────────────────────────────</div>'
        log_html += f'<div class="linf">Berhasil: {total} file | Gagal: {errors} file</div>'
        log_html += '</div>'
        st.markdown(log_html, unsafe_allow_html=True)

        if total > 0:
            st.download_button(
                label=f"⬇️ Download {nama_zip}",
                data=result_zip,
                file_name=nama_zip,
                mime="application/zip",
                use_container_width=True,
            )
        else:
            st.error("Tidak ada file yang berhasil diproses.")

else:
    st.info("☝️ Upload file Excel (hingga 12 file) untuk mulai.", icon="📂")

    # Panduan
    with st.expander("ℹ️ Panduan penggunaan"):
        st.markdown("""
        **Yang harus ada di setiap file Excel:**
        - **Baris 2** → berisi periode/bulan (contoh: *Januari 2025*, *01/2025*, atau sel tanggal)
        - **Sel C5** → berisi nama pegawai

        **Hasil ZIP:**
        ```
        📦 hasil_excel.zip
        ├── 📁 Januari 2025/
        │   └── 📄 Januari_Budi Santoso.xlsx
        ├── 📁 Februari 2025/
        │   └── 📄 Februari_Siti Rahayu.xlsx
        └── ...
        ```
        """)
