import io
import json
import re
import tempfile
import zipfile

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, Side

st.set_page_config(page_title="Material Backbone — MTO & Nesting Tool", layout="wide")


# =========================================================
# TEMA UI: DARK TEAL HEXAGON + PARALLAX + INNER PANEL
# =========================================================
if "active_page" not in st.session_state:
    st.session_state["active_page"] = "home"

st.markdown("""
<style>
    /* Parallax background utama dark teal-navy */
    .stApp {
        background:
            radial-gradient(circle at 50% 18%, rgba(36, 118, 148, 0.32) 0%, rgba(7, 25, 35, 0.0) 55%),
            linear-gradient(180deg, #071923 0%, #0f2f3f 48%, #091e29 100%);
        background-attachment: fixed;
        color: #f0f6fa;
    }
    header[data-testid="stHeader"] {
        background: rgba(7, 25, 35, 0.85);
        border-bottom: 1px solid rgba(255, 255, 255, 0.12);
    }

    /* Top navbar */
    .top-nav {
        display: flex;
        justify-content: space-between;
        align-items: center;
        padding: 12px 24px;
        border-bottom: 1px solid rgba(255, 255, 255, 0.18);
        margin-bottom: 20px;
        background: rgba(7, 25, 35, 0.55);
        backdrop-filter: blur(6px);
    }
    .brand-logo {
        font-size: 1.5rem;
        font-weight: 800;
        letter-spacing: 2px;
        color: #ffffff;
    }
    .brand-badge {
        border: 1px solid rgba(255, 255, 255, 0.65);
        padding: 4px 12px;
        font-size: 0.78rem;
        letter-spacing: 1px;
        color: #e6f2f8;
        text-transform: uppercase;
    }

    /* Hero section dengan parallax layer */
    .hero-box {
        position: relative;
        overflow: hidden;
        text-align: center;
        padding: 54px 20px 42px 20px;
        background:
            repeating-linear-gradient(
                -28deg,
                rgba(255, 255, 255, 0.025) 0px,
                rgba(255, 255, 255, 0.025) 1px,
                transparent 1px,
                transparent 28px
            ),
            radial-gradient(circle at 50% 35%, rgba(28, 92, 118, 0.45) 0%, rgba(7, 25, 35, 0.15) 75%);
        background-attachment: fixed;
        border-bottom: 1px solid rgba(255, 255, 255, 0.12);
        margin-bottom: 34px;
    }
    .hero-sub {
        font-size: 0.85rem;
        letter-spacing: 2.5px;
        text-transform: uppercase;
        color: #c5dde8;
        margin-bottom: 8px;
    }
    .hero-title {
        font-size: 3.1rem;
        font-weight: 300;
        letter-spacing: 4px;
        color: #ffffff;
        margin: 0;
        line-height: 1.1;
    }
    .hero-title b {
        font-weight: 800;
    }
    .hero-tag {
        font-size: 0.9rem;
        letter-spacing: 3px;
        text-transform: uppercase;
        color: #a9ccd9;
        margin-top: 8px;
    }

    /* Kartu Hexagon */
    .hex-wrap {
        display: flex;
        justify-content: center;
        margin-bottom: 10px;
    }
    .hex-card {
        width: 240px;
        height: 215px;
        background: linear-gradient(155deg, rgba(21, 58, 76, 0.95) 0%, rgba(9, 28, 38, 0.96) 100%);
        clip-path: polygon(50% 0%, 96% 24%, 96% 76%, 50% 100%, 4% 76%, 4% 24%);
        display: flex;
        flex-direction: column;
        justify-content: center;
        align-items: center;
        text-align: center;
        padding: 20px;
        border: 1px solid rgba(255, 255, 255, 0.25);
        box-shadow: 0 12px 28px rgba(0, 0, 0, 0.35);
        transition: transform 0.28s cubic-bezier(0.22, 1, 0.36, 1), box-shadow 0.28s ease, background 0.28s ease;
        will-change: transform;
    }
    .hex-card:hover {
        transform: translateY(-7px) scale(1.02);
        box-shadow: 0 20px 38px rgba(0, 0, 0, 0.48);
        background: linear-gradient(155deg, rgba(31, 86, 112, 0.98) 0%, rgba(12, 38, 52, 0.98) 100%);
    }
    .hex-title {
        font-size: 0.98rem;
        font-weight: 700;
        letter-spacing: 1.5px;
        text-transform: uppercase;
        color: #ffffff;
        margin-bottom: 6px;
    }
    .hex-desc {
        font-size: 0.74rem;
        color: #b7d3df;
        line-height: 1.35;
        max-width: 170px;
    }

    /* Desain seragam di dalam modul / tab */
    .module-header {
        background: linear-gradient(90deg, rgba(20, 62, 82, 0.85) 0%, rgba(10, 31, 43, 0.55) 100%);
        border-left: 4px solid #5bc0de;
        border-top: 1px solid rgba(255, 255, 255, 0.14);
        border-right: 1px solid rgba(255, 255, 255, 0.10);
        border-bottom: 1px solid rgba(255, 255, 255, 0.10);
        padding: 16px 22px;
        margin-bottom: 18px;
    }
    .module-header h2, .module-header h3 {
        margin: 0 0 4px 0;
        color: #ffffff;
        letter-spacing: 1px;
        text-transform: uppercase;
        font-weight: 700;
    }
    .module-kicker {
        font-size: 0.74rem;
        letter-spacing: 2px;
        text-transform: uppercase;
        color: #8fd3e8;
        margin-bottom: 4px;
    }

    div[data-testid="stExpander"],
    div[data-testid="stForm"],
    div[data-testid="stMetric"] {
        background: rgba(9, 29, 40, 0.72);
        border: 1px solid rgba(255, 255, 255, 0.18);
        border-radius: 0px;
    }
    div[data-testid="stMetric"] {
        padding: 12px 16px;
    }
    div[data-testid="stDataFrame"] {
        border: 1px solid rgba(143, 211, 232, 0.55);
        border-radius: 0px;
        background: rgba(7, 23, 32, 0.65);
    }
    div[data-testid="stFileUploader"] > section {
        background: rgba(11, 36, 49, 0.65);
        border: 1px dashed rgba(143, 211, 232, 0.55);
        border-radius: 0px;
    }
    div[data-testid="stAlert"] {
        border-radius: 0px;
        border: 1px solid rgba(255, 255, 255, 0.2);
    }
    hr {
        border-color: rgba(255, 255, 255, 0.16) !important;
    }

    /* Tombol outline kotak tajam ala referensi */
    div.stButton > button, div.stDownloadButton > button, div[data-testid="stFormSubmitButton"] > button {
        background: rgba(10, 32, 44, 0.55);
        color: #ffffff;
        border: 1.5px solid rgba(255, 255, 255, 0.85);
        border-radius: 0px;
        padding: 0.42rem 1.2rem;
        font-size: 0.78rem;
        font-weight: 600;
        letter-spacing: 1.4px;
        text-transform: uppercase;
        transition: all 0.2s ease;
    }
    div.stButton > button:hover, div.stDownloadButton > button:hover, div[data-testid="stFormSubmitButton"] > button:hover {
        background: #ffffff;
        color: #071923;
        border-color: #ffffff;
    }

    /* Footer */
    .footer-box {
        margin-top: 48px;
        padding: 20px 10px 8px 10px;
        border-top: 1px solid rgba(255, 255, 255, 0.16);
        text-align: center;
        font-size: 0.76rem;
        color: #9bbbc9;
        letter-spacing: 0.6px;
    }

    /* Kontras label, radio, checkbox & file uploader */
    label,
    .stMarkdown,
    .stCaption,
    [data-testid="stWidgetLabel"] p,
    [data-testid="stRadio"] label span,
    [data-testid="stCheckbox"] label span,
    [data-testid="stFileUploaderDropzone"] small,
    [data-testid="stFileUploaderDropzone"] span,
    [data-testid="stFileUploaderDropzone"] div {
        color: #eaf6fb !important;
    }
    [data-testid="stFileUploaderDropzone"] button {
        background: #e6f2f8 !important;
        color: #071923 !important;
        border: 1px solid #ffffff !important;
        font-weight: 700 !important;
    }
    [data-testid="stFileUploaderDropzone"] button svg {
        fill: #071923 !important;
        color: #071923 !important;
    }

    /* Input teks & number input */
    input[type="text"],
    input[type="number"],
    input[type="password"],
    textarea {
        color: #0b1f29 !important;
        background-color: #f4f9fc !important;
    }

    /* Header expander gelap & kontras */
    [data-testid="stExpander"] > details > summary,
    [data-testid="stExpander"] summary,
    [data-testid="stExpander"] summary span,
    [data-testid="stExpander"] summary p,
    [data-testid="stExpander"] summary svg {
        background-color: #0b2634 !important;
        color: #f2f9fc !important;
        fill: #f2f9fc !important;
    }

    /* Inline code kontras */
    code,
    .stMarkdown code,
    .stCaption code,
    [data-testid="stMarkdownContainer"] code {
        background-color: rgba(15, 58, 78, 0.92) !important;
        color: #7ee0ff !important;
        border: 1px solid rgba(126, 224, 255, 0.35) !important;
        border-radius: 2px !important;
        padding: 1px 5px !important;
    }

    /* Bingkai tegas pada st.data_editor */
    [data-testid="stDataEditor"] {
        background-color: #f4f9fc !important;
        border: 2px solid #5bc0de !important;
        border-radius: 0px !important;
        box-shadow: inset 0 0 0 1px rgba(15, 47, 63, 0.35) !important;
    }
    [data-testid="stDataEditor"]::after {
        display: none !important;
    }

    /* Tabel HTML bergaris penuh untuk audit / preview MTO */
    .mto-grid-wrap {
        width: 100%;
        max-height: 420px;
        overflow: auto;
        border: 1.5px solid #5bc0de;
        background: #09212e;
        margin-bottom: 14px;
    }
    .mto-grid-table {
        width: 100%;
        border-collapse: collapse;
        font-size: 0.82rem;
        color: #eaf6fb;
    }
    .mto-grid-table th {
        position: sticky;
        top: 0;
        z-index: 2;
        background: #0f384c;
        color: #ffffff;
        border: 1px solid rgba(143, 211, 232, 0.55);
        padding: 8px 10px;
        text-align: left;
        white-space: nowrap;
        font-weight: 700;
        letter-spacing: 0.4px;
    }
    .mto-grid-table td {
        border: 1px solid rgba(143, 211, 232, 0.30);
        padding: 7px 10px;
        white-space: nowrap;
    }
    .mto-grid-table tbody tr:nth-child(even) {
        background: rgba(15, 47, 63, 0.45);
    }
    .mto-grid-table tbody tr:hover {
        background: rgba(36, 118, 148, 0.35);
    }
</style>
""", unsafe_allow_html=True)


def render_module_header(kicker, title, subtitle=""):
    sub_html = f'<div style="font-size:0.86rem;color:#c3dce7;">{subtitle}</div>' if subtitle else ""
    st.markdown(f"""
    <div class="module-header">
        <div class="module-kicker">{kicker}</div>
        <h3>{title}</h3>
        {sub_html}
    </div>
    """, unsafe_allow_html=True)


def render_tabel_bergaris_html(df):
    """Render DataFrame menjadi tabel HTML dengan garis sel penuh (horizontal & vertikal)."""
    if df is None or df.empty:
        st.info("Belum ada baris data untuk ditampilkan.")
        return

    cols = list(df.columns)
    th_html = "".join(f"<th>{col}</th>" for col in cols)
    body_rows = []
    for _, row in df.iterrows():
        tds = []
        for col in cols:
            val = row[col]
            txt = "" if pd.isna(val) else str(val)
            txt = (
                txt.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
            tds.append(f"<td>{txt}</td>")
        body_rows.append(f"<tr>{''.join(tds)}</tr>")

    html = (
        '<div class="mto-grid-wrap">'
        '<table class="mto-grid-table">'
        f"<thead><tr>{th_html}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody>"
        "</table></div>"
    )
    st.markdown(html, unsafe_allow_html=True)


# =========================================================
# BAGIAN 1: LOGIKA DATABASE, BOM, NESTING & EXIM SUBCON
# =========================================================

def is_fastener_item(teks):
    """Deteksi item baut, mur, ring, clip, anchor, stud, serta abrasive/sandblast."""
    t = str(teks).upper().strip()
    if re.search(r"\b(BM|NM|WM)\s*\d", t):
        return True
    kata_kunci = [
        "CLIP", "M-CLIP", "BOLT", "NUT", "WASHER", "STUD", "ANCHOR",
        "BAUT", "MUR", "RING", "SCREW",
        "ABBRASIVE", "ABRASIVE", "SANDBLAST", "GRIT",
    ]
    return any(k in t for k in kata_kunci)


def parse_plate_spec(teks):
    """Parse PL16x40 / PLT10x140 / PL 8 * 96 -> (tebal_str, lebar_float) atau None."""
    s = str(teks).strip()
    m = re.match(
        r"^(?:PLT?|PLAT|PELAT)\s*(\d+(?:[.,]\d+)?)\s*[xX*@]\s*(\d+(?:[.,]\d+)?)",
        s,
        flags=re.IGNORECASE,
    )
    if not m:
        return None
    tebal = m.group(1).replace(",", ".")
    lebar = float(m.group(2).replace(",", "."))
    return tebal, lebar


def normalisasi_keyword_mto(kw):
    """Normalisasi alias profil IFC ke format kode database (contoh: ROUND_BAR_Ø10 -> RB10)."""
    s = str(kw).strip()
    m = re.search(r"ROUND[_\s-]*BAR[_\s-]*[ØO]?(\d+(?:[.,]\d+)?)", s, flags=re.IGNORECASE)
    if m:
        return f"RB{m.group(1).replace(',', '.')}"
    return s


def bulk_replace_mto(df, cari, ganti_code, ganti_grade="", set_stok_len=None, set_stok_wid=None, merge_same=False):
    out = df.copy()
    cari_norm = str(cari).strip().lower()
    if cari_norm:
        mask = out["Code / Keyword"].astype(str).str.lower().str.contains(re.escape(cari_norm), na=False)
        if ganti_code.strip():
            out.loc[mask, "Code / Keyword"] = ganti_code.strip()
        if ganti_grade.strip():
            out.loc[mask, "Grade"] = ganti_grade.strip()
        if set_stok_len is not None and set_stok_len > 0:
            out.loc[mask, "Stok Length (mm)"] = float(set_stok_len)
        if set_stok_wid is not None and set_stok_wid > 0:
            out.loc[mask, "Stok Width (mm)"] = float(set_stok_wid)

    if merge_same and not out.empty:
        grp_cols = ["Code / Keyword", "Grade", "Mode", "Length (mm)", "Width (mm)", "Stok Length (mm)", "Stok Width (mm)"]
        for col in grp_cols:
            if col not in out.columns:
                out[col] = ""
        out["Qty"] = pd.to_numeric(out["Qty"], errors="coerce").fillna(0)
        out = (
            out.groupby(grp_cols, as_index=False, dropna=False)
            .agg({
                "Reff Dwg": "first",
                "Qty": "sum",
                "Remarks": lambda s: " | ".join(dict.fromkeys([str(x) for x in s if pd.notna(x) and str(x).strip()]))[:120],
            })
        )
        cols_order = [
            "Reff Dwg", "Code / Keyword", "Grade", "Mode",
            "Length (mm)", "Width (mm)", "Qty",
            "Stok Length (mm)", "Stok Width (mm)", "Remarks",
        ]
        out = out[[c for c in cols_order if c in out.columns]]
    return out


def baca_database(file_upload):
    """Baca Excel database material (Kolom A=Kode, B=Nama, C=Satuan, D=Grade, K=Berat)."""
    df_raw = pd.read_excel(file_upload, header=None, engine="openpyxl")
    hasil = []
    for _, row in df_raw.iterrows():
        if len(row) < 11:
            continue
        kode, nama, satuan, grade, berat = row[0], row[1], row[2], row[3], row[10]
        if pd.isna(kode) or not isinstance(kode, str) or pd.isna(satuan):
            continue
        try:
            berat_f = float(berat) if pd.notna(berat) else 0.0
        except (ValueError, TypeError):
            berat_f = 0.0

        satuan_str = str(satuan).strip()
        nama_str = str(nama) if pd.notna(nama) else ""
        teks_cek = f"{satuan_str} {nama_str}".lower()
        is_plate = any(k in teks_cek for k in ["lembar", "sheet", "plate", "plat", "pelat", "checkered"])
        hasil.append({
            "Code": kode.strip(),
            "Material Description": nama_str.strip(),
            "Unit": satuan_str,
            "Grade": str(grade).strip() if pd.notna(grade) else "",
            "Berat": berat_f,
            "Mode": "2D" if is_plate else "1D",
        })
    return pd.DataFrame(hasil)


def baca_bom_partlist(file_upload):
    """Baca BOM Excel format EMI/Tekla (sheet 'Part list', header di baris 10)."""
    df_raw = pd.read_excel(file_upload, sheet_name="Part list", skiprows=9)
    df_valid = df_raw.dropna(subset=["PartMark", "Description"]).copy()
    df_valid = df_valid[pd.to_numeric(df_valid["S/N"], errors="coerce").notna()]

    non_grating = []
    grating_vendor = []

    for _, r in df_valid.iterrows():
        desc = str(r["Description"]).strip()
        grade = str(r["Grade"]).strip() if pd.notna(r["Grade"]) else ""
        length = float(r["Length"]) if pd.notna(r["Length"]) else 0.0
        qty = int(float(r["Qty"])) if pd.notna(r["Qty"]) else 1
        assy = str(r["AssemblyMark"]).strip() if pd.notna(r["AssemblyMark"]) else ""
        s_area = float(r["S/Area"]) if pd.notna(r["S/Area"]) else 0.0
        t_weight = float(r["T Weight"]) if pd.notna(r["T Weight"]) else 0.0
        remarks = str(r["Remarks"]).strip() if pd.notna(r["Remarks"]) else ""

        is_grating = ("wb" in grade.lower()) or ("grating" in desc.lower())

        if is_grating:
            grating_vendor.append({
                "AssemblyMark": assy,
                "PartMark": str(r["PartMark"]).strip(),
                "Description": desc,
                "Grade": grade,
                "Length (mm)": length,
                "Qty": qty,
                "S/Area (m2)": round(s_area, 2),
                "T Weight (kg)": round(t_weight, 2),
                "Remarks": remarks,
            })
        else:
            spec_pl = parse_plate_spec(desc)
            if spec_pl:
                tebal, lebar = spec_pl
                keyword = f"PL{tebal}"
                mode = "2D"
            else:
                keyword = desc
                lebar = 0.0
                mode = "1D"

            non_grating.append({
                "Reff Dwg": assy,
                "Code / Keyword": keyword,
                "Grade": grade,
                "Mode": mode,
                "Length (mm)": length,
                "Width (mm)": lebar,
                "Qty": qty,
                "Stok Length (mm)": 0.0,
                "Stok Width (mm)": 0.0,
                "Remarks": f"{r['PartMark']} | {remarks}".strip(" |"),
            })

    return pd.DataFrame(non_grating), pd.DataFrame(grating_vendor)


def baca_bom_subcon(file_upload):
    """Baca BOM Subcon: dukung format Tekla ('Part list') maupun tabel datar (seperti file DGP/CM10)."""
    file_upload.seek(0)
    xls = pd.ExcelFile(file_upload, engine="openpyxl")

    if "Part list" in xls.sheet_names:
        file_upload.seek(0)
        df_meta = pd.read_excel(file_upload, sheet_name="Part list", header=None, nrows=7)
        meta = {
            "project_code": str(df_meta.iloc[3, 2]).strip() if pd.notna(df_meta.iloc[3, 2]) else "PROJ",
            "bldg_code": str(df_meta.iloc[4, 2]).strip() if pd.notna(df_meta.iloc[4, 2]) else "BLDG",
            "bldg_name": str(df_meta.iloc[2, 2]).strip() if pd.notna(df_meta.iloc[2, 2]) else "Subcon Material",
            "rev": str(df_meta.iloc[6, 2]).strip() if pd.notna(df_meta.iloc[6, 2]) else "0",
        }

        file_upload.seek(0)
        df_part_raw = pd.read_excel(file_upload, sheet_name="Part list", skiprows=9)
        df_part = df_part_raw.dropna(subset=["PartMark", "Description"]).copy()
        df_part = df_part[pd.to_numeric(df_part["S/N"], errors="coerce").notna()].copy()

        df_assy = pd.DataFrame()
        if "Assembly list" in xls.sheet_names:
            file_upload.seek(0)
            df_assy_raw = pd.read_excel(xls, sheet_name="Assembly list", skiprows=9)
            df_assy = df_assy_raw.dropna(subset=["Assembly Mark"]).copy()
            df_assy = df_assy[pd.to_numeric(df_assy["S/N"], errors="coerce").notna()].copy()

        return meta, df_assy, df_part

    df_raw = None
    header_row = None
    chosen_sheet = None

    for sh in xls.sheet_names:
        temp = pd.read_excel(xls, sheet_name=sh, header=None)
        for idx in range(min(15, len(temp))):
            row_str = [str(v).strip().lower() for v in temp.iloc[idx].values if pd.notna(v)]
            if "description" in row_str and ("mark" in row_str or "partmark" in row_str):
                df_raw = temp
                header_row = idx
                chosen_sheet = sh
                break
        if df_raw is not None:
            break

    if df_raw is None or header_row is None:
        raise ValueError(
            f"Sheet 'Part list' tidak ditemukan dan tidak ada tabel dengan kolom Description/Mark. Sheet tersedia: {xls.sheet_names}"
        )

    headers = [str(v).strip() if pd.notna(v) else f"Col_{i}" for i, v in enumerate(df_raw.iloc[header_row].values)]
    df_part = df_raw.iloc[header_row + 1 :].copy()
    df_part.columns = headers

    desc_col = next((c for c in df_part.columns if c.lower() == "description"), None)
    if desc_col:
        df_part = df_part[df_part[desc_col].notna()].copy()
        df_part = df_part[~df_part[desc_col].astype(str).str.strip().str.startswith("=")].copy()

    rename_map = {}
    for c in df_part.columns:
        cl = c.lower()
        if cl == "mark" and "PartMark" not in df_part.columns:
            rename_map[c] = "PartMark"
        elif cl == "assemblymark":
            rename_map[c] = "AssemblyMark"
        elif cl == "s/area":
            rename_map[c] = "S/Area"
        elif cl == "t weight":
            rename_map[c] = "T Weight"
    df_part = df_part.rename(columns=rename_map)

    for col, default in [
        ("PartMark", ""), ("AssemblyMark", None), ("S/Area", 0.0),
        ("Weight", 0.0), ("T Weight", 0.0), ("Qty", 1), ("Grade", ""), ("Remarks", ""),
    ]:
        if col not in df_part.columns:
            df_part[col] = df_part["PartMark"] if col == "AssemblyMark" else default

    proj_val = str(df_part["Project"].dropna().iloc[0]).strip() if "Project" in df_part.columns and not df_part["Project"].dropna().empty else "PROJ"
    bldg_raw = str(df_part["Building"].dropna().iloc[0]).strip() if "Building" in df_part.columns and not df_part["Building"].dropna().empty else chosen_sheet

    rev_match = re.search(r"_R(\w+)$", bldg_raw, flags=re.IGNORECASE)
    rev_val = rev_match.group(1) if rev_match else "0"
    bldg_code = re.sub(r"_R\w+$", "", bldg_raw, flags=re.IGNORECASE).strip() or "BLDG"

    meta = {
        "project_code": proj_val,
        "bldg_code": bldg_code,
        "bldg_name": bldg_raw,
        "rev": rev_val,
    }
    return meta, pd.DataFrame(), df_part.reset_index(drop=True)


def filter_fastener_assy_part(df_assy, df_part, aktifkan_filter=True):
    """Pisahkan item baut/mur/ring/clip/abrasive dari Assembly list dan Part list."""
    if not aktifkan_filter:
        return df_assy.copy(), df_part.copy(), 0, 0

    skip_assy = 0
    if not df_assy.empty:
        mask_assy = df_assy.apply(
            lambda r: is_fastener_item(f"{r.get('Assembly Mark', '')} {r.get('Main Profile', '')} {r.get('Remarks', '')}"),
            axis=1,
        )
        skip_assy = int(mask_assy.sum())
        df_assy_clean = df_assy[~mask_assy].copy()
    else:
        df_assy_clean = df_assy.copy()

    skip_part = 0
    if not df_part.empty:
        mask_part = df_part.apply(
            lambda r: is_fastener_item(f"{r.get('PartMark', '')} {r.get('Description', '')} {r.get('AssemblyMark', '')} {r.get('Remarks', '')}"),
            axis=1,
        )
        skip_part = int(mask_part.sum())
        df_part_clean = df_part[~mask_part].copy()
    else:
        df_part_clean = df_part.copy()

    return df_assy_clean, df_part_clean, skip_assy, skip_part


def format_nama_item_exim(desc, mark, grade=""):
    """Ubah PL32x655 / PL5x32 / PL5x130 menjadi nama barang rapi seperti dokumen Exim."""
    d = str(desc).strip()
    m = str(mark).strip()
    g = str(grade).strip().lower()
    if "wb" in g or "grating" in d.lower():
        return f"GRATING {d.replace('PL', '').strip()}-{m}"
    if "5x32" in d.replace(" ", ""):
        return f"BANDING BAR {d.replace('PL', '').strip()}-{m}"
    if "5x130" in d.replace(" ", ""):
        return f"KICK PLATE {d.replace('PL', '').strip()}-{m}"
    return f"{d}-{m}"


def _tulis_sheet_exim(
    wb, sheet_name, data_rows, building_eq,
    is_partlist=False, use_div_formula=False, total_remark="",
):
    thin_side = Side(style="thin")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    font_arial = Font(name="Arial", size=10, bold=False)
    font_bold = Font(name="Arial", size=10, bold=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")

    ws = wb.create_sheet(title=sheet_name)

    start_row = 2 if is_partlist else 3
    data_start = 5
    ws.merge_cells("B1:N1")
    ws.cell(row=1, column=2, value=f"Building Equipment : {building_eq}").font = font_bold

    widths = {
        "A": 2.3 if is_partlist else 13.0,
        "B": 35.9 if is_partlist else 48.1,
        "C": 29.4 if is_partlist else 30.3,
        "D": 10.6 if is_partlist else 13.0,
        "E": 13.1 if is_partlist else 20.0,
        "F": 9.6 if is_partlist else 10.6,
        "G": 13.0 if is_partlist else 11.3,
        "H": 11.1 if is_partlist else 13.0,
        "I": 8.0 if is_partlist else 13.0,
        "J": 10.6 if is_partlist else 11.6,
        "K": 8.9 if is_partlist else 12.9,
        "L": 9.0 if is_partlist else 20.3,
        "M": 45.6 if is_partlist else 34.9,
    }
    for col_letter, w in widths.items():
        ws.column_dimensions[col_letter].width = w

    headers_1 = ["Item Code", "Item name", "Grade", "Mark", "Area", "Qty", "UNIT", "TONASE", None, "Harga", None, "Remark"]
    headers_2 = [None, None, None, None, None, None, None, "Unit (kg)", "Total (kg)", "Unit (Rp) ", "Total (Rp)", None]
    for c_idx, val in enumerate(headers_1, start=2):
        cell = ws.cell(row=start_row, column=c_idx, value=val)
        cell.font = font_arial
        cell.alignment = align_center
        cell.border = border_all
    for c_idx, val in enumerate(headers_2, start=2):
        cell = ws.cell(row=start_row + 1, column=c_idx, value=val)
        cell.font = font_arial
        cell.alignment = align_center
        cell.border = border_all

    for col_letter in ["B", "C", "D", "E", "F", "G", "H", "M"]:
        ws.merge_cells(f"{col_letter}{start_row}:{col_letter}{start_row + 1}")
    ws.merge_cells(f"I{start_row}:J{start_row}")
    ws.merge_cells(f"K{start_row}:L{start_row}")

    for i, row_vals in enumerate(data_rows):
        r_num = data_start + i
        for c_idx, val in enumerate(row_vals, start=2):
            if (is_partlist or use_div_formula) and c_idx == 9:
                val = f"=IF(G{r_num}>0,J{r_num}/G{r_num},0)"
            cell = ws.cell(row=r_num, column=c_idx, value=val)
            cell.font = font_arial
            cell.border = border_all
            if c_idx in (2, 3, 13):
                cell.alignment = align_left
            elif c_idx in (4, 5, 8):
                cell.alignment = align_center
            else:
                cell.alignment = align_right
            if c_idx in (6, 9, 10) and val is not None:
                cell.number_format = "#,##0.00"

    if data_rows:
        wb.calculation.fullCalcOnLoad = True
        tot_row = data_start + len(data_rows)
        last_data_row = tot_row - 1
        for c_idx in range(2, 14):
            c = ws.cell(row=tot_row, column=c_idx)
            c.font = font_bold
            c.border = border_all
        ws.cell(row=tot_row, column=2, value="Total").alignment = align_center
        ws.cell(row=tot_row, column=6, value=f"=SUM(F{data_start}:F{last_data_row})").number_format = "#,##0.00"
        ws.cell(row=tot_row, column=7, value=f"=SUM(G{data_start}:G{last_data_row})").number_format = "#,##0"
        ws.cell(row=tot_row, column=10, value=f"=SUM(J{data_start}:J{last_data_row})").number_format = "#,##0.00"
        ws.cell(row=tot_row, column=12, value=f"=SUM(L{data_start}:L{last_data_row})").number_format = "#,##0.00"
        if total_remark:
            ws.cell(row=tot_row, column=13, value=total_remark).alignment = align_left


def buat_excel_exim_subcon(
    meta, df_assy, df_part,
    building_eq, suffix_keluar, suffix_jadi,
    faktor_berat_keluar=0.92,
):
    proj = meta["project_code"]
    bldg = meta["bldg_code"]

    grade_map = {}
    if not df_part.empty and "AssemblyMark" in df_part.columns:
        for assy, grp in df_part.groupby("AssemblyMark"):
            wb_rows = grp[grp["Grade"].astype(str).str.lower().str.contains("wb", na=False)]
            grade_map[str(assy).strip()] = (
                str(wb_rows.iloc[0]["Grade"]).strip()
                if not wb_rows.empty
                else (str(grp.iloc[0]["Grade"]).strip() if pd.notna(grp.iloc[0]["Grade"]) else "")
            )

    rows_keluar, rows_jadi = [], []
    if not df_assy.empty:
        for _, r in df_assy.iterrows():
            mark = str(r["Assembly Mark"]).strip()
            prof = str(r["Main Profile"]).strip() if pd.notna(r["Main Profile"]) else ""
            qty = float(r["Qty"]) if pd.notna(r["Qty"]) else 1.0
            area = float(r["S/Area"]) if pd.notna(r["S/Area"]) else 0.0
            wt_unit = float(r["Weight"]) if pd.notna(r["Weight"]) else 0.0
            wt_tot = float(r["T Weight"]) if pd.notna(r["T Weight"]) else (wt_unit * qty)
            rem = str(r["Remarks"]).strip() if pd.notna(r["Remarks"]) else ""
            grade = grade_map.get(mark, "")
            item_name = format_nama_item_exim(prof, mark, grade)
            rows_keluar.append([f"{proj} {bldg}-{mark} {suffix_keluar}".strip(), item_name, grade, mark, round(area, 4), qty, "PCE", round(wt_unit * faktor_berat_keluar, 4), round(wt_tot * faktor_berat_keluar, 4), None, None, rem])
            rows_jadi.append([f"{proj} {bldg}-{mark} {suffix_jadi}".strip(), item_name, grade, mark, round(area, 4), qty, "PCE", round(wt_unit, 4), round(wt_tot, 4), None, None, rem])

    rows_part = []
    for _, r in df_part.iterrows():
        mark = str(r["AssemblyMark"]).strip() if pd.notna(r["AssemblyMark"]) else ""
        desc = str(r["Description"]).strip() if pd.notna(r["Description"]) else ""
        grade = str(r["Grade"]).strip() if pd.notna(r["Grade"]) else ""
        qty = float(r["Qty"]) if pd.notna(r["Qty"]) else 1.0
        area = float(r["S/Area"]) if pd.notna(r["S/Area"]) else 0.0
        wt_tot = float(r["T Weight"]) if pd.notna(r["T Weight"]) else 0.0
        rem = str(r["Remarks"]).strip() if pd.notna(r["Remarks"]) else ""
        item_name = format_nama_item_exim(desc, mark, grade)
        rows_part.append([f"{proj} {bldg}-{mark} {suffix_keluar}".strip(), item_name, grade, mark, round(area, 4), qty, "PCE", None, round(wt_tot * faktor_berat_keluar, 4), None, None, rem])

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        wb = writer.book
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])
        _tulis_sheet_exim(wb, "Barang keluar ke Vendor", rows_keluar, building_eq, is_partlist=False, total_remark="Exclude Zinc HDG ")
        _tulis_sheet_exim(wb, "Barang Jadi dari Vendor", rows_jadi, building_eq, is_partlist=False, total_remark="Include Zinc HDG ")
        _tulis_sheet_exim(wb, "Part List Barang Keluar", rows_part, building_eq, is_partlist=True, total_remark="Exclude Zinc HDG ")
    buf.seek(0)
    return buf, len(rows_keluar), len(rows_part)


def buat_excel_galv_2sheet(
    meta, df_items, building_eq,
    suffix_keluar, suffix_jadi, faktor_berat_keluar=0.92,
):
    default_proj = meta["project_code"]
    default_bldg = meta["bldg_code"]
    default_rev = meta.get("rev", "0")
    rows_keluar, rows_jadi = [], []

    for _, r in df_items.iterrows():
        proj = str(r["Project"]).strip() if "Project" in df_items.columns and pd.notna(r["Project"]) else default_proj
        bldg_raw = str(r["Building"]).strip() if "Building" in df_items.columns and pd.notna(r["Building"]) else default_bldg
        rev_match = re.search(r"_R(\w+)$", bldg_raw, flags=re.IGNORECASE)
        if rev_match:
            rev = rev_match.group(1)
            bldg = re.sub(r"_R\w+$", "", bldg_raw, flags=re.IGNORECASE).strip()
        else:
            rev = default_rev
            bldg = bldg_raw

        part_mark = str(r["PartMark"]).strip() if pd.notna(r["PartMark"]) else ""
        desc = str(r["Description"]).strip() if pd.notna(r["Description"]) else ""
        grade = str(r["Grade"]).strip() if pd.notna(r["Grade"]) else ""
        qty = float(r["Qty"]) if pd.notna(r["Qty"]) else 1.0
        area = float(r["S/Area"]) if pd.notna(r["S/Area"]) else 0.0
        wt_unit = float(r["Weight"]) if pd.notna(r["Weight"]) else 0.0
        wt_tot = float(r["T Weight"]) if pd.notna(r["T Weight"]) else (wt_unit * qty)
        rem = str(r["Remarks"]).strip() if pd.notna(r["Remarks"]) else ""
        item_name = f"{desc}-{part_mark}"

        rows_keluar.append([f"{proj} {bldg}_R{rev}-{part_mark}  {suffix_keluar}".strip(), item_name, grade, part_mark, round(area, 4), qty, "PCE", None, round(wt_tot * faktor_berat_keluar, 4), None, None, rem])
        rows_jadi.append([f"{proj} {bldg}_R{rev}-{part_mark}  {suffix_jadi}".strip(), item_name, grade, part_mark, round(area, 4), qty, "PCE", round(wt_unit, 4), round(wt_tot, 4), None, None, rem])

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        wb = writer.book
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])
        _tulis_sheet_exim(wb, "Barang keluar ke Vendor", rows_keluar, building_eq, is_partlist=False, use_div_formula=True, total_remark="Exclude Zinc HDG ")
        _tulis_sheet_exim(wb, "Barang Jadi dari Vendor", rows_jadi, building_eq, is_partlist=False, use_div_formula=False, total_remark="Include Zinc HDG ")
    buf.seek(0)
    return buf, len(rows_keluar)


def grup_label_galv(desc):
    d = str(desc).strip()
    spec_pl = parse_plate_spec(d)
    return f"Plate Packer {spec_pl[0]}mm" if spec_pl else d


def baca_mr_lama(file_upload):
    xls = pd.ExcelFile(file_upload, engine="openpyxl")
    for sheet in xls.sheet_names:
        df_raw = pd.read_excel(xls, sheet_name=sheet, header=None)
        header_idx = kol_code_idx = kol_qty_idx = None
        for i in range(min(40, len(df_raw))):
            row_vals = [re.sub(r"\s+", " ", str(v)).strip().lower() for v in df_raw.iloc[i].values]
            c_idx = next((idx for idx, v in enumerate(row_vals) if v in ("code", "item code", "kode", "kode barang")), None)
            q_idx = next((idx for idx, v in enumerate(row_vals) if v in ("qty.", "qty", "quantity") or v.startswith("qty")), None)
            if c_idx is not None and q_idx is not None:
                header_idx, kol_code_idx, kol_qty_idx = i, c_idx, q_idx
                break
        if header_idx is not None:
            df_lama = df_raw.iloc[header_idx + 1:].copy()
            cols = [re.sub(r"\s+", " ", str(v)).strip() for v in df_raw.iloc[header_idx].values]
            df_lama.columns = cols
            kol_code, kol_qty = cols[kol_code_idx], cols[kol_qty_idx]
            df_lama[kol_code] = df_lama[kol_code].astype(str).str.strip()
            df_lama[kol_qty] = pd.to_numeric(df_lama[kol_qty], errors="coerce")
            df_lama = df_lama[
                df_lama[kol_code].notna() & (df_lama[kol_code] != "") & (df_lama[kol_code].str.lower() != "nan")
                & df_lama[kol_qty].notna() & (df_lama[kol_qty] > 0)
            ].copy()
            if not df_lama.empty:
                return df_lama, kol_code, kol_qty
    st.info(f"Sheet yang ditemukan di file MR: {', '.join(xls.sheet_names)}")
    return None, None, None


def parse_rules_1d(teks_rules):
    rules = []
    for baris in teks_rules.splitlines():
        baris = baris.strip()
        if not baris or "=" not in baris:
            continue
        kiri, kanan = baris.split("=", 1)
        try:
            panjang = float(kanan.strip().replace(",", "."))
            if kiri.strip() and panjang > 0:
                rules.append((kiri.strip().upper(), panjang))
        except ValueError:
            continue
    return rules


def tentukan_stok_1d(kode_atau_desc, rules_1d, stok_default, stok_manual=0.0):
    if stok_manual and stok_manual > 0:
        return float(stok_manual)
    teks = str(kode_atau_desc).upper()
    for kw, panjang in rules_1d:
        if kw in teks:
            return float(panjang)
    return float(stok_default)


def nesting_1d(stok_p, kerf, potongan):
    batang = []
    for p in sorted(potongan, reverse=True):
        for b in batang:
            terpakai = sum(b) + kerf * max(0, len(b) - 1)
            if terpakai + kerf + p <= stok_p:
                b.append(p)
                break
        else:
            batang.append([p])
    return batang


def nesting_2d(stok_p, stok_l, kerf, potongan):
    potongan_urut = sorted(potongan, key=lambda x: (max(x), x[0] * x[1]), reverse=True)
    sheets = []
    for p, l in potongan_urut:
        ditempatkan = False
        orientasi = [(p, l, False)] + ([(l, p, True)] if p != l else [])
        for sheet in sheets:
            for sh in sheet["shelves"]:
                for wp, wl, rot in orientasi:
                    tambah_x = wp if sh["x_used"] == 0 else sh["x_used"] + kerf + wp
                    if tambah_x <= stok_p and wl <= sh["h"]:
                        x_pos = 0 if sh["x_used"] == 0 else sh["x_used"] + kerf
                        sheet["items"].append({"p": wp, "l": wl, "x": x_pos, "y": sh["y"], "rotated": rot})
                        sh["x_used"] = tambah_x
                        ditempatkan = True
                        break
                if ditempatkan:
                    break
            if ditempatkan:
                break
            y_baru = sheet["shelves"][-1]["y"] + sheet["shelves"][-1]["h"] + kerf if sheet["shelves"] else 0
            for wp, wl, rot in sorted(orientasi, key=lambda o: o[1]):
                if wp <= stok_p and y_baru + wl <= stok_l:
                    sheet["shelves"].append({"y": y_baru, "h": wl, "x_used": wp})
                    sheet["items"].append({"p": wp, "l": wl, "x": 0, "y": y_baru, "rotated": rot})
                    ditempatkan = True
                    break
            if ditempatkan:
                break
        if not ditempatkan:
            wp, wl, rot = sorted(orientasi, key=lambda o: o[1])[0]
            sheets.append({
                "shelves": [{"y": 0, "h": wl, "x_used": wp}],
                "items": [{"p": wp, "l": wl, "x": 0, "y": 0, "rotated": rot}],
            })
    return sheets


def proses_mto_ke_mr(df_mto, db, rules_1d, stok_1d_default, stok_2d_p, stok_2d_l, kerf):
    grup = {}
    for _, r in df_mto.iterrows():
        kw = str(r["Code / Keyword"]).strip()
        grade_mto = str(r.get("Grade", "")).strip() if pd.notna(r.get("Grade", "")) else ""
        mode = str(r.get("Mode", "1D")).strip().upper()
        p_len = float(r["Length (mm)"])
        p_wid = float(r["Width (mm)"]) if pd.notna(r.get("Width (mm)")) else 0.0
        qty = int(float(r["Qty"]))
        stok_len_manual = float(r["Stok Length (mm)"]) if pd.notna(r.get("Stok Length (mm)")) else 0.0
        stok_wid_manual = float(r["Stok Width (mm)"]) if pd.notna(r.get("Stok Width (mm)")) else 0.0

        spec_pl = parse_plate_spec(kw)
        if spec_pl:
            kw = f"PL{spec_pl[0]}"
            if p_wid <= 0:
                p_wid = spec_pl[1]
            mode = "2D"
        elif p_wid > 0:
            mode = "2D"
        elif is_fastener_item(kw.upper()):
            mode = "PCS"

        unit_default = "Lembar" if mode == "2D" else ("Pcs" if mode == "PCS" else "Batang")
        code, desc, grade, unit, berat = kw, kw, grade_mto, unit_default, 0.0
        status_match = "⚠️ CEK MANUAL"

        if not db.empty:
            mask = (db["Code"] + " " + db["Material Description"] + " " + db["Grade"]).str.lower()
            cari_kata = f"{kw} {grade_mto}".lower().split()
            cocok = db[mask.apply(lambda t: all(k in t for k in cari_kata))]
            if cocok.empty:
                cocok = db[mask.apply(lambda t: all(k in t for k in kw.lower().split()))]
            if not cocok.empty:
                m = cocok.iloc[0]
                code, desc, grade, unit, berat = m["Code"], m["Material Description"], m["Grade"], m["Unit"], m["Berat"]
                status_match = "✅ OK"

        if mode == "1D":
            stok_p_item = tentukan_stok_1d(f"{code} {desc} {kw}", rules_1d, stok_1d_default, stok_len_manual)
            stok_l_item = 0.0
        elif mode == "2D":
            stok_p_item = stok_wid_manual if stok_wid_manual > 0 else float(stok_2d_p)
            stok_l_item = stok_len_manual if stok_len_manual > 0 else float(stok_2d_l)
        else:
            stok_p_item = stok_l_item = 0.0

        key = (mode, code, desc, grade, unit, berat, status_match, stok_p_item, stok_l_item)
        grup.setdefault(key, [])
        if mode == "PCS":
            grup[key].append(qty)
        else:
            for _ in range(qty):
                grup[key].append((p_len, p_wid) if mode == "2D" else p_len)

    mr_rows, cut_rows = [], []
    for (mode, code, desc, grade, unit, berat, status_match, stok_p_item, stok_l_item), items in grup.items():
        if mode == "1D":
            batang = nesting_1d(stok_p_item, kerf, items)
            qty_beli = len(batang)
            len_out, wid_out = f"{stok_p_item:g}", ""
            tot_wt = (qty_beli * stok_p_item / 1000.0) * berat
            for i, b in enumerate(batang, 1):
                sisa = stok_p_item - (sum(b) + kerf * max(0, len(b) - 1))
                cut_rows.append({"Code": code, "Mode": "1D", "Stok (mm)": len_out, "Batang/Plat Ke": f"Batang {i}", "Potongan (mm)": ", ".join(f"{x:g}" for x in b), "Sisa (mm)": str(round(sisa, 1))})
        elif mode == "2D":
            sheets = nesting_2d(stok_p_item, stok_l_item, kerf, items)
            qty_beli = len(sheets)
            len_out, wid_out = f"{stok_l_item:g}", f"{stok_p_item:g}"
            size_txt = f"{stok_p_item:g} x {stok_l_item:g}"
            tot_wt = (qty_beli * (stok_p_item * stok_l_item) / 1_000_000.0) * berat
            for i, sh in enumerate(sheets, 1):
                isi = ", ".join(f"{it['p']:g}x{it['l']:g}{'(R)' if it['rotated'] else ''}" for it in sh["items"])
                cut_rows.append({"Code": code, "Mode": "2D", "Stok (mm)": size_txt, "Batang/Plat Ke": f"Plat {i}", "Potongan (mm)": isi, "Sisa (mm)": "-"})
        else:
            qty_beli = int(sum(items))
            len_out = wid_out = ""
            tot_wt = qty_beli * berat

        mr_rows.append({
            "Status Match": status_match, "Item Code": code, "Length (mm)": len_out, "Width (mm)": wid_out,
            "Qty.": qty_beli, "Unit": unit, "Grade": grade, "Material Description": desc,
            "Total Weight (kg)": round(tot_wt, 2),
        })
    return pd.DataFrame(mr_rows), pd.DataFrame(cut_rows)


def buat_excel_rekap(df_mr, df_cut):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_mr.to_excel(writer, sheet_name="Rekap MR (Siap Copy)", index=False)
        df_cut.to_excel(writer, sheet_name="Cutting List", index=False)
    buf.seek(0)
    return buf


def buat_excel_grating(df_grating):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_grating.to_excel(writer, sheet_name="Detail Grating Vendor", index=False)
        rekap = df_grating.groupby(["Description", "Grade"], as_index=False).agg(
            Total_Qty=("Qty", "sum"), Total_Area_m2=("S/Area (m2)", "sum"), Total_Weight_kg=("T Weight (kg)", "sum"),
        )
        rekap.to_excel(writer, sheet_name="Summary Grating", index=False)
    buf.seek(0)
    return buf


# =========================================================
# BAGIAN 2: NAVBAR, BERANDA HEXAGON & PENGATURAN
# =========================================================

st.markdown("""
<div class="top-nav">
    <div class="brand-logo">[MTO]</div>
    <div style="font-size:0.8rem; letter-spacing:1.5px; color:#c8dfe9;">
        MATERIAL CONTROL &nbsp;|&nbsp; NESTING &nbsp;|&nbsp; SUBCON EXIM
    </div>
    <div class="brand-badge">CREATED BY MUHAMMAD TASLIM</div>
</div>
""", unsafe_allow_html=True)

DEFAULT_RULES_1D_TEXT = """WF = 12000
H-BEAM = 12000
UNP = 12000
UB = 12000
UC = 12000
RB = 12000
CNP = 6000
UA = 6000
PIPE = 6000
CHS = 6000
SHS = 6000"""

with st.expander("⚙️ Pengaturan: Database Material & Ukuran Standart (Klik untuk buka / tutup)", expanded=False):
    col_db, col_std = st.columns([1.2, 1.8], gap="large")
    with col_db:
        st.markdown("#### 1. Database Material")
        db_file = st.file_uploader("Upload Database Excel (.xlsx)", type=["xlsx", "xlsm"], key="db_uploader")
        if db_file is not None:
            st.session_state["db"] = baca_database(db_file)
            st.success(f"✅ {len(st.session_state['db'])} material berhasil dimuat.")
        elif "db" in st.session_state:
            st.success(f"✅ Database aktif: {len(st.session_state['db'])} material.")
        else:
            st.info("Upload database material agar Item Code, Grade, dan Berat otomatis tertarik.")

    with col_std:
        st.markdown("#### 2. Ukuran Standart & Kerf")
        c_s1, c_s2, c_s3 = st.columns(3)
        with c_s1:
            default_stok_1d = st.number_input("Default 1D (mm)", value=6000.0, step=1000.0)
        with c_s2:
            opsi_plate = st.selectbox("Plate Default (2D)", ["1800 x 6000", "1829 x 6029", "1800 x 12000", "Custom"], index=0)
        with c_s3:
            default_kerf = st.number_input("Kerf / Sayatan (mm)", value=3.0, step=0.5)

        if opsi_plate == "1800 x 6000":
            default_stok_2d_p, default_stok_2d_l = 1800.0, 6000.0
        elif opsi_plate == "1829 x 6029":
            default_stok_2d_p, default_stok_2d_l = 1829.0, 6029.0
        elif opsi_plate == "1800 x 12000":
            default_stok_2d_p, default_stok_2d_l = 1800.0, 12000.0
        else:
            c_p1, c_p2 = st.columns(2)
            with c_p1:
                default_stok_2d_p = st.number_input("Plate Width (mm)", value=1800.0, step=100.0)
            with c_p2:
                default_stok_2d_l = st.number_input("Plate Length (mm)", value=6000.0, step=100.0)

        with st.popover("📋 Atur List Custom 1D (WF, H-BEAM, UNP, RB, dll.)"):
            st.caption("Format: `PROFIL = PANJANG` (satu per baris).")
            rules_1d_text = st.text_area("Daftar Ukuran Standart 1D", value=DEFAULT_RULES_1D_TEXT, height=200, key="rules_1d_text", label_visibility="collapsed")
        rules_1d_list = parse_rules_1d(rules_1d_text)

active = st.session_state["active_page"]
if active != "home":
    if st.button("← KEMBALI KE MENU UTAMA"):
        st.session_state["active_page"] = "home"
        st.rerun()


# =========================================================
# BAGIAN 3: HALAMAN BERANDA & 5 MODUL
# =========================================================

if active == "home":
    st.markdown("""
    <div class="hero-box">
        <div class="hero-sub">WHEN ACCURACY &amp; SPEED IN FABRICATION MATTER</div>
        <h1 class="hero-title">MATERIAL <b>BACKBONE</b></h1>
        <div class="hero-tag">MTO &bull; NESTING &bull; REKONSILIASI &bull; EXIM</div>
    </div>
    """, unsafe_allow_html=True)

    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown('<div class="hex-wrap"><div class="hex-card"><div class="hex-title">1. Input MTO</div><div class="hex-desc">Input data material, copy-paste Excel &amp; bulk replace</div></div></div>', unsafe_allow_html=True)
        _, mid, _ = st.columns([1, 2, 1])
        with mid:
            if st.button("BUKA MTO", key="go_mto", use_container_width=True):
                st.session_state["active_page"] = "mto"
                st.rerun()
    with c2:
        st.markdown('<div class="hex-wrap"><div class="hex-card"><div class="hex-title">2. Nesting &amp; MR</div><div class="hex-desc">Optimasi 1D/2D cutting list &amp; rekap siap copy MR</div></div></div>', unsafe_allow_html=True)
        _, mid, _ = st.columns([1, 2, 1])
        with mid:
            if st.button("BUKA NESTING", key="go_nesting", use_container_width=True):
                st.session_state["active_page"] = "nesting"
                st.rerun()
    with c3:
        st.markdown('<div class="hex-wrap"><div class="hex-card"><div class="hex-title">3. Sync BOM</div><div class="hex-desc">Pisahkan Grating vs Non-Grating &amp; rekonsiliasi MR</div></div></div>', unsafe_allow_html=True)
        _, mid, _ = st.columns([1, 2, 1])
        with mid:
            if st.button("BUKA BOM", key="go_bom", use_container_width=True):
                st.session_state["active_page"] = "bom"
                st.rerun()

    st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)

    _, d1, d2, _ = st.columns([0.5, 1, 1, 0.5])
    with d1:
        st.markdown('<div class="hex-wrap"><div class="hex-card"><div class="hex-title">4. Subcon Exim</div><div class="hex-desc">Dokumen pendukung 2/3 sheet Kawasan Berikat</div></div></div>', unsafe_allow_html=True)
        _, mid, _ = st.columns([1, 2, 1])
        with mid:
            if st.button("BUKA EXIM", key="go_subcon", use_container_width=True):
                st.session_state["active_page"] = "subcon"
                st.rerun()
    with d2:
        st.markdown('<div class="hex-wrap"><div class="hex-card"><div class="hex-title">5. AI Reader</div><div class="hex-desc">Ekstrak MTO otomatis dari PDF, IFC, &amp; gambar</div></div></div>', unsafe_allow_html=True)
        _, mid, _ = st.columns([1, 2, 1])
        with mid:
            if st.button("BUKA AI READER", key="go_ai", use_container_width=True):
                st.session_state["active_page"] = "ai"
                st.rerun()

    st.markdown("""
    <div class="footer-box">
        Material Control &amp; Nesting Tool &bull; Otomasi MTO, Cutting List, Rekonsiliasi BOM, &amp; Dokumen Subcon Exim
    </div>
    """, unsafe_allow_html=True)

elif active == "mto":
    render_module_header(
        "MODUL 01", "1. Input MTO",
        "Copy-paste langsung dari Excel, atau tarik otomatis dari Modul 3 (Sync BOM) / Modul 5 (AI Reader)."
    )
    st.caption("Biarkan **Stok Length (mm)** & **Stok Width (mm)** bernilai `0` agar otomatis mengikuti aturan pengaturan. Isi angka jika ada ukuran khusus di luar daftar.")
    if "mto_df" not in st.session_state:
        st.session_state["mto_df"] = pd.DataFrame([
            {"Reff Dwg": "DWG-01", "Code / Keyword": "PL10", "Grade": "SS400", "Mode": "2D", "Length (mm)": 2000.0, "Width (mm)": 500.0, "Qty": 2, "Stok Length (mm)": 0.0, "Stok Width (mm)": 0.0, "Remarks": ""},
            {"Reff Dwg": "DWG-02", "Code / Keyword": "UNP 100", "Grade": "SS400", "Mode": "1D", "Length (mm)": 3500.0, "Width (mm)": 0.0, "Qty": 4, "Stok Length (mm)": 0.0, "Stok Width (mm)": 0.0, "Remarks": ""},
            {"Reff Dwg": "DWG-03", "Code / Keyword": "UA 50x50x5", "Grade": "SS400", "Mode": "1D", "Length (mm)": 2500.0, "Width (mm)": 0.0, "Qty": 4, "Stok Length (mm)": 0.0, "Stok Width (mm)": 0.0, "Remarks": ""},
        ])

    with st.expander("⚡ Ganti Massal (Bulk Replace) untuk Hasil IFC / BOM Besar", expanded=True):
        b1, b2, b3, b4 = st.columns(4)
        cari_kw = b1.text_input("Cari Keyword", value="ROUND_BAR_Ø10", key="bulk_cari_kw")
        ganti_kw = b2.text_input("Ganti Code / Keyword", value="RB10", key="bulk_ganti_kw")
        ganti_grd = b3.text_input("Override Grade (opsional)", value="", key="bulk_ganti_grd")
        set_stok_1d_bulk = b4.number_input("Set Stok Length (mm)", value=12000.0, min_value=0.0, step=1000.0, key="bulk_stok_1d")

        c_m1, c_m2, c_m3 = st.columns([1.2, 1.2, 1.6])
        auto_alias = c_m1.checkbox("Auto-normalisasi ROUND_BAR_Ø* → RB*", value=False, key="bulk_auto_alias")
        merge_rows = c_m2.checkbox("Gabungkan baris identik (Qty)", value=True, key="bulk_merge_rows")
        if c_m3.button("⚡ Terapkan ke Tabel MTO", type="primary", key="btn_bulk_apply"):
            df_work = st.session_state["mto_df"].copy()
            if auto_alias:
                df_work["Code / Keyword"] = df_work["Code / Keyword"].apply(normalisasi_keyword_mto)
            st.session_state["mto_df"] = bulk_replace_mto(
                df_work, cari=cari_kw, ganti_code=ganti_kw, ganti_grade=ganti_grd,
                set_stok_len=set_stok_1d_bulk if set_stok_1d_bulk > 0 else None, merge_same=merge_rows,
            )
            st.rerun()

    tampilkan_grid_mto = st.checkbox(
        "Tampilkan Preview Tabel Bergaris Penuh (Read-Only)",
        value=True,
        key="chk_preview_grid_mto",
    )
    if tampilkan_grid_mto:
        render_tabel_bergaris_html(st.session_state["mto_df"])

    with st.form("form_input_mto"):
        edited_mto = st.data_editor(
            st.session_state["mto_df"], num_rows="dynamic", use_container_width=True, hide_index=True, key="editor_mto",
        )
        simpan_mto = st.form_submit_button("💾 Simpan Perubahan Tabel MTO", type="primary")
        if simpan_mto:
            st.session_state["mto_df"] = edited_mto
            st.success("Perubahan tabel MTO berhasil disimpan! Silakan kembali ke menu utama dan buka Modul 2 (Nesting & MR).")

elif active == "nesting":
    render_module_header("MODUL 02", "2. Hasil Nesting & Rekap MR", "Hitung kebutuhan pembelian 1D/2D, status database, dan cutting list.")
    if st.button("🚀 Proses Nesting & Hitung Kebutuhan", type="primary"):
        df_mto = st.session_state.get("mto_df", pd.DataFrame()).dropna(subset=["Code / Keyword", "Length (mm)", "Qty"]).copy()
        if df_mto.empty:
            st.warning("Tabel MTO masih kosong. Silakan isi di Modul 1 terlebih dahulu.")
        else:
            db = st.session_state.get("db", pd.DataFrame())
            df_mr, df_cut = proses_mto_ke_mr(df_mto, db, rules_1d_list, default_stok_1d, default_stok_2d_p, default_stok_2d_l, default_kerf)
            st.session_state["df_mr"], st.session_state["df_cut"] = df_mr, df_cut
            jml_cek = int((df_mr["Status Match"] == "⚠️ CEK MANUAL").sum())
            if jml_cek > 0:
                st.warning(f"Selesai! Dihasilkan {len(df_mr)} item. Ada **{jml_cek} item** bertanda **⚠️ CEK MANUAL** (belum cocok persis di database).")
            else:
                st.success(f"Selesai! Semua {len(df_mr)} item cocok dengan database (✅ OK).")

    if "df_mr" in st.session_state:
        st.markdown("### Rekap Siap Copy ke Template MR Kantor")
        st.dataframe(st.session_state["df_mr"], use_container_width=True, hide_index=True)
        excel_bytes = buat_excel_rekap(st.session_state["df_mr"], st.session_state["df_cut"])
        st.download_button(
            label="📥 Download Rekap & Cutting List (.xlsx)", data=excel_bytes,
            file_name="Rekap_Nesting_MR.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        with st.expander("Lihat Detail Cutting List"):
            st.dataframe(st.session_state["df_cut"], use_container_width=True, hide_index=True)

elif active == "bom":
    render_module_header("MODUL 03", "3. Sinkronisasi BOM & Rekonsiliasi", "Pisahkan Non-Grating vs Grating Vendor dan bandingkan BOM baru vs MR lama.")
    st.markdown("#### 1. Upload & Pisahkan BOM Otomatis (Non-Grating vs Grating Vendor)")
    bom_file = st.file_uploader("Upload file BOM Excel (.xls / .xlsx)", type=["xls", "xlsx", "xlsm"], key="bom_uploader")
    if bom_file is not None:
        try:
            df_bom_mto, df_grating = baca_bom_partlist(bom_file)
            st.success(f"BOM terbaca: **{len(df_bom_mto)} baris Non-Grating (Workshop)** & **{len(df_grating)} baris Grating (Vendor)**.")
            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown("### A. Material Fabrikasi (Non-Grating)")
                st.dataframe(df_bom_mto, use_container_width=True, hide_index=True)
                if st.button("➡️ Kirim Non-Grating ke Modul 1 (MTO)", type="primary"):
                    st.session_state["mto_df"] = df_bom_mto
                    st.success("Berhasil dikirim! Buka Modul 1 (Input MTO) untuk cek atau langsung Modul 2 (Nesting & MR).")
            with col_b:
                st.markdown("### B. Grating (Khusus Vendor)")
                if not df_grating.empty:
                    st.info(f"Total Panel: **{int(df_grating['Qty'].sum())} pcs** | Total Luas: **{df_grating['S/Area (m2)'].sum():.2f} m²** | Total Berat: **{df_grating['T Weight (kg)'].sum():.2f} kg**")
                    st.dataframe(df_grating, use_container_width=True, hide_index=True)
                    st.download_button(
                        label="📥 Download Excel Khusus Vendor Grating", data=buat_excel_grating(df_grating),
                        file_name="Rekap_Grating_Vendor.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    st.write("Tidak ada item grating yang terdeteksi di BOM ini.")

            st.divider()
            st.markdown("#### 2. Rekonsiliasi: BOM Baru vs MR Lama")
            st.caption("Bisa langsung upload file MR kantor EMI (`FM-PRJ-01`) atau file rekap hasil download Modul 2.")
            mr_lama_file = st.file_uploader("Upload Rekap MR Lama (.xlsx)", type=["xlsx", "xlsm"], key="mr_lama_uploader")
            if mr_lama_file is not None and not df_bom_mto.empty:
                db = st.session_state.get("db", pd.DataFrame())
                df_bom_mr, _ = proses_mto_ke_mr(df_bom_mto, db, rules_1d_list, default_stok_1d, default_stok_2d_p, default_stok_2d_l, default_kerf)
                df_lama, kol_code, kol_qty = baca_mr_lama(mr_lama_file)
                if kol_code and kol_qty and df_lama is not None:
                    lama_grp = df_lama.groupby(kol_code, as_index=False)[kol_qty].sum().rename(columns={kol_code: "Item Code", kol_qty: "Qty MR Lama"})
                    bom_grp = df_bom_mr.groupby(["Item Code", "Grade", "Unit"], as_index=False)["Qty."].sum().rename(columns={"Qty.": "Qty Kebutuhan BOM"})
                    banding = pd.merge(bom_grp, lama_grp, on="Item Code", how="outer")
                    banding["Qty Kebutuhan BOM"] = banding["Qty Kebutuhan BOM"].fillna(0).astype(int)
                    banding["Qty MR Lama"] = banding["Qty MR Lama"].fillna(0).astype(int)
                    banding["Selisih (BOM - MR)"] = banding["Qty Kebutuhan BOM"] - banding["Qty MR Lama"]
                    banding["Status"] = banding["Selisih (BOM - MR)"].apply(
                        lambda s: "⚠️ KURANG (Buat MR Tambahan)" if s > 0 else ("ℹ️ LEBIH (Stok / Evaluasi)" if s < 0 else "✅ OK")
                    )
                    st.dataframe(banding, use_container_width=True, hide_index=True)
                    buf_rek = io.BytesIO()
                    banding.to_excel(buf_rek, index=False, engine="openpyxl")
                    buf_rek.seek(0)
                    st.download_button(
                        label="📥 Download Hasil Rekonsiliasi (.xlsx)", data=buf_rek,
                        file_name="Rekonsiliasi_BOM_vs_MR.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    st.error("File MR Lama harus memiliki kolom 'Item Code' (atau 'Code') dan 'Qty.' (atau 'Qty').")
        except Exception as e:
            st.error(f"Gagal membaca BOM: {e}\nPastikan sheet bernama 'Part list' dan library xlrd sudah terpasang.")

elif active == "subcon":
    render_module_header("MODUL 04", "4. Generator Dokumen Pendukung Subcon", "Mode Assembly / Grating (3 Sheet) dan Plate Packer / Profil Galvanis (2 Sheet per Item).")
    mode_subcon = st.radio("Pilih Mode Dokumen Subcon", ["Assembly / Grating (3 Sheet)", "Plate Packer / Profil Galvanis (2 Sheet per Item)"], horizontal=True)
    col1, col2 = st.columns(2)
    with col1:
        suffix_keluar = st.text_input("Suffix Kode Barang Keluar", value="FINAL CHECK", key="subcon_suffix_keluar")
        suffix_jadi = st.text_input("Suffix Kode Barang Jadi", value="PAINTING", key="subcon_suffix_jadi")
        tahap_galv = st.text_input("Tahap (khusus mode Galvanis)", value="Tahap 2", key="subcon_tahap_galv")
    with col2:
        col_z1, col_z2 = st.columns(2)
        with col_z1:
            t_weight_fg = st.number_input("T.weight FG dari PDF (kg)", value=17497.48, min_value=0.01, step=10.0, format="%.2f", key="subcon_tweight_fg")
        with col_z2:
            komposisi_zinc = st.number_input("Komposisi Zinc dari PDF (kg)", value=1400.00, min_value=0.0, step=10.0, format="%.2f", key="subcon_komposisi_zinc")
        faktor_berat = max(0.0, 1.0 - (komposisi_zinc / t_weight_fg))
        st.caption(f"Rasio Zinc: **{(komposisi_zinc / t_weight_fg) * 100:.2f}%** → Faktor Berat Keluar: **{faktor_berat:.4f}**")

    aktifkan_filter_baut = st.checkbox("Filter otomatis: keluarkan baut, mur, ring, clip, & abrasive (BM/NM/WM/M-Clip/ABRASIVE)", value=True, key="subcon_filter_baut")
    bom_subcon_file = st.file_uploader("Upload BOM Acuan Subcon (.xls / .xlsx)", type=["xls", "xlsx", "xlsm"], key="bom_subcon_uploader")

    if bom_subcon_file is not None:
        try:
            meta, df_assy_raw, df_part_raw = baca_bom_subcon(bom_subcon_file)
            df_assy, df_part, skip_assy, skip_part = filter_fastener_assy_part(df_assy_raw, df_part_raw, aktifkan_filter=aktifkan_filter_baut)
            info_skip = f" | Di-filter: **{skip_assy} Assy & {skip_part} Part**" if aktifkan_filter_baut and (skip_assy + skip_part > 0) else ""
            st.success(f"BOM Subcon siap: **{len(df_assy)} Assembly** & **{len(df_part)} Part**{info_skip}.")

            if mode_subcon == "Assembly / Grating (3 Sheet)":
                tot_bom_fg = float(pd.to_numeric(df_assy["T Weight"], errors="coerce").fillna(0).sum()) if not df_assy.empty else 0.0
                selisih_berat = tot_bom_fg - t_weight_fg
                c_v1, c_v2, c_v3 = st.columns(3)
                c_v1.metric("Total FG di BOM (kg)", f"{tot_bom_fg:,.2f}")
                c_v2.metric("Input FG dari PDF (kg)", f"{t_weight_fg:,.2f}")
                c_v3.metric("Selisih BOM vs PDF (kg)", f"{selisih_berat:+,.2f}")
                if abs(selisih_berat) > 0.5:
                    st.warning(f"⚠️ Ada selisih **{selisih_berat:+,.2f} kg** antara Total BOM dan input PDF vendor.")
                if not df_assy.empty and not df_assy[pd.to_numeric(df_assy["T Weight"], errors="coerce").fillna(0) <= 0].empty:
                    st.warning("⚠️ Ditemukan item Assembly dengan berat **0.00 kg**.")
                building_eq = st.text_input("Building Equipment", value=f"{meta['project_code']} {meta['bldg_code']} - {meta['bldg_name']}", key="subcon_building_eq")
                excel_exim, jml_assy, jml_part = buat_excel_exim_subcon(meta, df_assy, df_part, building_eq, suffix_keluar, suffix_jadi, faktor_berat_keluar=faktor_berat)
                st.download_button(
                    label=f"📥 Download Excel Exim 3 Sheet ({jml_assy} Assy, {jml_part} Part)", data=excel_exim,
                    file_name=f"{meta['project_code']} - dok Pendukung Subcon - {meta['bldg_code']}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary",
                )
            else:
                df_part_galv = df_part.copy()
                df_part_galv["Grup_Galv"] = df_part_galv["Description"].apply(grup_label_galv)
                daftar_grup = sorted(df_part_galv["Grup_Galv"].unique().tolist())
                pilih_grup = st.selectbox("Pilih Plate Packer / Profil untuk di-download", ["📦 Download Semua (ZIP)"] + daftar_grup, key="subcon_pilih_grup")
                if pilih_grup == "📦 Download Semua (ZIP)":
                    zip_buf = io.BytesIO()
                    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                        for g in daftar_grup:
                            sub_df = df_part_galv[df_part_galv["Grup_Galv"] == g]
                            ex_buf, _ = buat_excel_galv_2sheet(meta, sub_df, f"{meta['project_code']} {g}", suffix_keluar, suffix_jadi, faktor_berat_keluar=faktor_berat)
                            safe_g = g.replace("/", "_").replace("\\", "_")
                            zf.writestr(f"{meta['project_code']} - dok Pendukung PO Galv {tahap_galv}- {safe_g}.xlsx", ex_buf.getvalue())
                    zip_buf.seek(0)
                    st.download_button(
                        label=f"📥 Download Semua Dokumen Galvanis (.zip - {len(daftar_grup)} File Excel)", data=zip_buf,
                        file_name=f"{meta['project_code']} - dok Pendukung PO Galv {tahap_galv}.zip", mime="application/zip", type="primary",
                    )
                else:
                    sub_df = df_part_galv[df_part_galv["Grup_Galv"] == pilih_grup]
                    ex_buf, jml_item = buat_excel_galv_2sheet(meta, sub_df, f"{meta['project_code']} {pilih_grup}", suffix_keluar, suffix_jadi, faktor_berat_keluar=faktor_berat)
                    safe_g = pilih_grup.replace("/", "_").replace("\\", "_")
                    st.download_button(
                        label=f"📥 Download Excel 2 Sheet: {pilih_grup} ({jml_item} Item)", data=ex_buf,
                        file_name=f"{meta['project_code']} - dok Pendukung PO Galv {tahap_galv}- {safe_g}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary",
                    )
                    with st.expander(f"Preview Item: {pilih_grup}"):
                        st.dataframe(sub_df[["PartMark", "Description", "Grade", "Qty", "S/Area", "Weight", "T Weight", "Remarks"]], use_container_width=True, hide_index=True)
        except Exception as e:
            st.error(f"Gagal membaca BOM Subcon: {e}\nPastikan file memiliki sheet 'Part list' atau tabel datar dengan kolom Description & Mark.")

elif active == "ai":
    render_module_header("MODUL 05", "5. AI Reader: Ekstrak MTO", "Mendukung PDF, PNG, JPG (Gemini), IFC (Trimble Connect), serta CSV/Excel.")
    api_key = st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else ""
    if not api_key:
        api_key = st.text_input("Gemini API Key (kosongkan jika sudah disimpan di Streamlit Secrets)", type="password", key="ai_manual_key")

    uploaded_ai = st.file_uploader("Upload File Gambar Kerja / Model / Export", type=["pdf", "png", "jpg", "jpeg", "ifc", "csv", "xlsx", "xls"], key="ai_multi_uploader")
    if uploaded_ai is not None:
        ext = uploaded_ai.name.split(".")[-1].lower()
        if ext in ["pdf", "png", "jpg", "jpeg"]:
            if not api_key:
                st.warning("Masukkan `GEMINI_API_KEY` terlebih dahulu di Secrets atau kolom di atas untuk membaca PDF/gambar.")
            elif st.button("🤖 Analisa Gambar dengan AI & Buat Tabel MTO", type="primary"):
                with st.spinner("AI sedang membaca gambar kerja dan menyusun tabel MTO..."):
                    try:
                        from google import genai
                        from google.genai import types
                        client = genai.Client(api_key=api_key)
                        mime_map = {"pdf": "application/pdf", "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}
                        prompt = """Baca gambar kerja teknik sipil / struktur baja ini.
Ekstrak semua material yang bisa dijadikan MTO ke dalam format JSON array murni (tanpa teks lain, tanpa markdown).
Setiap objek wajib punya key:
- "Reff Dwg" (string)
- "Code / Keyword" (string)
- "Grade" (string)
- "Mode" (string, "1D", "2D", atau "PCS")
- "Length (mm)" (number)
- "Width (mm)" (number)
- "Qty" (integer)
- "Remarks" (string)"""
                        resp = None
                        last_err = None
                        for m_name in ["gemini-3.5-flash-lite", "gemini-2.5-flash-lite", "gemini-2.0-flash"]:
                            try:
                                resp = client.models.generate_content(model=m_name, contents=[types.Part.from_bytes(data=uploaded_ai.read(), mime_type=mime_map[ext]), prompt])
                                break
                            except Exception as err:
                                last_err = err
                                if "404" not in str(err) and "NOT_FOUND" not in str(err):
                                    raise
                        if resp is None:
                            raise last_err
                        raw_txt = resp.text.strip().removeprefix("```json").removeprefix("```").removesuffix("```").strip()
                        df_ai = pd.DataFrame(json.loads(raw_txt))
                        df_ai["Stok Length (mm)"] = 0.0
                        df_ai["Stok Width (mm)"] = 0.0
                        st.session_state["ai_mto_df"] = df_ai
                        st.success(f"AI berhasil mengekstrak **{len(df_ai)} baris** material!")
                    except Exception as e:
                        st.error(f"Gagal memproses dengan AI: {e}")

        elif ext == "ifc":
            st.info("File `.ifc` terdeteksi! Data akan dibaca dari atribut, Qto/Pset, material, dan fallback geometri.")
            if st.button("📐 Ekstrak Data dari File IFC", type="primary"):
                with st.spinner("Sedang membaca file IFC..."):
                    try:
                        import ifcopenshell, ifcopenshell.geom, ifcopenshell.util.element, ifcopenshell.util.unit
                        with tempfile.NamedTemporaryFile(delete=False, suffix=".ifc") as tmp:
                            tmp.write(uploaded_ai.read())
                            tmp_path = tmp.name
                        model = ifcopenshell.open(tmp_path)
                        scale_to_mm = ifcopenshell.util.unit.calculate_unit_scale(model) * 1000.0
                        settings = ifcopenshell.geom.settings()
                        settings.set(settings.USE_WORLD_COORDS, True)

                        def _to_float(v):
                            try:
                                return float(v)
                            except (TypeError, ValueError):
                                return None

                        def _ambil_grade(elem):
                            mat = ifcopenshell.util.element.get_material(elem)
                            if mat is None:
                                return ""
                            if getattr(mat, "Name", None):
                                return str(mat.Name).strip()
                            if getattr(mat, "Materials", None):
                                return ", ".join(dict.fromkeys([getattr(m, "Name", "") for m in mat.Materials if getattr(m, "Name", "")]))
                            return ""

                        def _ambil_dimensi_qto(elem):
                            try:
                                qsets = ifcopenshell.util.element.get_psets(elem, qtos_only=True)
                            except TypeError:
                                qsets = ifcopenshell.util.element.get_psets(elem)
                            l_mm = w_mm = 0.0
                            for _, props in qsets.items():
                                if not isinstance(props, dict):
                                    continue
                                for k in ("Length", "NetLength", "NominalLength", "GrossLength"):
                                    if k in props and l_mm <= 0:
                                        v = _to_float(props[k])
                                        if v and v > 0:
                                            l_mm = v * scale_to_mm
                                for k in ("Width", "NetWidth", "NominalWidth", "GrossWidth"):
                                    if k in props and w_mm <= 0:
                                        v = _to_float(props[k])
                                        if v and v > 0:
                                            w_mm = v * scale_to_mm
                            return round(l_mm, 1), round(w_mm, 1)

                        def _ambil_bbox_dim(elem):
                            try:
                                shape = ifcopenshell.geom.create_shape(settings, elem)
                                verts = shape.geometry.verts
                                if not verts or len(verts) < 3:
                                    return 0.0, 0.0
                                dims = sorted([(max(verts[0::3]) - min(verts[0::3])) * 1000.0, (max(verts[1::3]) - min(verts[1::3])) * 1000.0, (max(verts[2::3]) - min(verts[2::3])) * 1000.0], reverse=True)
                                return round(dims[0], 1), round(dims[1], 1)
                            except Exception:
                                return 0.0, 0.0

                        rows_ifc = []
                        for el in model.by_type("IfcElement"):
                            if not any(el.is_a(t) for t in ("IfcBeam", "IfcColumn", "IfcPlate", "IfcMember")):
                                continue
                            name, obj_type = el.Name or "", el.ObjectType or ""
                            grade = _ambil_grade(el)
                            length_mm, width_mm = _ambil_dimensi_qto(el)
                            sumber_dim = "Qto"
                            if length_mm <= 0:
                                bb_l, bb_w = _ambil_bbox_dim(el)
                                if bb_l > 0:
                                    length_mm = bb_l
                                    if el.is_a("IfcPlate") and width_mm <= 0:
                                        width_mm = bb_w
                                    sumber_dim = "BBox"
                            raw_code = obj_type or name
                            spec_pl = parse_plate_spec(raw_code) or parse_plate_spec(name)
                            is_plate = el.is_a("IfcPlate") or (spec_pl is not None)
                            if spec_pl:
                                code_ifc = f"PL{spec_pl[0]}"
                                if width_mm <= 0:
                                    width_mm = spec_pl[1]
                            else:
                                code_ifc = raw_code
                            if is_plate and length_mm <= 0 and width_mm > 0:
                                length_mm = width_mm
                            rows_ifc.append({
                                "Reff Dwg": el.Tag or el.GlobalId[:8], "Code / Keyword": code_ifc, "Grade": grade,
                                "Mode": "2D" if is_plate else "1D", "Length (mm)": length_mm,
                                "Width (mm)": width_mm if is_plate else 0.0, "Qty": 1,
                                "Stok Length (mm)": 0.0, "Stok Width (mm)": 0.0,
                                "Remarks": f"{el.is_a()} | {name} | dim:{sumber_dim}",
                            })
                        st.session_state["ai_mto_df"] = pd.DataFrame(rows_ifc)
                        st.success(f"Berhasil membaca **{len(rows_ifc)} elemen** dari model IFC.")
                    except Exception as e:
                        st.error(f"Gagal membaca IFC: {e}")

        elif ext in ["csv", "xlsx", "xls"]:
            df_in = pd.read_csv(uploaded_ai) if ext == "csv" else pd.read_excel(uploaded_ai)
            st.dataframe(df_in.head(20), use_container_width=True, hide_index=True)
            st.info("File tabel terbaca. Kalau formatnya sesuai BOM EMI, langsung proses di **Modul 3 (Sync BOM)**.")

    if "ai_mto_df" in st.session_state and not st.session_state["ai_mto_df"].empty:
        st.subheader("Preview Hasil Ekstraksi (Silakan Edit Jika Perlu)")
        edited_ai = st.data_editor(st.session_state["ai_mto_df"], num_rows="dynamic", use_container_width=True, hide_index=True, key="editor_ai_mto")
        if st.button("➡️ Kirim Hasil ke Modul 1 (Input MTO)", type="primary"):
            st.session_state["mto_df"] = edited_ai
            st.success("Berhasil dikirim! Buka **Modul 1 (Input MTO)** atau langsung **Modul 2 (Nesting & MR)**.")
