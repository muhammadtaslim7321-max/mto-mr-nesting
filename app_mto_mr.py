import io
import json
import re
import tempfile
import zipfile

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, Side

st.set_page_config(page_title="MTO & Nesting Calculator", layout="wide")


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
    """Baca sheet 'Assembly list' dan 'Part list' untuk dokumen Exim/Subcon."""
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

    file_upload.seek(0)
    df_assy = pd.DataFrame()
    xls = pd.ExcelFile(file_upload)
    if "Assembly list" in xls.sheet_names:
        df_assy_raw = pd.read_excel(xls, sheet_name="Assembly list", skiprows=9)
        df_assy = df_assy_raw.dropna(subset=["Assembly Mark"]).copy()
        df_assy = df_assy[pd.to_numeric(df_assy["S/N"], errors="coerce").notna()].copy()

    return meta, df_assy, df_part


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

    if is_partlist:
        widths = {
            "A": 2.3, "B": 35.9, "C": 29.4, "D": 10.6, "E": 13.1,
            "F": 9.6, "G": 13.0, "H": 11.1, "I": 8.0, "J": 10.6,
            "K": 8.9, "L": 9.0, "M": 45.6,
        }
    else:
        widths = {
            "A": 13.0, "B": 48.1, "C": 30.3, "D": 13.0, "E": 20.0,
            "F": 10.6, "G": 11.3, "H": 13.0, "I": 13.0, "J": 11.6,
            "K": 12.9, "L": 20.3, "M": 34.9,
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
    """Hasilkan Excel 3 sheet untuk Assembly (Grating/Struktur) tanpa kop surat."""
    proj = meta["project_code"]
    bldg = meta["bldg_code"]

    grade_map = {}
    for assy, grp in df_part.groupby("AssemblyMark"):
        wb_rows = grp[grp["Grade"].astype(str).str.lower().str.contains("wb", na=False)]
        if not wb_rows.empty:
            grade_map[str(assy).strip()] = str(wb_rows.iloc[0]["Grade"]).strip()
        else:
            grade_map[str(assy).strip()] = str(grp.iloc[0]["Grade"]).strip() if pd.notna(grp.iloc[0]["Grade"]) else ""

    rows_keluar = []
    rows_jadi = []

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
            code_keluar = f"{proj} {bldg}-{mark} {suffix_keluar}".strip()
            code_jadi = f"{proj} {bldg}-{mark} {suffix_jadi}".strip()

            rows_keluar.append([
                code_keluar, item_name, grade, mark, round(area, 4), qty, "PCE",
                round(wt_unit * faktor_berat_keluar, 4), round(wt_tot * faktor_berat_keluar, 4),
                None, None, rem,
            ])
            rows_jadi.append([
                code_jadi, item_name, grade, mark, round(area, 4), qty, "PCE",
                round(wt_unit, 4), round(wt_tot, 4),
                None, None, rem,
            ])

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
        code_keluar = f"{proj} {bldg}-{mark} {suffix_keluar}".strip()
        rows_part.append([
            code_keluar, item_name, grade, mark, round(area, 4), qty, "PCE",
            None, round(wt_tot * faktor_berat_keluar, 4),
            None, None, rem,
        ])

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
    """Hasilkan Excel 2 sheet untuk Plate Packer / Profil Galvanis tanpa kop surat."""
    proj = meta["project_code"]
    bldg = meta["bldg_code"]
    rev = meta.get("rev", "0")

    rows_keluar = []
    rows_jadi = []

    for _, r in df_items.iterrows():
        part_mark = str(r["PartMark"]).strip() if pd.notna(r["PartMark"]) else ""
        desc = str(r["Description"]).strip() if pd.notna(r["Description"]) else ""
        grade = str(r["Grade"]).strip() if pd.notna(r["Grade"]) else ""
        qty = float(r["Qty"]) if pd.notna(r["Qty"]) else 1.0
        area = float(r["S/Area"]) if pd.notna(r["S/Area"]) else 0.0
        wt_unit = float(r["Weight"]) if pd.notna(r["Weight"]) else 0.0
        wt_tot = float(r["T Weight"]) if pd.notna(r["T Weight"]) else (wt_unit * qty)
        rem = str(r["Remarks"]).strip() if pd.notna(r["Remarks"]) else ""

        item_name = f"{desc}-{part_mark}"
        code_keluar = f"{proj} {bldg}_R{rev}-{part_mark}  {suffix_keluar}".strip()
        code_jadi = f"{proj} {bldg}_R{rev}-{part_mark}  {suffix_jadi}".strip()

        rows_keluar.append([
            code_keluar, item_name, grade, part_mark, round(area, 4), qty, "PCE",
            None, round(wt_tot * faktor_berat_keluar, 4),
            None, None, rem,
        ])
        rows_jadi.append([
            code_jadi, item_name, grade, part_mark, round(area, 4), qty, "PCE",
            round(wt_unit, 4), round(wt_tot, 4),
            None, None, rem,
        ])

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        wb = writer.book
        if "Sheet" in wb.sheetnames:
            wb.remove(wb["Sheet"])
        _tulis_sheet_exim(
            wb, "Barang keluar ke Vendor", rows_keluar, building_eq,
            is_partlist=False, use_div_formula=True, total_remark="Exclude Zinc HDG ",
        )
        _tulis_sheet_exim(
            wb, "Barang Jadi dari Vendor", rows_jadi, building_eq,
            is_partlist=False, use_div_formula=False, total_remark="Include Zinc HDG ",
        )

    buf.seek(0)
    return buf, len(rows_keluar)


def grup_label_galv(desc):
    """Kelompokkan Description BOM menjadi nama grup: 'Plate Packer 1mm', 'Plate Packer 2mm', atau nama profil."""
    d = str(desc).strip()
    spec_pl = parse_plate_spec(d)
    if spec_pl:
        return f"Plate Packer {spec_pl[0]}mm"
    return d


def baca_mr_lama(file_upload):
    """Baca file MR Lama dari semua sheet (format Tab 2 maupun template MR kantor EMI FM-PRJ-01)."""
    xls = pd.ExcelFile(file_upload, engine="openpyxl")

    for sheet in xls.sheet_names:
        df_raw = pd.read_excel(xls, sheet_name=sheet, header=None)
        header_idx = None
        kol_code_idx = None
        kol_qty_idx = None

        for i in range(min(40, len(df_raw))):
            row_vals = [re.sub(r"\s+", " ", str(v)).strip().lower() for v in df_raw.iloc[i].values]
            c_idx = next((idx for idx, v in enumerate(row_vals) if v in ("code", "item code", "kode", "kode barang")), None)
            q_idx = next((idx for idx, v in enumerate(row_vals) if v in ("qty.", "qty", "quantity") or v.startswith("qty")), None)
            if c_idx is not None and q_idx is not None:
                header_idx = i
                kol_code_idx = c_idx
                kol_qty_idx = q_idx
                break

        if header_idx is not None:
            df_lama = df_raw.iloc[header_idx + 1:].copy()
            cols = [re.sub(r"\s+", " ", str(v)).strip() for v in df_raw.iloc[header_idx].values]
            df_lama.columns = cols
            kol_code = cols[kol_code_idx]
            kol_qty = cols[kol_qty_idx]

            df_lama[kol_code] = df_lama[kol_code].astype(str).str.strip()
            df_lama[kol_qty] = pd.to_numeric(df_lama[kol_qty], errors="coerce")

            df_lama = df_lama[
                df_lama[kol_code].notna()
                & (df_lama[kol_code] != "")
                & (df_lama[kol_code].str.lower() != "nan")
                & df_lama[kol_qty].notna()
                & (df_lama[kol_qty] > 0)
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
        kw = kiri.strip().upper()
        try:
            panjang = float(kanan.strip().replace(",", "."))
            if kw and panjang > 0:
                rules.append((kw, panjang))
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

        kw_up = kw.upper()
        is_fastener = is_fastener_item(kw_up)
        spec_pl = parse_plate_spec(kw)

        if spec_pl:
            kw = f"PL{spec_pl[0]}"
            if p_wid <= 0:
                p_wid = spec_pl[1]
            mode = "2D"
        elif p_wid > 0:
            mode = "2D"
        elif is_fastener:
            mode = "PCS"

        unit_default = "Lembar" if mode == "2D" else ("Pcs" if mode == "PCS" else "Batang")
        code, desc, grade, unit, berat = kw, kw, grade_mto, unit_default, 0.0
        status_match = "⚠️ CEK MANUAL"

        if not db.empty:
            mask = (db["Code"] + " " + db["Material Description"] + " " + db["Grade"]).str.lower()
            cari_kata = (f"{kw} {grade_mto}").lower().split()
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
            stok_p_item = 0.0
            stok_l_item = 0.0

        key = (mode, code, desc, grade, unit, berat, status_match, stok_p_item, stok_l_item)
        if key not in grup:
            grup[key] = []
        if mode == "PCS":
            grup[key].append(qty)
        else:
            for _ in range(qty):
                grup[key].append((p_len, p_wid) if mode == "2D" else p_len)

    mr_rows = []
    cut_rows = []
    for (mode, code, desc, grade, unit, berat, status_match, stok_p_item, stok_l_item), items in grup.items():
        if mode == "1D":
            batang = nesting_1d(stok_p_item, kerf, items)
            qty_beli = len(batang)
            len_out = f"{stok_p_item:g}"
            wid_out = ""
            tot_wt = (qty_beli * stok_p_item / 1000.0) * berat
            for i, b in enumerate(batang, 1):
                sisa = stok_p_item - (sum(b) + kerf * max(0, len(b) - 1))
                cut_rows.append({"Code": code, "Mode": "1D", "Stok (mm)": len_out, "Batang/Plat Ke": f"Batang {i}", "Potongan (mm)": ", ".join(f"{x:g}" for x in b), "Sisa (mm)": str(round(sisa, 1))})
        elif mode == "2D":
            sheets = nesting_2d(stok_p_item, stok_l_item, kerf, items)
            qty_beli = len(sheets)
            len_out = f"{stok_l_item:g}"
            wid_out = f"{stok_p_item:g}"
            size_txt = f"{stok_p_item:g} x {stok_l_item:g}"
            tot_wt = (qty_beli * (stok_p_item * stok_l_item) / 1_000_000.0) * berat
            for i, sh in enumerate(sheets, 1):
                isi = ", ".join(f"{it['p']:g}x{it['l']:g}{'(R)' if it['rotated'] else ''}" for it in sh["items"])
                cut_rows.append({"Code": code, "Mode": "2D", "Stok (mm)": size_txt, "Batang/Plat Ke": f"Plat {i}", "Potongan (mm)": isi, "Sisa (mm)": "-"})
        else:
            qty_beli = int(sum(items))
            len_out = ""
            wid_out = ""
            tot_wt = qty_beli * berat

        mr_rows.append({
            "Status Match": status_match,
            "Item Code": code,
            "Length (mm)": len_out,
            "Width (mm)": wid_out,
            "Qty.": qty_beli,
            "Unit": unit,
            "Grade": grade,
            "Material Description": desc,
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
            Total_Qty=("Qty", "sum"),
            Total_Area_m2=("S/Area (m2)", "sum"),
            Total_Weight_kg=("T Weight (kg)", "sum"),
        )
        rekap.to_excel(writer, sheet_name="Summary Grating", index=False)
    buf.seek(0)
    return buf


# =========================================================
# BAGIAN 2: ANTARMUKA WEB (5 TAB + PANEL ATAS TANPA SIDEBAR)
# =========================================================

st.title("Material Control & Nesting Tool")
st.caption("Perhitungan MTO, Nesting, Rekonsiliasi BOM vs MR, Dokumen Subcon Kawasan Berikat, & AI Reader.")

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

with st.expander("⚙️ Pengaturan: Database Material & Ukuran Standart (Klik untuk buka / tutup)", expanded=("db" not in st.session_state)):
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
            opsi_plate = st.selectbox(
                "Plate Default (2D)",
                ["1800 x 6000", "1829 x 6029", "1800 x 12000", "Custom"],
                index=0,
            )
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
            rules_1d_text = st.text_area(
                "Daftar Ukuran Standart 1D",
                value=DEFAULT_RULES_1D_TEXT,
                height=200,
                key="rules_1d_text",
                label_visibility="collapsed",
            )
        rules_1d_list = parse_rules_1d(rules_1d_text)

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📝 1. Input MTO",
    "⚙️ 2. Hasil Nesting & Rekap MR",
    "🔄 3. Sinkronisasi BOM & Rekonsiliasi",
    "📄 4. Dokumen Subcon (Exim)",
    "🤖 5. AI Reader (PDF / IFC / CSV)",
])

with tab1:
    st.markdown("**Copy-paste langsung dari Excel**, atau tarik otomatis dari **Tab 3 (Sinkronisasi BOM)** / **Tab 5 (AI Reader)**.")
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
                df_work,
                cari=cari_kw,
                ganti_code=ganti_kw,
                ganti_grade=ganti_grd,
                set_stok_len=set_stok_1d_bulk if set_stok_1d_bulk > 0 else None,
                merge_same=merge_rows,
            )
            st.rerun()

    with st.form("form_input_mto"):
        edited_mto = st.data_editor(
            st.session_state["mto_df"],
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            key="editor_mto",
        )
        simpan_mto = st.form_submit_button("💾 Simpan Perubahan Tabel MTO", type="primary")
        if simpan_mto:
            st.session_state["mto_df"] = edited_mto
            st.success("Perubahan tabel MTO berhasil disimpan! Silakan lanjut ke Tab 2.")

with tab2:
    if st.button("🚀 Proses Nesting & Hitung Kebutuhan", type="primary"):
        df_mto = st.session_state["mto_df"].dropna(subset=["Code / Keyword", "Length (mm)", "Qty"]).copy()
        if df_mto.empty:
            st.warning("Tabel MTO masih kosong.")
        else:
            db = st.session_state.get("db", pd.DataFrame())
            df_mr, df_cut = proses_mto_ke_mr(
                df_mto, db,
                rules_1d_list, default_stok_1d,
                default_stok_2d_p, default_stok_2d_l, default_kerf
            )
            st.session_state["df_mr"] = df_mr
            st.session_state["df_cut"] = df_cut
            jml_cek = int((df_mr["Status Match"] == "⚠️ CEK MANUAL").sum())
            if jml_cek > 0:
                st.warning(f"Selesai! Dihasilkan {len(df_mr)} item. Ada **{jml_cek} item** bertanda **⚠️ CEK MANUAL** (belum cocok persis di database).")
            else:
                st.success(f"Selesai! Semua {len(df_mr)} item cocok dengan database (✅ OK).")

    if "df_mr" in st.session_state:
        st.subheader("Rekap Siap Copy ke Template MR Kantor")
        st.dataframe(st.session_state["df_mr"], use_container_width=True, hide_index=True)

        excel_bytes = buat_excel_rekap(st.session_state["df_mr"], st.session_state["df_cut"])
        st.download_button(
            label="📥 Download Rekap & Cutting List (.xlsx)",
            data=excel_bytes,
            file_name="Rekap_Nesting_MR.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        with st.expander("Lihat Detail Cutting List"):
            st.dataframe(st.session_state["df_cut"], use_container_width=True, hide_index=True)

with tab3:
    st.subheader("1. Upload & Pisahkan BOM Otomatis (Non-Grating vs Grating Vendor)")
    bom_file = st.file_uploader("Upload file BOM Excel (.xls / .xlsx)", type=["xls", "xlsx", "xlsm"], key="bom_uploader")
    if bom_file is not None:
        try:
            df_bom_mto, df_grating = baca_bom_partlist(bom_file)
            st.success(f"BOM terbaca: **{len(df_bom_mto)} baris Non-Grating (Workshop)** & **{len(df_grating)} baris Grating (Vendor)**.")

            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown("### A. Material Fabrikasi (Non-Grating)")
                st.dataframe(df_bom_mto.head(15), use_container_width=True, hide_index=True)
                if st.button("➡️ Kirim Non-Grating ke Tab 1 (MTO)", type="primary"):
                    st.session_state["mto_df"] = df_bom_mto
                    st.success("Berhasil dikirim!
