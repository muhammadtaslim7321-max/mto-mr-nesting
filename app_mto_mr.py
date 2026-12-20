import io
import re
from datetime import date

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

st.set_page_config(page_title="MTO to MR (FM-PRJ-01) - EMI", layout="wide")


# =========================================================
# BAGIAN 1: LOGIKA DATABASE, BOM & NESTING (1D & 2D)
# =========================================================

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
    """Baca BOM Excel format EMI/Tekla (sheet 'Part list', header di baris 10).
    
    Mengembalikan tuple: (df_non_grating, df_grating_vendor)
    """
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

        # Pisahkan Grating (WB...) untuk vendor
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
            cocok_pl = re.match(r"^PL\s*(\d+(?:[.,]\d+)?)\s*[xX*]\s*(\d+(?:[.,]\d+)?)$", desc)
            if cocok_pl:
                tebal = cocok_pl.group(1).replace(",", ".")
                lebar = float(cocok_pl.group(2).replace(",", "."))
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
                "Remarks": f"{r['PartMark']} | {remarks}".strip(" |"),
            })

    return pd.DataFrame(non_grating), pd.DataFrame(grating_vendor)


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


# =========================================================
# BAGIAN 2: GENERATOR EXCEL (MR FM-PRJ-01 & VENDOR GRATING)
# =========================================================

def buat_excel_mr(meta, df_mr, df_mto, df_cut):
    wb = Workbook()
    ws = wb.active
    ws.title = "MR (FM-PRJ-01)"

    thin = Side(border_style="thin", color="000000")
    med = Side(border_style="medium", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    font_bold = Font(name="Calibri", size=10, bold=True)
    font_norm = Font(name="Calibri", size=10)
    fill_hdr = PatternFill("solid", fgColor="EFEFEF")

    ws.merge_cells("A1:B2")
    ws["A1"] = "EMI"
    ws["A1"].font = Font(name="Georgia", size=20, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("C1:L2")
    ws["C1"] = "M A T E R I A L   R E Q U E S T   ( M R )"
    ws["C1"].font = Font(name="Georgia", size=18, bold=True)
    ws["C1"].alignment = Alignment(horizontal="center", vertical="center")

    info_kiri = [
        ("MR No.", meta["mr_no"]),
        ("Project", meta["project"]),
        ("Title", meta["title"]),
        ("Reff. Dwg.", meta["reff_dwg"]),
    ]
    info_tengah = [
        ("Revise", meta["revise"]),
        ("Priority", meta["priority"]),
        ("Date", meta["date"]),
        ("Total Page / s", meta["total_page"]),
    ]
    for i, (k, v) in enumerate(info_kiri, start=3):
        ws.cell(i, 1, k).font = font_bold
        ws.cell(i, 3, f":  {v}").font = font_norm
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=5)

    for i, (k, v) in enumerate(info_tengah, start=3):
        ws.cell(i, 6, k).font = font_bold
        ws.cell(i, 8, f":  {v}").font = font_norm
        ws.merge_cells(start_row=i, start_column=6, end_row=i, end_column=7)
        ws.merge_cells(start_row=i, start_column=8, end_row=i, end_column=9)

    ws.cell(3, 10, "No. Form").font = font_bold
    ws.cell(3, 11, f":  {meta['no_form']}").font = font_norm
    ws.merge_cells("K3:L3")
    ws.cell(5, 10, "Rev./Tgl.").font = font_bold
    ws.cell(5, 11, f":  {meta['rev_tgl']}").font = font_norm
    ws.merge_cells("K5:L5")

    headers = [
        "No.", "Code", "Material Description", "Size\n(mm)", "Grade",
        "Qty.", "Unit", "Total Weight\n(kg)", "Arrival Target",
        "Warehouse\nStock", "Purchasing\nProcess", "Remarks"
    ]
    widths = [5, 22, 38, 15, 12, 8, 9, 14, 14, 12, 12, 22]
    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(8, col_idx, h)
        c.font = font_bold
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(left=thin, right=thin, top=med, bottom=med)
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[8].height = 30

    row_num = 9
    for idx, r in df_mr.iterrows():
        vals = [
            f"{idx + 1}.", r["Code"], r["Material Description"], r["Size (mm)"],
            r["Grade"], r["Qty."], r["Unit"], round(r["Total Weight (kg)"], 2),
            r["Arrival Target"], r["Warehouse Stock"], r["Purchasing Process"], r["Remarks"]
        ]
        for col_idx, v in enumerate(vals, start=1):
            c = ws.cell(row_num, col_idx, v)
            c.font = font_norm
            c.border = border_all
            if col_idx in [1, 4, 5, 6, 7, 9, 10, 11]:
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx == 8:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "#,##0.00"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[row_num].height = 24
        row_num += 1

    ws.cell(row_num, 6, f"=SUM(F9:F{row_num-1})").font = font_bold
    ws.cell(row_num, 6).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row_num, 7, "Total").font = font_bold
    ws.cell(row_num, 7).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row_num, 8, f"=SUM(H9:H{row_num-1})").font = font_bold
    ws.cell(row_num, 8).number_format = "#,##0.00"
    ws.cell(row_num, 8).alignment = Alignment(horizontal="right", vertical="center")
    for col_idx in range(1, 13):
        ws.cell(row_num, col_idx).border = Border(left=thin, right=thin, top=med, bottom=med)

    ws_mto = wb.create_sheet("MTO Detail")
    ws_mto.append(list(df_mto.columns))
    for _, r in df_mto.iterrows():
        ws_mto.append(list(r))

    ws_cut = wb.create_sheet("Cutting List")
    ws_cut.append(list(df_cut.columns))
    for _, r in df_cut.iterrows():
        ws_cut.append(list(r))

    buf = io.BytesIO()
    wb.save(buf)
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
# BAGIAN 3: ANTARMUKA WEB LOKAL (STREAMLIT)
# =========================================================

st.title("MTO → BOM → Nesting → MR (FM-PRJ-01)")
st.caption("Alur terpadu dari gambar kerja / BOM hingga dokumen Material Request siap kirim ke Purchasing & Vendor.")

with st.sidebar:
    st.header("1. Database Material")
    db_file = st.file_uploader("Upload Database Excel (.xlsx)", type=["xlsx", "xlsm"])
    if db_file is not None:
        st.session_state["db"] = baca_database(db_file)
        st.success(f"{len(st.session_state['db'])} material dimuat.")
    elif "db" not in st.session_state:
        st.info("Upload database material agar Code, Grade, dan Berat otomatis tertarik.")

    st.divider()
    st.header("2. Default Pengaturan")
    default_stok_1d = st.number_input("Stok Profil 1D (mm)", value=6000.0, step=1000.0)
    default_stok_2d_p = st.number_input("Stok Plate Length (mm)", value=1800.0, step=100.0)
    default_stok_2d_l = st.number_input("Stok Plate Width (mm)", value=6000.0, step=100.0)
    default_kerf = st.number_input("Kerf / Sayatan (mm)", value=3.0, step=0.5)

tab1, tab2, tab3, tab4 = st.tabs([
    "📝 1. Input MTO (Spreadsheet)",
    "⚙️ 2. Proses Nesting & Rekap MR",
    "📄 3. Export Form MR (FM-PRJ-01)",
    "🔄 4. Sinkronisasi BOM",
])

with tab1:
    st.markdown("**Copy-paste langsung ratusan baris dari Excel**, atau tarik otomatis dari **Tab 4 (Sinkronisasi BOM)**.")
    if "mto_df" not in st.session_state:
        st.session_state["mto_df"] = pd.DataFrame([
            {"Reff Dwg": "DWG-01", "Code / Keyword": "PL10", "Grade": "SS400", "Mode": "2D", "Length (mm)": 2000.0, "Width (mm)": 500.0, "Qty": 2, "Remarks": ""},
            {"Reff Dwg": "DWG-02", "Code / Keyword": "CHS 10,3", "Grade": "A53-B", "Mode": "1D", "Length (mm)": 2500.0, "Width (mm)": 0.0, "Qty": 4, "Remarks": ""},
        ])

    edited_mto = st.data_editor(
        st.session_state["mto_df"],
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
    )
    st.session_state["mto_df"] = edited_mto

with tab2:
    if st.button("🚀 Proses Nesting & Susun MR", type="primary"):
        df_mto = st.session_state["mto_df"].dropna(subset=["Code / Keyword", "Length (mm)", "Qty"]).copy()
        if df_mto.empty:
            st.warning("Tabel MTO masih kosong.")
        else:
            db = st.session_state.get("db", pd.DataFrame())
            grup = {}
            for _, r in df_mto.iterrows():
                kw = str(r["Code / Keyword"]).strip()
                grade_mto = str(r.get("Grade", "")).strip() if pd.notna(r.get("Grade", "")) else ""
                mode = str(r.get("Mode", "1D")).strip().upper()
                p_len = float(r["Length (mm)"])
                p_wid = float(r["Width (mm)"]) if pd.notna(r["Width (mm)"]) else 0.0
                qty = int(float(r["Qty"]))
                if p_wid > 0:
                    mode = "2D"

                code, desc, grade, unit, berat = kw, kw, grade_mto, ("Lembar" if mode == "2D" else "Batang"), 0.0
                if not db.empty:
                    mask = (db["Code"] + " " + db["Material Description"] + " " + db["Grade"]).str.lower()
                    cari_kata = (f"{kw} {grade_mto}").lower().split()
                    cocok = db[mask.apply(lambda t: all(k in t for k in cari_kata))]
                    if cocok.empty:
                        cocok = db[mask.apply(lambda t: all(k in t for k in kw.lower().split()))]
                    if not cocok.empty:
                        m = cocok.iloc[0]
                        code, desc, grade, unit, berat = m["Code"], m["Material Description"], m["Grade"], m["Unit"], m["Berat"]

                key = (mode, code, desc, grade, unit, berat)
                if key not in grup:
                    grup[key] = []
                for _ in range(qty):
                    grup[key].append((p_len, p_wid) if mode == "2D" else p_len)

            mr_rows = []
            cut_rows = []
            for (mode, code, desc, grade, unit, berat), items in grup.items():
                if mode == "1D":
                    batang = nesting_1d(default_stok_1d, default_kerf, items)
                    qty_beli = len(batang)
                    size_txt = f"{default_stok_1d:g}"
                    tot_wt = (qty_beli * default_stok_1d / 1000.0) * berat
                    for i, b in enumerate(batang, 1):
                        sisa = default_stok_1d - (sum(b) + default_kerf * max(0, len(b) - 1))
                        cut_rows.append({"Code": code, "Mode": "1D", "Batang/Plat Ke": f"Batang {i}", "Potongan (mm)": ", ".join(f"{x:g}" for x in b), "Sisa (mm)": round(sisa, 1)})
                else:
                    sheets = nesting_2d(default_stok_2d_p, default_stok_2d_l, default_kerf, items)
                    qty_beli = len(sheets)
                    size_txt = f"{default_stok_2d_p:g} x {default_stok_2d_l:g}"
                    tot_wt = (qty_beli * (default_stok_2d_p * default_stok_2d_l) / 1_000_000.0) * berat
                    for i, sh in enumerate(sheets, 1):
                        isi = ", ".join(f"{it['p']:g}x{it['l']:g}{'(R)' if it['rotated'] else ''}" for it in sh["items"])
                        cut_rows.append({"Code": code, "Mode": "2D", "Batang/Plat Ke": f"Plat {i}", "Potongan (mm)": isi, "Sisa (mm)": "-"})

                mr_rows.append({
                    "Code": code,
                    "Material Description": desc,
                    "Size (mm)": size_txt,
                    "Grade": grade,
                    "Qty.": qty_beli,
                    "Unit": unit,
                    "Total Weight (kg)": round(tot_wt, 2),
                    "Arrival Target": "",
                    "Warehouse Stock": "",
                    "Purchasing Process": "",
                    "Remarks": "",
                })

            st.session_state["df_mr"] = pd.DataFrame(mr_rows)
            st.session_state["df_cut"] = pd.DataFrame(cut_rows)
            st.success(f"Selesai! Dihasilkan {len(mr_rows)} item MR dari {len(df_mto)} baris MTO.")

    if "df_mr" in st.session_state:
        st.subheader("Hasil Rekap MR (Bisa diedit sebelum Export)")
        st.session_state["df_mr"] = st.data_editor(st.session_state["df_mr"], use_container_width=True, hide_index=True)
        with st.expander("Lihat Detail Cutting List"):
            st.dataframe(st.session_state["df_cut"], use_container_width=True, hide_index=True)

with tab3:
    st.subheader("Lengkapi Header Dokumen MR (FM-PRJ-01)")
    c1, c2, c3 = st.columns(3)
    with c1:
        mr_no = st.text_input("MR No.", "1116-MR-MTP178-26")
        project = st.text_input("Project", "MTP178")
        title = st.text_input("Title", "WTU Pipe Spool")
        reff_dwg = st.text_input("Reff. Dwg.", "DWG & MTO")
    with c2:
        revise = st.text_input("Revise", "0")
        priority = st.text_input("Priority", "Please See Arrival Target")
        tgl_mr = st.text_input("Date", date.today().strftime("%d %b %y"))
        total_page = st.text_input("Total Page / s", "1")
    with c3:
        no_form = st.text_input("No. Form", "FM-PRJ-01")
        rev_tgl = st.text_input("Rev./Tgl.", "02 / 05-01-2015")

    if "df_mr" in st.session_state:
        meta = {
            "mr_no": mr_no, "project": project, "title": title, "reff_dwg": reff_dwg,
            "revise": revise, "priority": priority, "date": tgl_mr, "total_page": total_page,
            "no_form": no_form, "rev_tgl": rev_tgl,
        }
        excel_bytes = buat_excel_mr(meta, st.session_state["df_mr"], st.session_state["mto_df"], st.session_state["df_cut"])
        st.download_button(
            label="📥 Download Excel MR (FM-PRJ-01)",
            data=excel_bytes,
            file_name=f"{mr_no}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
    else:
        st.info("Jalankan proses di Tab 2 terlebih dahulu sebelum mengunduh file Excel MR.")

with tab4:
    st.subheader("Upload & Pisahkan BOM Otomatis (Non-Grating vs Grating Vendor)")
    bom_file = st.file_uploader("Upload file BOM Excel (.xls / .xlsx)", type=["xls", "xlsx", "xlsm"])
    if bom_file is not None:
        try:
            df_bom_mto, df_grating = baca_bom_partlist(bom_file)
            st.success(f"BOM terbaca: **{len(df_bom_mto)} baris Non-Grating (Workshop)** & **{len(df_grating)} baris Grating (Vendor)**.")

            col_a, col_b = st.columns(2)
            with col_a:
                st.markdown("### A. Material Fabrikasi (Non-Grating)")
                st.dataframe(df_bom_mto.head(15), use_container_width=True, hide_index=True)
                if st.button("➡️ Kirim Non-Grating ke Tab 1 (MTO & Nesting)", type="primary"):
                    st.session_state["mto_df"] = df_bom_mto
                    st.success("Berhasil dikirim! Silakan buka Tab 1 untuk cek atau langsung Tab 2 untuk Proses Nesting.")

            with col_b:
                st.markdown("### B. Grating (Khusus Vendor)")
                if not df_grating.empty:
                    tot_qty = int(df_grating["Qty"].sum())
                    tot_area = df_grating["S/Area (m2)"].sum()
                    tot_wt = df_grating["T Weight (kg)"].sum()
                    st.info(f"Total Panel: **{tot_qty} pcs** | Total Luas: **{tot_area:.2f} m²** | Total Berat: **{tot_wt:.2f} kg**")
                    st.dataframe(df_grating.head(15), use_container_width=True, hide_index=True)
                    grating_bytes = buat_excel_grating(df_grating)
                    st.download_button(
                        label="📥 Download Excel Khusus Vendor Grating",
                        data=grating_bytes,
                        file_name="Rekap_Grating_Vendor.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    st.write("Tidak ada item grating yang terdeteksi di BOM ini.")
        except Exception as e:
            st.error(f"Gagal membaca BOM: {e}\nPastikan sheet bernama 'Part list' dan library xlrd sudah terpasang (pip install xlrd).")