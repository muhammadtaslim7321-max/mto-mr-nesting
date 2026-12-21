import io
import re

import pandas as pd
import streamlit as st

st.set_page_config(page_title="MTO & Nesting Calculator", layout="wide")


# =========================================================
# BAGIAN 1: LOGIKA DATABASE, BOM & NESTING (1D, 2D & PCS)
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
                "Stok Length (mm)": 0.0,
                "Stok Width (mm)": 0.0,
                "Remarks": f"{r['PartMark']} | {remarks}".strip(" |"),
            })

    return pd.DataFrame(non_grating), pd.DataFrame(grating_vendor)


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

            # Buang baris kosong dan baris sub-judul seperti "Profile", "Plate", "Accessories"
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
    """Ubah teks 'PROFIL = PANJANG' menjadi list tuple (KEYWORD, PANJANG)."""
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
    """Tentukan panjang stok 1D berdasarkan input manual atau list custom."""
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
    """Fungsi inti untuk memproses tabel MTO/BOM menjadi Rekap MR + Cutting List."""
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
        is_fastener = bool(
            re.match(r"^(BM|NM|WM|M)\s*\d", kw_up)
            or any(k in kw_up for k in ["BOLT", "NUT", "WASHER", "STUD", "ANCHOR", "BAUT", "MUR", "RING"])
        )

        if p_wid > 0:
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
            stok_p_item = tentukan_stok_1d(
                f"{code} {desc} {kw}", rules_1d, stok_1d_default, stok_len_manual
            )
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
# BAGIAN 2: ANTARMUKA WEB (3 TAB RINGKAS)
# =========================================================

st.title("MTO → Nesting → Rekap Siap Input MR")
st.caption("Hitung kebutuhan batang/lembar, deteksi Item Code otomatis, dan rekonsiliasi BOM Baru vs MR Lama.")

DEFAULT_RULES_1D_TEXT = """WF = 12000
H-BEAM = 12000
UNP = 12000
UB = 12000
UC = 12000
CNP = 6000
UA = 6000
PIPE = 6000
CHS = 6000
SHS = 6000"""

with st.sidebar:
    st.header("1. Database Material")
    db_file = st.file_uploader("Upload Database Excel (.xlsx)", type=["xlsx", "xlsm"])
    if db_file is not None:
        st.session_state["db"] = baca_database(db_file)
        st.success(f"{len(st.session_state['db'])} material dimuat.")
    elif "db" not in st.session_state:
        st.info("Upload database material agar Item Code, Grade, dan Berat otomatis tertarik.")

    st.divider()
    st.header("2. Ukuran Standart")

    with st.expander("📋 Atur List Custom 1D (Klik untuk edit)", expanded=False):
        st.caption("Format: `PROFIL = PANJANG` (satu per baris). Tidak akan hilang saat pindah tab.")
        rules_1d_text = st.text_area(
            "Daftar Ukuran Standart 1D",
            value=DEFAULT_RULES_1D_TEXT,
            height=220,
            key="rules_1d_text",
            label_visibility="collapsed",
        )
    rules_1d_list = parse_rules_1d(rules_1d_text)

    default_stok_1d = st.number_input("Default 1D Lainnya (mm)", value=6000.0, step=1000.0)

    opsi_plate = st.selectbox(
        "Ukuran Standart Plate Default (2D)",
        ["1800 x 6000", "1829 x 6029", "1800 x 12000", "Custom"],
        index=0,
    )
    if opsi_plate == "1800 x 6000":
        default_stok_2d_p, default_stok_2d_l = 1800.0, 6000.0
    elif opsi_plate == "1829 x 6029":
        default_stok_2d_p, default_stok_2d_l = 1829.0, 6029.0
    elif opsi_plate == "1800 x 12000":
        default_stok_2d_p, default_stok_2d_l = 1800.0, 12000.0
    else:
        default_stok_2d_p = st.number_input("Plate Width (mm)", value=1800.0, step=100.0)
        default_stok_2d_l = st.number_input("Plate Length (mm)", value=6000.0, step=100.0)

    default_kerf = st.number_input("Kerf / Sayatan (mm)", value=3.0, step=0.5)

tab1, tab2, tab3 = st.tabs([
    "📝 1. Input MTO",
    "⚙️ 2. Hasil Nesting & Rekap MR",
    "🔄 3. Sinkronisasi BOM & Rekonsiliasi",
])

with tab1:
    st.markdown("**Copy-paste langsung dari Excel**, atau tarik otomatis dari **Tab 3 (Sinkronisasi BOM)**.")
    st.caption("Biarkan **Stok Length (mm)** & **Stok Width (mm)** bernilai `0` agar otomatis mengikuti aturan sidebar. Isi angka jika ada ukuran khusus di luar daftar.")
    if "mto_df" not in st.session_state:
        st.session_state["mto_df"] = pd.DataFrame([
            {"Reff Dwg": "DWG-01", "Code / Keyword": "PL10", "Grade": "SS400", "Mode": "2D", "Length (mm)": 2000.0, "Width (mm)": 500.0, "Qty": 2, "Stok Length (mm)": 0.0, "Stok Width (mm)": 0.0, "Remarks": ""},
            {"Reff Dwg": "DWG-02", "Code / Keyword": "UNP 100", "Grade": "SS400", "Mode": "1D", "Length (mm)": 3500.0, "Width (mm)": 0.0, "Qty": 4, "Stok Length (mm)": 0.0, "Stok Width (mm)": 0.0, "Remarks": ""},
            {"Reff Dwg": "DWG-03", "Code / Keyword": "UA 50x50x5", "Grade": "SS400", "Mode": "1D", "Length (mm)": 2500.0, "Width (mm)": 0.0, "Qty": 4, "Stok Length (mm)": 0.0, "Stok Width (mm)": 0.0, "Remarks": ""},
        ])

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

            st.divider()
            st.subheader("2. Rekonsiliasi: BOM Baru vs MR Lama")
            st.caption("Bisa langsung upload file MR kantor EMI (`FM-PRJ-01`) atau file rekap hasil download Tab 2.")
            mr_lama_file = st.file_uploader("Upload Rekap MR Lama (.xlsx)", type=["xlsx", "xlsm"], key="mr_lama_uploader")
            if mr_lama_file is not None and not df_bom_mto.empty:
                db = st.session_state.get("db", pd.DataFrame())
                df_bom_mr, _ = proses_mto_ke_mr(
                    df_bom_mto, db,
                    rules_1d_list, default_stok_1d,
                    default_stok_2d_p, default_stok_2d_l, default_kerf
                )
                df_lama, kol_code, kol_qty = baca_mr_lama(mr_lama_file)

                if kol_code and kol_qty and df_lama is not None:
                    lama_grp = df_lama.groupby(kol_code, as_index=False)[kol_qty].sum().rename(
                        columns={kol_code: "Item Code", kol_qty: "Qty MR Lama"}
                    )
                    bom_grp = df_bom_mr.groupby(["Item Code", "Grade", "Unit"], as_index=False)["Qty."].sum().rename(
                        columns={"Qty.": "Qty Kebutuhan BOM"}
                    )
                    banding = pd.merge(bom_grp, lama_grp, on="Item Code", how="outer")
                    banding["Qty Kebutuhan BOM"] = banding["Qty Kebutuhan BOM"].fillna(0).astype(int)
                    banding["Qty MR Lama"] = banding["Qty MR Lama"].fillna(0).astype(int)
                    banding["Selisih (BOM - MR)"] = banding["Qty Kebutuhan BOM"] - banding["Qty MR Lama"]

                    def status_selisih(s):
                        if s > 0:
                            return "⚠️ KURANG (Buat MR Tambahan)"
                        elif s < 0:
                            return "ℹ️ LEBIH (Stok / Evaluasi)"
                        return "✅ OK"

                    banding["Status"] = banding["Selisih (BOM - MR)"].apply(status_selisih)
                    st.dataframe(banding, use_container_width=True, hide_index=True)

                    buf_rek = io.BytesIO()
                    banding.to_excel(buf_rek, index=False, engine="openpyxl")
                    buf_rek.seek(0)
                    st.download_button(
                        label="📥 Download Hasil Rekonsiliasi (.xlsx)",
                        data=buf_rek,
                        file_name="Rekonsiliasi_BOM_vs_MR.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    st.error("File MR Lama harus memiliki kolom 'Item Code' (atau 'Code') dan 'Qty.' (atau 'Qty').")
        except Exception as e:
            st.error(f"Gagal membaca BOM: {e}\nPastikan sheet bernama 'Part list' dan library xlrd sudah terpasang.")
