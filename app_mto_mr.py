import io
import re

import pandas as pd
import streamlit as st

st.set_page_config(page_title="MTO & Nesting Calculator", layout="wide")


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


def proses_mto_ke_mr(df_mto, db, stok_1d, stok_2d_p, stok_2d_l, kerf):
    """Fungsi inti untuk memproses tabel MTO/BOM menjadi Rekap MR + Cutting List."""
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
