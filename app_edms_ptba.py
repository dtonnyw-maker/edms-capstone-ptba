# -*- coding: utf-8 -*-
"""
Corporate EDMS & Governance Prototype v2 — PT Bukit Asam (Persero) Tbk
Berbasis Template_Capstone_Document_Control_Filing_PTBA.xlsx
Fitur v2:
  - Registrasi Dokumen Terkendali Baru langsung di aplikasi (RBAC + Auto-ID + Auto-Supersede)
  - Capture Record / Rekaman Terbit Baru langsung di aplikasi (Terhubung JRA + SHA-256 Hash + Immutable)
  - Tambah Klasifikasi JRA Baru (khusus DC / Approver)
  - Round-Trip Export & Re-Upload Excel 100% Kompatibel (termasuk Record Register & Audit Trail)
Acuan: ISO 9001:7.5, ISO 14001/45001/50001, ISO 30301, ISO 15489-1, ISO/IEC 27001:2022,
       ISPS Code, BIA (ISO 22317), UU 43/2009 & PerANRI 6/2021.
"""

import io
import uuid
import hashlib
import datetime
from pathlib import Path

import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# PAGE CONFIG & CORPORATE STYLING (PTBA EXECUTIVE NAVY & SLATE TEAL)
# ==============================================================================
st.set_page_config(
    page_title="Corporate EDMS & DIM Hub v2 — PTBA",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    :root {
        --navy: #1B365D;
        --teal: #2C5E7A;
        --slate-bg: #F4F7FA;
        --border: #D6E0EA;
    }
    .main-banner {
        background: linear-gradient(135deg, #1B365D 0%, #2C5E7A 100%);
        color: #FFFFFF;
        padding: 1.25rem 1.6rem;
        border-radius: 12px;
        margin-bottom: 1rem;
        box-shadow: 0 4px 12px rgba(27, 54, 93, 0.16);
    }
    .main-banner h1 {
        margin: 0;
        font-size: 1.52rem;
        font-weight: 700;
        color: #FFFFFF;
    }
    .main-banner p {
        margin: 0.35rem 0 0 0;
        font-size: 0.90rem;
        color: #E2E8F0;
    }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #D6E0EA;
        border-left: 5px solid #1B365D;
        border-radius: 10px;
        padding: 0.85rem 0.95rem;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
        height: 100%;
    }
    .kpi-label {
        font-size: 0.74rem;
        font-weight: 700;
        color: #475569;
        text-transform: uppercase;
        letter-spacing: 0.03em;
    }
    .kpi-value {
        font-size: 1.48rem;
        font-weight: 800;
        color: #1B365D;
        margin: 0.22rem 0;
    }
    .kpi-sub {
        font-size: 0.76rem;
        color: #64748B;
    }
    .watermark-box {
        position: relative;
        background: #FFFFFF;
        border: 2px dashed #2C5E7A;
        border-radius: 10px;
        padding: 1.2rem 1.4rem;
        overflow: hidden;
    }
    .watermark-stamp {
        color: rgba(185, 28, 28, 0.16);
        font-size: 1.30rem;
        font-weight: 800;
        text-align: center;
        letter-spacing: 0.08em;
        border: 2px solid rgba(185, 28, 28, 0.18);
        padding: 0.4rem;
        margin: 0.6rem 0;
        border-radius: 6px;
        user-select: none;
    }
    .badge-ok { background:#DCFCE7; color:#166534; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.8rem; }
    .badge-warn { background:#FEF3C7; color:#92400E; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.8rem; }
    .badge-err { background:#FEE2E2; color:#991B1B; padding:2px 8px; border-radius:999px; font-weight:700; font-size:0.8rem; }
    </style>
    """,
    unsafe_allow_html=True,
)

DEFAULT_EXCEL_PATH = Path(__file__).parent / "Template_Capstone_Document_Control_Filing_PTBA.xlsx"

ROLES = [
    "Pengguna / Operator Site",
    "Penyusun / Process Owner",
    "Reviewer Lintas Fungsi (HSE/Legal/QC)",
    "Approver (Manajer / GM / KTT / Direksi)",
    "Document Controller (DC)",
    "MR / Lead Auditor Internal",
    "IT System Administrator",
]

ROLE_DEFAULT_USERS = {
    "Pengguna / Operator Site": "Budi Santoso (Operator Hauling TAL)",
    "Penyusun / Process Owner": "Andi Pratama (Process Owner OPS)",
    "Reviewer Lintas Fungsi (HSE/Legal/QC)": "Siti Rahma (Reviewer HSE/Legal)",
    "Approver (Manajer / GM / KTT / Direksi)": "GM Operasi / KTT PTBA",
    "Document Controller (DC)": "Dina Kusuma (Document Controller CMS)",
    "MR / Lead Auditor Internal": "Tonny Widjaja (Lead Auditor / CMS)",
    "IT System Administrator": "Raka Wijaya (IT Security Admin)",
}

FUNGSI_LIST = ["OPS", "HSE", "ENG", "PRT", "CMS", "PROC", "LEG", "FIN", "HR"]
JENIS_LIST = ["KB", "PR", "IK", "FR", "DW"]
HIERARKI_LIST = ["Level 1", "Level 2", "Level 3", "Level 4"]
SKKAD_LIST = ["Biasa / Internal", "Internal", "Terbatas", "Terbatas (Arsip)", "Rahasia", "Sangat Rahasia"]
STATUS_DOC_LIST = ["Berlaku", "Review", "Draft", "Superseded", "Dicabut"]
HOLD_LIST = ["Clear", "HOLD - Investigasi", "HOLD - Sengketa", "HOLD - Audit"]

# ==============================================================================
# HELPER FUNCTIONS: DATE, HASH, AUTO-ID & FORMULA ENGINE
# ==============================================================================
def add_years(d: datetime.date, years: int) -> datetime.date:
    try:
        return d.replace(year=d.year + years)
    except ValueError:
        return d.replace(month=2, day=28, year=d.year + years)


def parse_excel_date(val):
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    if isinstance(val, str):
        v = val.strip()
        for fmt in ("%Y-%m-%d", "%d-%b-%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.datetime.strptime(v, fmt).date()
            except ValueError:
                pass
    return None


def compute_sha256_short(payload_bytes: bytes) -> str:
    return hashlib.sha256(payload_bytes).hexdigest()[:16].upper()


def suggest_next_doc_id(df_ml: pd.DataFrame, fungsi: str, jenis: str, entitas: str = "BA") -> str:
    prefix = f"{entitas}-{fungsi}-{jenis}-"
    max_num = 0
    for doc_id in df_ml["Doc ID"].astype(str):
        if doc_id.startswith(prefix):
            tail = doc_id[len(prefix):]
            digits = "".join(ch for ch in tail if ch.isdigit())
            if digits:
                max_num = max(max_num, int(digits))
    return f"{prefix}{max_num + 1:03d}"


def suggest_next_record_id(df_rec: pd.DataFrame, fungsi: str, year: int, entitas: str = "BA") -> str:
    prefix = f"{entitas}-{fungsi}-RC-{year}-"
    max_num = 0
    if len(df_rec) > 0 and "Record ID" in df_rec.columns:
        for rec_id in df_rec["Record ID"].astype(str):
            if rec_id.startswith(prefix):
                tail = rec_id[len(prefix):]
                digits = "".join(ch for ch in tail if ch.isdigit())
                if digits:
                    max_num = max(max_num, int(digits))
    return f"{prefix}{max_num + 1:03d}"


def init_default_records() -> pd.DataFrame:
    rows = [
        {
            "No": 1,
            "Record ID": "BA-OPS-RC-2026-026",
            "Judul / Perihal Rekaman": "Checklist P2H Dump Truck HD785-04 Shift 1 Pit TAL",
            "Kode Klasifikasi JRA": "BA-REC-HSE-01",
            "Doc Acuan (Blank Form)": "BA-HSE-FR-003 (Rev.01)",
            "Fungsi / Owner": "OPS",
            "Tanggal Terbit / Transaksi": datetime.date(2026, 12, 14),
            "Site / Lokasi": "Tanjung Enim (TAL) - Pit Barat",
            "ID Transaksi / Aset": "WO-2026-026 / HD785-04",
            "Media": "Hybrid (Form Cetak + Scan PDF/A)",
            "Locator Fisik": "GD-SITE-R02-B14-F01",
            "EDMS Path": "/BA/OPS/P2H/Records/2026/12",
            "Status Legal Hold": "HOLD - Investigasi",
            "Hash Integritas (SHA-256)": "9F4A2B1C8D7E6012",
            "Captured By": "Supervisor OPS TAL",
        },
        {
            "No": 2,
            "Record ID": "BA-OPS-RC-2026-027",
            "Judul / Perihal Rekaman": "Laporan Produksi & Uji Kalori Batu Bara Lot Des-02",
            "Kode Klasifikasi JRA": "BA-REC-OPS-01",
            "Doc Acuan (Blank Form)": "BA-OPS-PR-001 (Rev.02)",
            "Fungsi / Owner": "OPS",
            "Tanggal Terbit / Transaksi": datetime.date(2026, 12, 15),
            "Site / Lokasi": "Tanjung Enim (TAL) - ROM Stockpile",
            "ID Transaksi / Aset": "LOT-2026-12-02",
            "Media": "Digital (Born-Digital PDF/A)",
            "Locator Fisik": "GD-OPS-R03-B09-F04",
            "EDMS Path": "/BA/OPS/Produksi/Records/2026/12",
            "Status Legal Hold": "Clear",
            "Hash Integritas (SHA-256)": "4C81E2A773B90D55",
            "Captured By": "QC Lab & Produksi",
        },
        {
            "No": 3,
            "Record ID": "BA-PRC-RC-2026-028",
            "Judul / Perihal Rekaman": "BAST & Dokumen Klaim Kontrak Hauling PT Aruna Logistik Nusantara",
            "Kode Klasifikasi JRA": "BA-REC-PRC-01",
            "Doc Acuan (Blank Form)": "Kontrak Induk Jasa Hauling",
            "Fungsi / Owner": "PROC",
            "Tanggal Terbit / Transaksi": datetime.date(2026, 11, 28),
            "Site / Lokasi": "Kantor Pusat / TAL",
            "ID Transaksi / Aset": "PO-2026-412 / V-001",
            "Media": "Hybrid (Asli Basah + Scan 300dpi)",
            "Locator Fisik": "GD-KANTOR-R04-B22-F02",
            "EDMS Path": "/BA/PROC/Kontrak/Records/2026/11",
            "Status Legal Hold": "HOLD - Sengketa",
            "Hash Integritas (SHA-256)": "7E23D4F11A9C08B4",
            "Captured By": "Procurement Admin",
        },
        {
            "No": 4,
            "Record ID": "BA-PRT-RC-2026-011",
            "Judul / Perihal Rekaman": "Berita Acara Audit Internal & Drill Keamanan ISPS Code Kertapati",
            "Kode Klasifikasi JRA": "BA-REC-PRT-01",
            "Doc Acuan (Blank Form)": "BA-PRT-PR-005 (Rev.02)",
            "Fungsi / Owner": "PRT",
            "Tanggal Terbit / Transaksi": datetime.date(2026, 12, 2),
            "Site / Lokasi": "Pelabuhan Kertapati (KTP)",
            "ID Transaksi / Aset": "ISPS-AUD-2026-KTP",
            "Media": "Digital (e-Sign UU ITE)",
            "Locator Fisik": "GD-PORT-LOCK-01-F03",
            "EDMS Path": "/BA/PRT/ISPS/Records/2026/12",
            "Status Legal Hold": "Clear",
            "Hash Integritas (SHA-256)": "A190C5E44B7D213F",
            "Captured By": "Tonny Widjaja (Lead Auditor / CMS)",
        },
    ]
    return pd.DataFrame(rows)


def enrich_master_list(df: pd.DataFrame, ref_date: datetime.date) -> pd.DataFrame:
    df = df.copy()
    next_dates = []
    days_left = []
    for _, row in df.iterrows():
        status = str(row["Status Dokumen"]).strip()
        eff = parse_excel_date(row["Tanggal Efektif"])
        cyc = row["Siklus Review (Thn)"]
        if status in ("Berlaku", "Review") and eff is not None and pd.notna(cyc):
            nd = add_years(eff, int(cyc))
            next_dates.append(nd)
            days_left.append((nd - ref_date).days)
        else:
            next_dates.append(None)
            days_left.append(None)
    df["Next Review Date"] = next_dates
    df["Sisa Hari Review"] = days_left
    return df


def enrich_external_register(df: pd.DataFrame, ref_date: datetime.date) -> pd.DataFrame:
    df = df.copy()
    days_list = []
    alerts = []
    for _, row in df.iterrows():
        exp = parse_excel_date(row["Tanggal Kedaluwarsa"])
        if exp is None:
            days_list.append(None)
            alerts.append("Aktif (Pantau)")
        else:
            delta = (exp - ref_date).days
            days_list.append(delta)
            if delta < 0:
                alerts.append("EXPIRED - BLOKIR")
            elif delta <= 30:
                alerts.append("KRITIS (H-30)")
            elif delta <= 90:
                alerts.append("PERINGATAN (H-90)")
            elif delta <= 180:
                alerts.append("PERSIAPAN (H-180)")
            else:
                alerts.append("AMAN")
    df["Sisa Hari Berlaku"] = days_list
    df["Alert Status"] = alerts
    return df


def enrich_jra(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    totals = []
    decisions = []
    for _, row in df.iterrows():
        akt = row["Retensi Aktif (Thn)"]
        inakt = row["Retensi Inaktif (Thn)"]
        if isinstance(akt, (int, float)) and not pd.isna(akt):
            inakt_num = int(inakt) if isinstance(inakt, (int, float)) and not pd.isna(inakt) else 0
            totals.append(f"{int(akt) + inakt_num} Thn")
        else:
            totals.append("Permanen")

        hold = str(row["Status Legal Hold"]).strip()
        nasib = str(row["Nasib Akhir (JRA)"]).strip()
        if hold != "Clear":
            decisions.append("TAHAN (LEGAL HOLD AKTIF)")
        elif nasib == "Permanen":
            decisions.append("SIMPAN PERMANEN / SERAH ANRI")
        elif nasib == "Dinilai Kembali":
            decisions.append("EVALUASI ULANG + PERSETUJUAN LEGAL")
        else:
            decisions.append("USUL MUSNAH + BA + LEGAL APPROVAL")
    df["Total Retensi"] = totals
    df["Keputusan Disposisi"] = decisions
    return df


def enrich_records(df_rec: pd.DataFrame, df_jra: pd.DataFrame) -> pd.DataFrame:
    df = df_rec.copy()
    jra_map = {}
    for _, jr in df_jra.iterrows():
        jra_map[str(jr["Kode Klasifikasi"]).strip()] = jr

    kat_list, ret_end_list, disp_list, bia_list = [], [], [], []
    for _, row in df.iterrows():
        kode_jra = str(row["Kode Klasifikasi JRA"]).strip()
        jr = jra_map.get(kode_jra)
        tgl = parse_excel_date(row["Tanggal Terbit / Transaksi"])
        hold = str(row["Status Legal Hold"]).strip()

        if jr is not None:
            kat = str(jr["Kategori Arsip"])
            bia = str(jr["Target BIA (RPO / RTO)"])
            nasib = str(jr["Nasib Akhir (JRA)"])
            akt = jr["Retensi Aktif (Thn)"]
            inakt = jr["Retensi Inaktif (Thn)"]
            if isinstance(akt, (int, float)) and not pd.isna(akt) and tgl is not None:
                tot_yrs = int(akt) + (int(inakt) if isinstance(inakt, (int, float)) and not pd.isna(inakt) else 0)
                ret_end = add_years(tgl, tot_yrs).strftime("%d-%b-%Y")
            else:
                ret_end = "Permanen (Vital)"

            if hold != "Clear":
                disp = "TAHAN (LEGAL HOLD)"
            elif nasib == "Permanen":
                disp = "SIMPAN PERMANEN"
            elif nasib == "Dinilai Kembali":
                disp = "DINILAI KEMBALI"
            else:
                disp = "MUSNAH SESUAI JRA"
        else:
            kat, ret_end, disp, bia = "Dinamis", "-", "CEK JRA", "-"

        kat_list.append(kat)
        ret_end_list.append(ret_end)
        disp_list.append(disp)
        bia_list.append(bia)

    df["Kategori"] = kat_list
    df["Akhir Retensi"] = ret_end_list
    df["Status Disposisi"] = disp_list
    df["Target BIA"] = bia_list
    return df


def enrich_kpi(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    statuses = []
    for _, row in df.iterrows():
        akt = float(row["Aktual"])
        tgt = float(row["Target PTBA"])
        if akt >= tgt:
            statuses.append("TERCAPAI")
        elif akt >= tgt - 0.05:
            statuses.append("PERLU PERBAIKAN")
        else:
            statuses.append("KRITIS")
    df["Status Pencapaian"] = statuses
    return df


# ==============================================================================
# ROUND-TRIP EXCEL LOADER (READS ORIGINAL TEMPLATE OR APP-EXPORTED SNAPSHOT!)
# ==============================================================================
def _read_table_sheet(wb, sheet_name: str) -> pd.DataFrame:
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return pd.DataFrame()
    headers = [str(h).strip() if h is not None else f"Col_{i}" for i, h in enumerate(rows[0])]
    data = [r for r in rows[1:] if any(v is not None for v in r)]
    return pd.DataFrame(data, columns=headers)


def load_workbook_data(source) -> dict:
    wb = openpyxl.load_workbook(source, data_only=False)
    names = wb.sheetnames

    # Detect whether this is an App Snapshot Export (flat table sheets) or Original Styled Template
    is_snapshot = "Master_List_Dokumen" in names and "02_Master_List_Dokumen" not in names

    if is_snapshot:
        df_ml = _read_table_sheet(wb, "Master_List_Dokumen")
        if "Tanggal Efektif" in df_ml.columns:
            df_ml["Tanggal Efektif"] = df_ml["Tanggal Efektif"].apply(parse_excel_date)
        df_ext = _read_table_sheet(wb, "Register_Eksternal")
        if "Tanggal Berlaku" in df_ext.columns:
            df_ext["Tanggal Berlaku"] = df_ext["Tanggal Berlaku"].apply(parse_excel_date)
        if "Tanggal Kedaluwarsa" in df_ext.columns:
            df_ext["Tanggal Kedaluwarsa"] = df_ext["Tanggal Kedaluwarsa"].apply(lambda v: parse_excel_date(v) or "Tetap (Pantau)")
        df_jra = _read_table_sheet(wb, "JRA_Record_Filing")
        df_rec = _read_table_sheet(wb, "Register_Record_Terbit") if "Register_Record_Terbit" in names else init_default_records()
        if "Tanggal Terbit / Transaksi" in df_rec.columns:
            df_rec["Tanggal Terbit / Transaksi"] = df_rec["Tanggal Terbit / Transaksi"].apply(parse_excel_date)
        df_auth = _read_table_sheet(wb, "Authority_List")
        df_rbac = _read_table_sheet(wb, "RBAC_Matrix") if "RBAC_Matrix" in names else pd.DataFrame()
        df_wf = _read_table_sheet(wb, "Workflow_SLA") if "Workflow_SLA" in names else pd.DataFrame()
        df_xref = _read_table_sheet(wb, "Cross_Reference_ANRI") if "Cross_Reference_ANRI" in names else pd.DataFrame()
        df_road = _read_table_sheet(wb, "Roadmap_30_60_90")
        df_kpi = _read_table_sheet(wb, "KPI_Dashboard")
        audit_list = _read_table_sheet(wb, "Immutable_Audit_Trail").to_dict("records") if "Immutable_Audit_Trail" in names else init_audit_log()

        # Load static profil from default template if available, else fallback
        profil = {
            "Nama Perusahaan": "PT Bukit Asam (Persero) Tbk — BUMN Sektor Pertambangan Batu Bara & Energi (Holding MIND ID)",
            "Tanggal Presentasi": "17 Desember 2026",
            "Unit Kerja Simulasi": "Operasi Tambang (Hauling/Blasting), HSE, Engineering, Pelabuhan (Kertapati/Teluk Bayur) & CMS",
            "Kerangka Acuan": "ISO 9001:7.5, ISO 30301, ISO 27001, ISPS Code & UU 43/2009 (ANRI)",
            "Permasalahan Utama": "Versi SOP ganda di pos kerja, gambar as-built belum terindeks, rekaman P2H tercecer, izin rawan kedaluwarsa & kontrol akses belum seragam.",
            "Target Strategis": "Zero Uncontrolled Copy, Retrieval >= 97%, One Evidence Multiple Compliance",
            "Ret_Diminta": 1450,
            "Ret_Ditemukan": 1425,
        }
        if "Profil_Metadata" in names:
            df_p = _read_table_sheet(wb, "Profil_Metadata")
            for _, pr in df_p.iterrows():
                profil[str(pr.iloc[0])] = pr.iloc[1]
            profil["Ret_Diminta"] = int(profil.get("Ret_Diminta", 1450))
            profil["Ret_Ditemukan"] = int(profil.get("Ret_Ditemukan", 1425))

        return {
            "profil": profil,
            "ml": df_ml,
            "ext": df_ext,
            "jra": df_jra,
            "rec": df_rec,
            "auth": df_auth,
            "rbac": df_rbac,
            "wf": df_wf,
            "xref": df_xref,
            "road": df_road,
            "kpi": df_kpi,
            "audit_log": audit_list,
        }

    # --- ORIGINAL STYLED TEMPLATE CAPSTONE WORKBOOK ---
    ws1 = wb["01_Dashboard_Profil"]
    profil = {
        "Nama Perusahaan": ws1["B5"].value or "PT Bukit Asam (Persero) Tbk",
        "Tanggal Presentasi": ws1["H5"].value or "17 Desember 2026",
        "Unit Kerja Simulasi": ws1["B6"].value or "Operasi Tambang, HSE, Engineering & Pelabuhan",
        "Kerangka Acuan": ws1["H6"].value or "ISO 9001:7.5, ISO 30301, ISO 27001, ISPS Code & ANRI",
        "Permasalahan Utama": ws1["B7"].value or "",
        "Target Strategis": ws1["H7"].value or "",
        "Ret_Diminta": int(ws1["I16"].value or 1450),
        "Ret_Ditemukan": int(ws1["I17"].value or 1425),
    }

    ws2 = wb["02_Master_List_Dokumen"]
    ml_rows = []
    for r in range(7, ws2.max_row + 1):
        no_val = ws2.cell(r, 1).value
        doc_id = ws2.cell(r, 2).value
        if doc_id is None or (isinstance(no_val, str) and "RINGKASAN" in no_val.upper()):
            break
        ml_rows.append({
            "No": no_val,
            "Doc ID": str(doc_id).strip(),
            "Judul Dokumen": str(ws2.cell(r, 3).value or "").strip(),
            "Hierarki": str(ws2.cell(r, 4).value or "").strip(),
            "Jenis": str(ws2.cell(r, 5).value or "").strip(),
            "Fungsi / Owner": str(ws2.cell(r, 6).value or "").strip(),
            "Revisi": str(ws2.cell(r, 7).value or "").strip(),
            "Tanggal Efektif": parse_excel_date(ws2.cell(r, 8).value),
            "Siklus Review (Thn)": ws2.cell(r, 9).value,
            "Status Dokumen": str(ws2.cell(r, 12).value or "").strip(),
            "Klasifikasi SKKAD / 27001": str(ws2.cell(r, 13).value or "").strip(),
            "Lokasi Resmi (EDMS Path)": str(ws2.cell(r, 14).value or "").strip(),
            "Kontrol Distribusi / Recall": str(ws2.cell(r, 15).value or "").strip(),
        })
    df_ml = pd.DataFrame(ml_rows)

    ws3 = wb["03_Register_Eksternal"]
    ext_rows = []
    for r in range(6, ws3.max_row + 1):
        kode = ws3.cell(r, 2).value
        if kode is None:
            break
        exp_raw = ws3.cell(r, 8).value
        exp_date = parse_excel_date(exp_raw)
        ext_rows.append({
            "No": ws3.cell(r, 1).value,
            "Kode Register": str(kode).strip(),
            "Nama Dokumen Eksternal": str(ws3.cell(r, 3).value or "").strip(),
            "Kategori": str(ws3.cell(r, 4).value or "").strip(),
            "Penerbit / Otoritas": str(ws3.cell(r, 5).value or "").strip(),
            "Edisi / Nomor": str(ws3.cell(r, 6).value or "").strip(),
            "Tanggal Berlaku": parse_excel_date(ws3.cell(r, 7).value),
            "Tanggal Kedaluwarsa": exp_date if exp_date else "Tetap (Pantau)",
            "Owner / PIC": str(ws3.cell(r, 11).value or "").strip(),
            "Lokasi EDMS & Tindak Lanjut": str(ws3.cell(r, 12).value or "").strip(),
        })
    df_ext = pd.DataFrame(ext_rows)

    ws4 = wb["04_JRA_Record_Filing"]
    jra_rows = []
    auth_start = None
    for r in range(6, ws4.max_row + 1):
        c1 = ws4.cell(r, 1).value
        c2 = ws4.cell(r, 2).value
        if isinstance(c1, str) and "AUTHORITY LIST" in c1.upper():
            auth_start = r + 2
            break
        if c2 is None:
            continue
        jra_rows.append({
            "No": c1,
            "Kode Klasifikasi": str(c2).strip(),
            "Jenis Rekaman / Arsip": str(ws4.cell(r, 3).value or "").strip(),
            "Kategori Arsip": str(ws4.cell(r, 4).value or "").strip(),
            "Owner": str(ws4.cell(r, 5).value or "").strip(),
            "Retensi Aktif (Thn)": ws4.cell(r, 6).value,
            "Retensi Inaktif (Thn)": ws4.cell(r, 7).value,
            "Nasib Akhir (JRA)": str(ws4.cell(r, 9).value or "").strip(),
            "Dasar Hukum / Standar": str(ws4.cell(r, 10).value or "").strip(),
            "Status Legal Hold": str(ws4.cell(r, 11).value or "Clear").strip(),
            "Locator Fisik": str(ws4.cell(r, 13).value or "").strip(),
            "Struktur EDMS Digital": str(ws4.cell(r, 14).value or "").strip(),
            "Target BIA (RPO / RTO)": str(ws4.cell(r, 15).value or "").strip(),
        })
    df_jra = pd.DataFrame(jra_rows)

    auth_rows = []
    if auth_start:
        for r in range(auth_start, ws4.max_row + 1):
            pref = ws4.cell(r, 2).value
            if pref is None:
                continue
            auth_rows.append({
                "No": ws4.cell(r, 1).value,
                "Tajuk Baku (Preferred Term)": str(pref).strip(),
                "Alias / Variasi Tidak Baku": str(ws4.cell(r, 4).value or "").strip(),
                "Indeks Subjek": str(ws4.cell(r, 6).value or "").strip(),
                "Indeks Lokasi / Site": str(ws4.cell(r, 8).value or "").strip(),
                "ID Transaksi": str(ws4.cell(r, 10).value or "").strip(),
                "Aturan Cross-Reference": str(ws4.cell(r, 12).value or "").strip(),
            })
    df_auth = pd.DataFrame(auth_rows)

    ws5 = wb["05_RBAC_Workflow_ANRI"]
    rbac_rows = []
    for r in range(6, 13):
        role = ws5.cell(r, 1).value
        if role:
            rbac_rows.append({
                "Peran (Role)": str(role).strip(),
                "Lihat Berlaku": str(ws5.cell(r, 2).value or ""),
                "Lihat Draft/Arsip": str(ws5.cell(r, 3).value or ""),
                "Ubah Draft": str(ws5.cell(r, 4).value or ""),
                "Review": str(ws5.cell(r, 5).value or ""),
                "Approve": str(ws5.cell(r, 6).value or ""),
                "Release/Recall": str(ws5.cell(r, 7).value or ""),
                "Baca Audit Trail": str(ws5.cell(r, 8).value or ""),
                "Hapus/Disposisi": str(ws5.cell(r, 9).value or ""),
                "Kontrol Teknis": str(ws5.cell(r, 10).value or ""),
            })
    df_rbac = pd.DataFrame(rbac_rows)

    wf_rows = []
    for r in range(16, 22):
        gate = ws5.cell(r, 1).value
        if gate:
            wf_rows.append({
                "Gate": str(gate).strip(),
                "Tahapan Workflow": str(ws5.cell(r, 2).value or "").strip(),
                "Pelaksana Utama": str(ws5.cell(r, 3).value or "").strip(),
                "Status Sistem": str(ws5.cell(r, 4).value or "").strip(),
                "SLA (Hari Kerja)": int(ws5.cell(r, 5).value or 0),
                "Eskalasi": str(ws5.cell(r, 6).value or "").strip(),
                "Bukti Audit Trail Wajib": str(ws5.cell(r, 8).value or "").strip(),
            })
    df_wf = pd.DataFrame(wf_rows)

    xref_rows = []
    for r in range(26, ws5.max_row + 1):
        dom = ws5.cell(r, 1).value
        if dom:
            xref_rows.append({
                "Domain": str(dom).strip(),
                "ANRI (UU 43/2009 & PerANRI 6/2021)": str(ws5.cell(r, 2).value or "").strip(),
                "ISO 9001 (Kl. 7.5)": str(ws5.cell(r, 4).value or "").strip(),
                "ISO 30301 & 15489": str(ws5.cell(r, 5).value or "").strip(),
                "ISO/IEC 27001:2022": str(ws5.cell(r, 7).value or "").strip(),
                "Artefak Bukti Tunggal PTBA": str(ws5.cell(r, 9).value or "").strip(),
            })
    df_xref = pd.DataFrame(xref_rows)

    ws6 = wb["06_Roadmap_30_60_90_KPI"]
    road_rows = []
    for r in range(6, 15):
        no_v = ws6.cell(r, 1).value
        if no_v is not None:
            road_rows.append({
                "No": no_v,
                "Fase": str(ws6.cell(r, 2).value or "").strip(),
                "Rentang": str(ws6.cell(r, 3).value or "").strip(),
                "Program Kerja": str(ws6.cell(r, 4).value or "").strip(),
                "Deliverable / Bukti": str(ws6.cell(r, 5).value or "").strip(),
                "PIC Utama": str(ws6.cell(r, 6).value or "").strip(),
                "Target": str(ws6.cell(r, 7).value or "").strip(),
                "Status": str(ws6.cell(r, 8).value or "Planned").strip(),
                "% Selesai": float(ws6.cell(r, 9).value or 0.0) * 100.0,
            })
    df_road = pd.DataFrame(road_rows)

    kpi_rows = []
    for r in range(19, 25):
        no_v = ws6.cell(r, 1).value
        if no_v is not None:
            kpi_rows.append({
                "No": no_v,
                "Indikator Kinerja (KPI)": str(ws6.cell(r, 2).value or "").strip(),
                "Formula / Cara Ukur": str(ws6.cell(r, 3).value or "").strip(),
                "Frekuensi": str(ws6.cell(r, 4).value or "").strip(),
                "Baseline": float(ws6.cell(r, 5).value or 0.0),
                "Target PTBA": float(ws6.cell(r, 6).value or 0.0),
                "Aktual": float(ws6.cell(r, 7).value or 0.0),
                "PIC": str(ws6.cell(r, 9).value or "").strip(),
            })
    df_kpi = pd.DataFrame(kpi_rows)

    df_rec = _read_table_sheet(wb, "07_Register_Record_Terbit") if "07_Register_Record_Terbit" in names else init_default_records()
    if "Tanggal Terbit / Transaksi" in df_rec.columns:
        df_rec["Tanggal Terbit / Transaksi"] = df_rec["Tanggal Terbit / Transaksi"].apply(parse_excel_date)

    return {
        "profil": profil,
        "ml": df_ml,
        "ext": df_ext,
        "jra": df_jra,
        "rec": df_rec,
        "auth": df_auth,
        "rbac": df_rbac,
        "wf": df_wf,
        "xref": df_xref,
        "road": df_road,
        "kpi": df_kpi,
        "audit_log": init_audit_log(),
    }


def init_audit_log() -> list:
    return [
        {
            "Correlation ID": "LOG-2026-0001",
            "Timestamp (WIB)": "2026-11-01 08:00:12",
            "Actor": "Dina Kusuma (Document Controller CMS)",
            "Role": "Document Controller (DC)",
            "Action": "RELEASE",
            "Target Object": "BA-OPS-PR-001 (Rev.02)",
            "Result": "ALLOWED",
            "Detail / Alasan": "Terbit resmi pasca approval GM/KTT; DCR-2026-026 terlampir",
        },
        {
            "Correlation ID": "LOG-2026-0002",
            "Timestamp (WIB)": "2026-11-01 08:00:13",
            "Actor": "EDMS-SYSTEM",
            "Role": "System Automated",
            "Action": "SUPERSEDE",
            "Target Object": "BA-OPS-PR-001 (Rev.01)",
            "Result": "ALLOWED",
            "Detail / Alasan": "Dipindahkan otomatis ke Archive Restricted; disembunyikan dari default view",
        },
        {
            "Correlation ID": "LOG-2026-0003",
            "Timestamp (WIB)": "2026-11-01 10:15:40",
            "Actor": "Supervisor Pos Hauling",
            "Role": "Pengguna / Operator Site",
            "Action": "RECALL_CONFIRM",
            "Target Object": "BA-OPS-PR-001 (Copy-01..05)",
            "Result": "ALLOWED",
            "Detail / Alasan": "Salinan cetak Rev.01 ditarik; paket offline Rev.02 tersinkronisasi",
        },
        {
            "Correlation ID": "LOG-2026-0004",
            "Timestamp (WIB)": "2026-12-14 09:45:18",
            "Actor": "Supervisor OPS TAL",
            "Role": "Pengguna / Operator Site",
            "Action": "RECORD_CAPTURE",
            "Target Object": "BA-OPS-RC-2026-026",
            "Result": "ALLOWED",
            "Detail / Alasan": "Capture P2H HD785-04 + SHA-256: 9F4A2B1C8D7E6012 (terhubung BA-REC-HSE-01)",
        },
        {
            "Correlation ID": "LOG-2026-0005",
            "Timestamp (WIB)": "2026-12-16 14:22:09",
            "Actor": "Legal Counsel PTBA",
            "Role": "Approver (Manajer / GM / KTT / Direksi)",
            "Action": "LEGAL_HOLD_SET",
            "Target Object": "BA-REC-HSE-01 & BA-REC-PRC-01",
            "Result": "ALLOWED",
            "Detail / Alasan": "Blokir disposisi aktif selama investigasi K3 dan sengketa vendor",
        },
    ]


def append_audit(actor: str, role: str, action: str, target: str, result: str, detail: str):
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    corr_id = f"LOG-{datetime.datetime.now().strftime('%Y')}-{str(uuid.uuid4())[:6].upper()}"
    st.session_state.audit_log.insert(
        0,
        {
            "Correlation ID": corr_id,
            "Timestamp (WIB)": now_str,
            "Actor": actor,
            "Role": role,
            "Action": action,
            "Target Object": target,
            "Result": result,
            "Detail / Alasan": detail,
        },
    )


def build_export_excel(data_dict: dict, audit_df: pd.DataFrame) -> bytes:
    """Exports a clean, round-trip re-uploadable Excel workbook containing ALL registers & Audit Trail."""
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        prof_df = pd.DataFrame(list(data_dict["profil"].items()), columns=["Parameter", "Nilai"])
        prof_df.to_excel(writer, sheet_name="Profil_Metadata", index=False)
        data_dict["ml"].to_excel(writer, sheet_name="Master_List_Dokumen", index=False)
        data_dict["ext"].to_excel(writer, sheet_name="Register_Eksternal", index=False)
        data_dict["jra"].to_excel(writer, sheet_name="JRA_Record_Filing", index=False)
        data_dict["rec"].to_excel(writer, sheet_name="Register_Record_Terbit", index=False)
        data_dict["auth"].to_excel(writer, sheet_name="Authority_List", index=False)
        data_dict["rbac"].to_excel(writer, sheet_name="RBAC_Matrix", index=False)
        data_dict["wf"].to_excel(writer, sheet_name="Workflow_SLA", index=False)
        data_dict["xref"].to_excel(writer, sheet_name="Cross_Reference_ANRI", index=False)
        data_dict["road"].to_excel(writer, sheet_name="Roadmap_30_60_90", index=False)
        data_dict["kpi"].to_excel(writer, sheet_name="KPI_Dashboard", index=False)
        audit_df.to_excel(writer, sheet_name="Immutable_Audit_Trail", index=False)
    return out.getvalue()


# ==============================================================================
# SESSION STATE INITIALIZATION
# ==============================================================================
def load_initial_state(excel_source):
    data = load_workbook_data(excel_source)
    audit_init = data.pop("audit_log", init_audit_log())
    st.session_state.data = data
    st.session_state.audit_log = audit_init
    st.session_state.dcr_list = [
        {
            "DCR ID": "BA-DCR-2026-041",
            "Doc ID": "BA-OPS-IK-004",
            "Judul": "Instruksi Kerja Dumping Overburden & Pengendalian Lereng",
            "Alasan": "Penyesuaian kemiringan lereng musim hujan & mitigasi longsor",
            "Jalur": "Normal (13 Hari Kerja)",
            "Gate Saat Ini": 3,
            "Status": "In Review (HSE / ENG)",
            "Pengusul": "Andi Pratama (Process Owner OPS)",
        }
    ]
    st.session_state.loaded_source = str(excel_source)


if "data" not in st.session_state:
    if DEFAULT_EXCEL_PATH.exists():
        load_initial_state(DEFAULT_EXCEL_PATH)
    else:
        st.error(
            f"File `{DEFAULT_EXCEL_PATH.name}` belum ditemukan di folder aplikasi. "
            "Silakan unggah file Excel di sidebar kiri."
        )
        st.stop()


# ==============================================================================
# SIDEBAR: GOVERNANCE CONTROL PANEL (RBAC SIMULATOR & EXCEL LOADER)
# ==============================================================================
with st.sidebar:
    st.markdown("### 🛡️ PTBA EDMS Control Panel v2")
    st.caption("Governance • Traceability • Operational Assurance")

    st.markdown("---")
    st.markdown("#### 👤 Role Switcher (Simulasi RBAC & UAT)")
    active_role = st.selectbox(
        "Pilih Peran Aktif:",
        ROLES,
        index=4,  # Default: Document Controller (DC) agar siap langsung coba tambah dokumen & record!
        help="Ganti peran untuk menguji kontrol RBAC (Tambah Dokumen, Capture Record, Default View, Uji Negatif Release, Legal Hold & Audit Trail).",
    )
    active_user = st.text_input(
        "Nama / User ID Aktif:",
        value=ROLE_DEFAULT_USERS[active_role],
    )

    if active_role == "Pengguna / Operator Site":
        st.info("🔒 **Mode Operator:** Hanya versi *Berlaku* yang tampil. Dapat melakukan *Capture Record* lapangan (P2H/Log), namun diblokir untuk registrasi/rilis dokumen.")
    elif active_role == "Penyusun / Process Owner":
        st.warning("📝 **Mode Penyusun:** Dapat mendaftarkan **Draft Dokumen** & *Capture Record*, namun **diblokir** merilis status `Berlaku` langsung (Uji Negatif UAT).")
    elif active_role == "Document Controller (DC)":
        st.success("✅ **Mode DC:** Berwenang penuh mendaftarkan & menerbitkan **Dokumen Baru**, *Capture Record*, *Recall*, JRA & *Audit Trail*.")
    elif active_role == "MR / Lead Auditor Internal":
        st.info("🔎 **Mode Lead Auditor:** Akses *Read-Only* penuh ke seluruh dokumen, rekaman & *Immutable Audit Trail* (independen, tidak mengubah isi).")
    elif active_role == "Approver (Manajer / GM / KTT / Direksi)":
        st.success("✍️ **Mode Approver:** Berwenang mengesahkan DCR (Gate 5), mengatur JRA & menetapkan/melepas *Legal Hold*.")

    st.markdown("---")
    ref_date = st.date_input(
        "📅 Tanggal Referensi Audit:",
        value=datetime.date(2026, 12, 17),
        help="Digunakan untuk menghitung otomatis sisa hari review dokumen & alert kedaluwarsa izin.",
    )

    st.markdown("---")
    st.markdown("#### 📂 Sinkronisasi Excel (Round-Trip)")
    uploaded_xlsx = st.file_uploader(
        "Unggah Template / Snapshot Excel (.xlsx):",
        type=["xlsx"],
        help="Mendukung file Template Capstone asli MAUPUN file Snapshot hasil unduhan dari Tab 6 (termasuk Dokumen & Record baru!).",
    )
    if uploaded_xlsx is not None:
        if st.button("🔄 Muat Data Excel Unggahan", use_container_width=True):
            load_initial_state(uploaded_xlsx)
            append_audit(active_user, active_role, "EXCEL_SYNC", uploaded_xlsx.name, "ALLOWED", "Reload data & register dari file Excel unggahan")
            st.success("Data berhasil diperbarui dari Excel!")
            st.rerun()

    if st.button("♻️ Reset ke Template Awal", use_container_width=True):
        if DEFAULT_EXCEL_PATH.exists():
            load_initial_state(DEFAULT_EXCEL_PATH)
            st.rerun()

# Enrich dynamic tables based on active reference date
df_ml = enrich_master_list(st.session_state.data["ml"], ref_date)
df_ext = enrich_external_register(st.session_state.data["ext"], ref_date)
df_jra = enrich_jra(st.session_state.data["jra"])
df_rec = enrich_records(st.session_state.data["rec"], df_jra)
df_auth = st.session_state.data["auth"]
df_rbac = st.session_state.data["rbac"]
df_wf = st.session_state.data["wf"]
df_xref = st.session_state.data["xref"]
df_road = st.session_state.data["road"]
df_kpi = enrich_kpi(st.session_state.data["kpi"])
profil = st.session_state.data["profil"]

# ==============================================================================
# TOP CORPORATE BANNER
# ==============================================================================
st.markdown(
    f"""
    <div class="main-banner">
        <h1>🛡️ CORPORATE EDMS & DOCUMENT CONTROL HUB v2 — PT BUKIT ASAM (PERSERO) TBK</h1>
        <p>
            <b>Maintain (Documents) &amp; Retain (Captured Records)</b> &nbsp;|&nbsp;
            ISO 9001:7.5 • ISO 14001/45001/50001 • ISO 30301 • ISO 15489 • ISO/IEC 27001 • ISPS Code • BIA • 4 Pilar ANRI<br/>
            Peran Aktif: <b>{active_role}</b> ({active_user}) &nbsp;|&nbsp; Tanggal Referensi: <b>{ref_date.strftime('%d %b %Y')}</b>
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# NAVIGATION TABS
# ==============================================================================
tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "📊 01. Executive Dashboard",
    "📁 02. Master List & Registrasi Dokumen",
    "🚨 03. Radar Eksternal & Izin",
    "🗄️ 04. Record Baru, JRA & Legal Hold",
    "🔐 05. RBAC, DCR & ANRI-ISO",
    "🗺️ 06. Roadmap 30-60-90 & Export",
])

# ==============================================================================
# TAB 1: EXECUTIVE DASHBOARD & PROFIL
# ==============================================================================
with tab1:
    with st.expander("🏢 Profil Unit Kerja & Permasalahan Utama (Ringkasan Capstone)", expanded=False):
        c_p1, c_p2 = st.columns(2)
        with c_p1:
            st.markdown(f"**Nama Perusahaan:** {profil['Nama Perusahaan']}")
            st.markdown(f"**Unit Kerja Simulasi:** {profil['Unit Kerja Simulasi']}")
            st.markdown(f"**Permasalahan Utama:** {profil['Permasalahan Utama']}")
        with c_p2:
            st.markdown(f"**Tanggal Presentasi:** {profil['Tanggal Presentasi']}")
            st.markdown(f"**Kerangka Acuan:** {profil['Kerangka Acuan']}")
            st.markdown(f"**Target Strategis:** {profil['Target Strategis']}")

    aktif_cnt = int(df_ml["Status Dokumen"].isin(["Berlaku", "Review"]).sum())
    rec_cnt = len(df_rec)
    rec_hold_cnt = int((df_rec["Status Legal Hold"] != "Clear").sum())
    ext_kritis = int(df_ext["Alert Status"].isin(["EXPIRED - BLOKIR", "KRITIS (H-30)", "PERINGATAN (H-90)"]).sum())
    vital_cnt = int((df_jra["Kategori Arsip"] == "Arsip Vital").sum())
    kpi_ok = int((df_kpi["Status Pencapaian"] == "TERCAPAI").sum())

    k1, k2, k3, k4, k5 = st.columns(5)
    cards_ui = [
        (k1, "Dokumen Terkendali Aktif", f"{aktif_cnt} Dokumen", f"Dari {len(df_ml)} total entri Master List"),
        (k2, "Record Terbit (Captured)", f"{rec_cnt} Rekaman", f"{rec_hold_cnt} Record dalam Legal Hold"),
        (k3, "Izin / Eksternal Kritis", f"{ext_kritis} Item", "Status Expired / H-30 / H-90"),
        (k4, "Klasifikasi Arsip Vital", f"{vital_cnt} Jenis Vital", "Backup 3-2-1 BIA & Permanen ANRI"),
        (k5, "KPI Tercapai", f"{kpi_ok} / {len(df_kpi)}", "Target utama Retrieval >= 97%"),
    ]
    for col_obj, lbl, val, sub in cards_ui:
        with col_obj:
            st.markdown(
                f"""
                <div class="kpi-card">
                    <div class="kpi-label">{lbl}</div>
                    <div class="kpi-value">{val}</div>
                    <div class="kpi-sub">{sub}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.markdown("<br/>", unsafe_allow_html=True)

    ch1, ch2 = st.columns(2)
    with ch1:
        st.subheader("Distribusi Master List per Fungsi")
        func_summary = (
            df_ml.groupby("Fungsi / Owner")
            .agg(
                Total=("Doc ID", "count"),
                Berlaku=("Status Dokumen", lambda s: (s == "Berlaku").sum()),
            )
            .reset_index()
        )
        fig1 = go.Figure()
        fig1.add_trace(go.Bar(name="Total Entri", x=func_summary["Fungsi / Owner"], y=func_summary["Total"], marker_color="#1B365D"))
        fig1.add_trace(go.Bar(name="Status Berlaku", x=func_summary["Fungsi / Owner"], y=func_summary["Berlaku"], marker_color="#2C5E7A"))
        fig1.update_layout(barmode="group", height=340, margin=dict(l=10, r=10, t=20, b=10), legend=dict(orientation="h", y=-0.2))
        st.plotly_chart(fig1, use_container_width=True)

    with ch2:
        st.subheader("Pencapaian KPI: Baseline vs Target vs Aktual")
        fig2 = go.Figure()
        short_kpi = df_kpi["Indikator Kinerja (KPI)"].apply(lambda x: x[:30] + "…" if len(x) > 30 else x)
        fig2.add_trace(go.Bar(name="Baseline", y=short_kpi, x=df_kpi["Baseline"] * 100, orientation="h", marker_color="#94A3B8"))
        fig2.add_trace(go.Bar(name="Target PTBA", y=short_kpi, x=df_kpi["Target PTBA"] * 100, orientation="h", marker_color="#1B365D"))
        fig2.add_trace(go.Bar(name="Aktual", y=short_kpi, x=df_kpi["Aktual"] * 100, orientation="h", marker_color="#15803D"))
        fig2.update_layout(barmode="group", height=340, xaxis_title="Persentase (%)", xaxis=dict(range=[0, 108]), margin=dict(l=10, r=10, t=20, b=10), legend=dict(orientation="h", y=-0.22))
        st.plotly_chart(fig2, use_container_width=True)

    st.markdown("---")
    st.subheader("🧮 Kalkulator Interaktif Retrieval Ratio (Simulasi Praktik 4)")
    rc1, rc2, rc3, rc4 = st.columns([1.2, 1.2, 1.0, 1.6])
    with rc1:
        preset = st.radio("Preset Simulasi:", ["PT.AB / PTBA (1.450 / 1.425)", "PS Kapal (2.700 / 2.626)", "Custom Input"], horizontal=False)
    if preset.startswith("PT.AB"):
        def_req, def_fnd = 1450, 1425
    elif preset.startswith("PS"):
        def_req, def_fnd = 2700, 2626
    else:
        def_req, def_fnd = profil["Ret_Diminta"], profil["Ret_Ditemukan"]

    with rc2:
        req_n = st.number_input("Jumlah Arsip Diminta:", min_value=1, value=def_req, step=10)
        fnd_n = st.number_input("Jumlah Arsip Ditemukan:", min_value=0, max_value=int(req_n), value=min(def_fnd, int(req_n)), step=5)
    with rc3:
        tgt_ret = st.number_input("Target Min. (%):", min_value=50.0, max_value=100.0, value=97.0, step=0.5)
        gap_n = req_n - fnd_n
        ratio_pct = (fnd_n / req_n) * 100.0 if req_n > 0 else 0.0
        margin_pct = ratio_pct - tgt_ret
    with rc4:
        st.metric("Retrieval Ratio", f"{ratio_pct:.2f}%", delta=f"{margin_pct:+.2f}% vs Target {tgt_ret:.1f}%")
        if ratio_pct >= tgt_ret:
            st.success(f"✅ MEMENUHI TARGET — Gap absolut: **{gap_n} berkas** (tetap perlu RCA & *out-card* menuju Zero Defect).")
        else:
            st.error(f"❌ DI BAWAH TARGET — Gap absolut: **{gap_n} berkas** (wajib CAPA indeksasi & *Office 5S* segera!).")

# ==============================================================================
# TAB 2: CORPORATE DOCUMENT HUB, MASTER LIST & LIVE REGISTRASI DOKUMEN BARU
# ==============================================================================
with tab2:
    st.subheader("📁 Corporate Document Hub & Master List Terkendali (MAINTAIN)")
    st.caption(
        "Prinsip EDC: Nomor induk stabil (tidak pernah dipakai ulang meski dicabut), revisi dipisah, dan **Default View Operator hanya menampilkan versi Berlaku**."
    )

    # --- NEW FEATURE: LIVE DOCUMENT REGISTRATION FORM ---
    with st.expander("➕ Registrasi Dokumen Terkendali Baru / Revisi Baru ke Master List", expanded=False):
        st.markdown(
            "**Aturan RBAC:** Hanya **Document Controller (DC)** yang berwenang menerbitkan status `Berlaku` / `Review` (dan *auto-supersede* versi lama). "
            "**Penyusun / Process Owner** hanya dapat mendaftarkan status `Draft`. Peran lain akan diblokir otomatis (*Segregation of Duties*)."
        )

        # Auto-ID Helper outside form so it updates dynamically
        h1, h2, h3 = st.columns([1, 1, 2])
        with h1:
            reg_fungsi = st.selectbox("Fungsi / Owner:", FUNGSI_LIST, key="reg_doc_func")
        with h2:
            reg_jenis = st.selectbox("Jenis Kode:", JENIS_LIST, index=1, key="reg_doc_jenis")
        suggested_id = suggest_next_doc_id(st.session_state.data["ml"], reg_fungsi, reg_jenis)
        with h3:
            st.info(f"💡 Saran Nomor Unik Otomatis Berikutnya: **`{suggested_id}`** (atau ketik Doc ID lama jika ingin menerbitkan **revisi baru**).")

        with st.form("form_add_document", clear_on_submit=True):
            fc1, fc2, fc3 = st.columns([1.2, 2.2, 1.0])
            with fc1:
                in_doc_id = st.text_input("Doc ID (Stabil)*:", value=suggested_id)
                in_hier = st.selectbox("Hierarki (L1–L4):", HIERARKI_LIST, index=1)
                in_rev = st.text_input("Nomor Revisi*:", value="Rev.00")
            with fc2:
                in_judul = st.text_input("Judul Dokumen*:", placeholder="Contoh: Prosedur Pengelolaan Limbah B3 Area Tambang")
                in_path = st.text_input(
                    "Lokasi Resmi (EDMS Path)*:",
                    value=f"/BA/{reg_fungsi}/{reg_jenis}/Controlled",
                )
                in_dist = st.text_input(
                    "Kontrol Distribusi / Catatan Recall:",
                    value="Portal SSO + Tautan QR; Wajib Acknowledgement unit terkait",
                )
            with fc3:
                in_eff = st.date_input("Tanggal Efektif:", value=ref_date)
                in_cyc = st.number_input("Siklus Review (Thn):", min_value=1, max_value=5, value=1)
                in_status = st.selectbox("Status Dokumen:", STATUS_DOC_LIST, index=0)
                in_skkad = st.selectbox("Klasifikasi SKKAD / 27001:", SKKAD_LIST, index=1)

            auto_supersede = st.checkbox(
                "🔄 Jika Doc ID sudah ada dengan status 'Berlaku', otomatis ubah versi lama menjadi 'Superseded' (Obsolete) & catat Recall",
                value=True,
            )
            submit_doc = st.form_submit_button("✅ Simpan & Daftarkan Dokumen ke Master List", use_container_width=True)

            if submit_doc:
                doc_id_clean = in_doc_id.strip().upper()
                judul_clean = in_judul.strip()
                rev_clean = in_rev.strip()

                # 1. Validasi RBAC
                if active_role not in ("Document Controller (DC)", "Penyusun / Process Owner"):
                    append_audit(active_user, active_role, "DOC_REGISTER_BLOCKED", doc_id_clean or "(kosong)", "DENIED", f"Peran {active_role} tidak berwenang menambah Master List")
                    st.error(f"🚫 ACCESS DENIED! Peran **{active_role}** tidak berwenang mendaftarkan dokumen baru (hanya **Document Controller** atau **Penyusun** untuk Draft). Dicatat di Audit Trail!")
                elif active_role == "Penyusun / Process Owner" and in_status != "Draft":
                    append_audit(active_user, active_role, "DOC_RELEASE_BYPASS", f"{doc_id_clean} ({rev_clean})", "DENIED", f"Penyusun mencoba mendaftarkan langsung sebagai '{in_status}' tanpa DC/Approval")
                    st.error(f"🚫 ACCESS DENIED (Uji Negatif RBAC)! **Penyusun / Process Owner** hanya boleh mendaftarkan status **`Draft`**, bukan `{in_status}`. Penerbitan resmi wajib lewat **Document Controller (DC)**!")
                elif not doc_id_clean or not judul_clean or not rev_clean:
                    st.warning("⚠️ Doc ID, Judul Dokumen, dan Nomor Revisi wajib diisi.")
                else:
                    cur_ml = st.session_state.data["ml"]
                    # 2. Cek larangan pakai ulang nomor yang sudah Dicabut
                    dicabut_ids = set(cur_ml[cur_ml["Status Dokumen"] == "Dicabut"]["Doc ID"].astype(str).str.upper())
                    dup_pair = cur_ml[(cur_ml["Doc ID"].astype(str).str.upper() == doc_id_clean) & (cur_ml["Revisi"].astype(str).str.upper() == rev_clean.upper())]

                    if doc_id_clean in dicabut_ids:
                        append_audit(active_user, active_role, "DOC_ID_REUSE_BLOCKED", doc_id_clean, "DENIED", "Pelanggaran prinsip ISO 9001:7.5 — nomor dokumen Dicabut tidak boleh dipakai ulang")
                        st.error(f"🚫 NOMOR DITOLAK! Doc ID **`{doc_id_clean}`** pernah berstatus **`Dicabut`**. Sesuai kaidah Document Control, nomor lama tidak boleh dipakai ulang!")
                    elif len(dup_pair) > 0:
                        st.error(f"🚫 DUPLIKASI! Kombinasi **`{doc_id_clean}` ({rev_clean})** sudah ada di Master List. Naikkan nomor revisinya (misal `Rev.01` / `Rev.02`).")
                    else:
                        superseded_note = ""
                        if auto_supersede and in_status == "Berlaku":
                            old_mask = (cur_ml["Doc ID"].astype(str).str.upper() == doc_id_clean) & (cur_ml["Status Dokumen"] == "Berlaku")
                            if old_mask.any():
                                old_revs = cur_ml.loc[old_mask, "Revisi"].tolist()
                                cur_ml.loc[old_mask, "Status Dokumen"] = "Superseded"
                                cur_ml.loc[old_mask, "Lokasi Resmi (EDMS Path)"] = cur_ml.loc[old_mask, "Lokasi Resmi (EDMS Path)"].str.replace("/Controlled", "/Archive", regex=False)
                                cur_ml.loc[old_mask, "Kontrol Distribusi / Recall"] = f"Status OBSOLETE; digantikan oleh {rev_clean} ({ref_date.strftime('%d-%b-%Y')})"
                                append_audit("EDMS-SYSTEM", "System Automated", "AUTO_SUPERSEDE", f"{doc_id_clean} ({', '.join(old_revs)})", "ALLOWED", f"Otomatis dipindah ke Archive karena terbit {rev_clean}")
                                superseded_note = f" Versi lama ({', '.join(old_revs)}) otomatis diubah menjadi **Superseded (Archive)**."

                        new_no = int(pd.to_numeric(cur_ml["No"], errors="coerce").max() or 0) + 1
                        new_row = pd.DataFrame([{
                            "No": new_no,
                            "Doc ID": doc_id_clean,
                            "Judul Dokumen": judul_clean,
                            "Hierarki": in_hier,
                            "Jenis": reg_jenis,
                            "Fungsi / Owner": reg_fungsi,
                            "Revisi": rev_clean,
                            "Tanggal Efektif": in_eff,
                            "Siklus Review (Thn)": int(in_cyc),
                            "Status Dokumen": in_status,
                            "Klasifikasi SKKAD / 27001": in_skkad,
                            "Lokasi Resmi (EDMS Path)": in_path.strip(),
                            "Kontrol Distribusi / Recall": in_dist.strip(),
                        }])
                        st.session_state.data["ml"] = pd.concat([cur_ml, new_row], ignore_index=True)
                        append_audit(active_user, active_role, "DOC_REGISTER", f"{doc_id_clean} ({rev_clean})", "ALLOWED", f"Dokumen baru '{judul_clean}' status {in_status} ({in_skkad})")
                        st.success(f"✅ Dokumen **`{doc_id_clean}` ({rev_clean})** berhasil didaftarkan ke Master List!{superseded_note}")
                        st.rerun()

    # RBAC-enforced filtering
    is_operator = active_role == "Pengguna / Operator Site"
    f1, f2, f3, f4 = st.columns([2, 1, 1, 1.3])
    with f1:
        q_ml = st.text_input("🔍 Cari Doc ID / Judul / Path:", placeholder="Misal: Hauling, ISPS, P2H, BA-OPS...")
    with f2:
        sel_func = st.multiselect("Fungsi:", sorted(df_ml["Fungsi / Owner"].unique().tolist()))
    with f3:
        sel_hier = st.multiselect("Hierarki:", sorted(df_ml["Hierarki"].unique().tolist()))
    with f4:
        if is_operator:
            st.info("🔒 Filter Status terkunci: **Berlaku saja** (RBAC Operator)")
            show_obsolete = False
        else:
            show_obsolete = st.toggle("Tampilkan Arsip (Superseded / Dicabut)", value=True)

    df_view = df_ml.copy()
    if is_operator:
        df_view = df_view[df_view["Status Dokumen"] == "Berlaku"]
    elif not show_obsolete:
        df_view = df_view[df_view["Status Dokumen"].isin(["Berlaku", "Review", "Draft"])]

    if q_ml:
        mask = (
            df_view["Doc ID"].str.contains(q_ml, case=False, na=False)
            | df_view["Judul Dokumen"].str.contains(q_ml, case=False, na=False)
            | df_view["Lokasi Resmi (EDMS Path)"].str.contains(q_ml, case=False, na=False)
        )
        df_view = df_view[mask]
    if sel_func:
        df_view = df_view[df_view["Fungsi / Owner"].isin(sel_func)]
    if sel_hier:
        df_view = df_view[df_view["Hierarki"].isin(sel_hier)]

    def style_ml_status(val):
        if val == "Berlaku":
            return "background-color: #DCFCE7; color: #166534; font-weight: bold;"
        if val == "Review":
            return "background-color: #FEF3C7; color: #92400E; font-weight: bold;"
        if val == "Draft":
            return "background-color: #DBEAFE; color: #1E40AF; font-weight: bold;"
        if val == "Superseded":
            return "background-color: #E2E8F0; color: #475569; font-weight: bold;"
        if val == "Dicabut":
            return "background-color: #FEE2E2; color: #991B1B; font-weight: bold;"
        return ""

    display_cols_ml = [
        "Doc ID", "Judul Dokumen", "Hierarki", "Fungsi / Owner", "Revisi",
        "Tanggal Efektif", "Next Review Date", "Sisa Hari Review",
        "Status Dokumen", "Klasifikasi SKKAD / 27001", "Lokasi Resmi (EDMS Path)"
    ]
    st.dataframe(
        df_view[display_cols_ml].style.map(style_ml_status, subset=["Status Dokumen"]),
        use_container_width=True,
        hide_index=True,
    )

    st.markdown("---")
    st.subheader("🔎 Pratinjau Terkendali, Watermark Dinamis & Uji RBAC (UAT Praktik 7)")
    if len(df_view) > 0:
        doc_options = [f"{r['Doc ID']} | {r['Revisi']} — {r['Judul Dokumen']}" for _, r in df_view.iterrows()]
        chosen_label = st.selectbox("Pilih Dokumen untuk Pratinjau / Simulasi Kontrol:", doc_options)
        chosen_idx = doc_options.index(chosen_label)
        doc_row = df_view.iloc[chosen_idx]

        p_left, p_right = st.columns([1.4, 1.0])
        with p_left:
            now_stamp = datetime.datetime.now().strftime("%d-%b-%Y %H:%M:%S WIB")
            klas = doc_row["Klasifikasi SKKAD / 27001"]
            st.markdown(
                f"""
                <div class="watermark-box">
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                        <span style="font-weight:800; color:#1B365D; font-size:1.05rem;">{doc_row['Doc ID']} ({doc_row['Revisi']})</span>
                        <span class="badge-ok">{doc_row['Status Dokumen']} | {klas}</span>
                    </div>
                    <h4 style="margin:0.4rem 0 0.2rem 0; color:#0F172A;">{doc_row['Judul Dokumen']}</h4>
                    <p style="font-size:0.86rem; color:#475569; margin:0;">
                        <b>Owner:</b> {doc_row['Fungsi / Owner']} &nbsp;|&nbsp;
                        <b>EDMS Path:</b> <code>{doc_row['Lokasi Resmi (EDMS Path)']}</code><br/>
                        <b>Kontrol Distribusi / Recall:</b> {doc_row['Kontrol Distribusi / Recall']}
                    </p>
                    <div class="watermark-stamp">
                        CONTROLLED VIEW ONLY • UNCONTROLLED WHEN PRINTED<br/>
                        <span style="font-size:0.85rem;">USER: {active_user.upper()} | ROLE: {active_role.upper()} | {now_stamp}</span>
                    </div>
                    <p style="font-size:0.82rem; color:#64748B; margin:0;">
                        *Catatan Keamanan ISO/IEC 27001: Watermark dinamis menelusuri asal salinan, namun tidak mencegah pemotretan layar; tetap dilindungi kebijakan NDA & sanksi internal.
                    </p>
                </div>
                """,
                unsafe_allow_html=True,
            )

        with p_right:
            st.markdown("##### 🧪 Aksi Simulasi UAT (Positif & Negatif)")
            b1, b2 = st.columns(2)
            with b1:
                if st.button("📥 Coba Unduh / Cetak", use_container_width=True):
                    if "Sangat Rahasia" in klas and active_role not in ("Document Controller (DC)", "Approver (Manajer / GM / KTT / Direksi)"):
                        append_audit(active_user, active_role, "DOWNLOAD_PRINT", f"{doc_row['Doc ID']} ({doc_row['Revisi']})", "DENIED", f"Diblokir SKKAD ({klas}) — Need-to-Know / ISPS Code")
                        st.error(f"🚫 ACCESS DENIED! Dokumen berklasifikasi **{klas}** tidak boleh diunduh/dicetak oleh peran **{active_role}**. Percobaan dicatat di Audit Trail!")
                    else:
                        append_audit(active_user, active_role, "DOWNLOAD_WATERMARK", f"{doc_row['Doc ID']} ({doc_row['Revisi']})", "ALLOWED", "Salinan ber-watermark UNCONTROLLED WHEN PRINTED")
                        st.success("✅ Salinan ber-watermark diizinkan dan dicatat di Audit Trail.")

            with b2:
                if st.button("🚀 Coba Release Revisi", use_container_width=True):
                    if active_role == "Document Controller (DC)":
                        append_audit(active_user, active_role, "RELEASE_SIMULATION", f"{doc_row['Doc ID']} ({doc_row['Revisi']})", "ALLOWED", "DC mengeksekusi rilis resmi & notifikasi distribusi")
                        st.success("✅ RELEASE DIIZINKAN (Peran DC terverifikasi). Log tercatat di Audit Trail!")
                    else:
                        append_audit(active_user, active_role, "RELEASE_BYPASS_ATTEMPT", f"{doc_row['Doc ID']} ({doc_row['Revisi']})", "DENIED", f"Uji Negatif UAT: Peran {active_role} dilarang melakukan release langsung!")
                        st.error(f"🚫 ACCESS DENIED (Uji Negatif UAT Lolos)! Peran **{active_role}** tidak boleh menerbitkan dokumen langsung (hanya **Document Controller** pasca Approval). Tercatat di Audit Trail!")

            if st.button("📦 Generate Paket Offline Terotorisasi (Site/Pelabuhan)", use_container_width=True):
                if active_role in ("Document Controller (DC)", "IT System Administrator"):
                    copy_id = f"OFF-{doc_row['Fungsi / Owner']}-{str(uuid.uuid4())[:4].upper()}"
                    exp_off = (ref_date + datetime.timedelta(days=7)).strftime("%d-%b-%Y")
                    append_audit(active_user, active_role, "OFFLINE_PACK_ISSUE", f"{doc_row['Doc ID']} ({copy_id})", "ALLOWED", f"Masa berlaku paket offline s.d. {exp_off}; wajib rekonsiliasi saat online")
                    st.success(f"📦 Paket Offline **{copy_id}** diterbitkan! Berlaku s.d. **{exp_off}** (wajib rekonsiliasi & *recall* saat koneksi pulih).")
                else:
                    append_audit(active_user, active_role, "OFFLINE_PACK_ATTEMPT", doc_row["Doc ID"], "DENIED", f"Peran {active_role} tidak berwenang menerbitkan paket offline resmi")
                    st.warning("🚫 Hanya **Document Controller** / **IT Admin** yang berwenang menerbitkan paket *offline* terotorisasi ber-Copy ID.")

# ==============================================================================
# TAB 3: RADAR IZIN & DOKUMEN EKSTERNAL
# ==============================================================================
with tab3:
    st.subheader("🚨 Radar Dokumen Eksternal, Perizinan ESDM, Sertifikasi & Regulasi")
    st.caption("Pengendalian ISO 9001:7.5.3.2 dengan notifikasi otomatis bertingkat: **H-180 (Persiapan) → H-90 (Peringatan) → H-30 (Kritis) → EXPIRED (Blokir Operasi)**.")

    cnt_exp = int((df_ext["Alert Status"] == "EXPIRED - BLOKIR").sum())
    cnt_h30 = int((df_ext["Alert Status"] == "KRITIS (H-30)").sum())
    cnt_h90 = int((df_ext["Alert Status"] == "PERINGATAN (H-90)").sum())
    cnt_h180 = int((df_ext["Alert Status"] == "PERSIAPAN (H-180)").sum())
    cnt_ok = int(df_ext["Alert Status"].isin(["AMAN", "Aktif (Pantau)"]).sum())

    e1, e2, e3, e4, e5 = st.columns(5)
    e1.metric("🔴 EXPIRED - BLOKIR", cnt_exp)
    e2.metric("🟠 KRITIS (H-30)", cnt_h30)
    e3.metric("🟡 PERINGATAN (H-90)", cnt_h90)
    e4.metric("🔵 PERSIAPAN (H-180)", cnt_h180)
    e5.metric("🟢 AMAN / PANTAU", cnt_ok)

    def style_ext_alert(val):
        if val in ("EXPIRED - BLOKIR", "KRITIS (H-30)"):
            return "background-color: #FEE2E2; color: #991B1B; font-weight: bold;"
        if val == "PERINGATAN (H-90)":
            return "background-color: #FEF3C7; color: #92400E; font-weight: bold;"
        if val == "PERSIAPAN (H-180)":
            return "background-color: #DBEAFE; color: #1E40AF; font-weight: bold;"
        return "background-color: #DCFCE7; color: #166534; font-weight: bold;"

    st.dataframe(
        df_ext.style.map(style_ext_alert, subset=["Alert Status"]),
        use_container_width=True,
        hide_index=True,
    )

    exp_plot = df_ext[df_ext["Sisa Hari Berlaku"].notna()].copy()
    exp_plot["Sisa Hari Berlaku"] = exp_plot["Sisa Hari Berlaku"].astype(int)
    exp_near = exp_plot[exp_plot["Sisa Hari Berlaku"] <= 400].sort_values("Sisa Hari Berlaku")
    if len(exp_near) > 0:
        color_map = {
            "EXPIRED - BLOKIR": "#B91C1C",
            "KRITIS (H-30)": "#DC2626",
            "PERINGATAN (H-90)": "#D97706",
            "PERSIAPAN (H-180)": "#2563EB",
            "AMAN": "#15803D",
        }
        fig_ext = px.bar(
            exp_near,
            x="Sisa Hari Berlaku",
            y="Nama Dokumen Eksternal",
            color="Alert Status",
            color_discrete_map=color_map,
            orientation="h",
            title="Sisa Masa Berlaku Izin & Sertifikat Prioritas (<= 400 Hari)",
            height=330,
        )
        fig_ext.add_vline(x=0, line_dash="solid", line_color="#991B1B")
        fig_ext.add_vline(x=30, line_dash="dash", line_color="#DC2626")
        fig_ext.add_vline(x=90, line_dash="dot", line_color="#D97706")
        fig_ext.update_layout(margin=dict(l=10, r=10, t=40, b=10))
        st.plotly_chart(fig_ext, use_container_width=True)

    if st.button("📧 Kirim Notifikasi Eskalasi Izin Kritis / Expired ke Owner & Legal"):
        targets = df_ext[df_ext["Alert Status"].isin(["EXPIRED - BLOKIR", "KRITIS (H-30)", "PERINGATAN (H-90)"])]["Kode Register"].tolist()
        append_audit(active_user, active_role, "ALERT_DISPATCH", ", ".join(targets), "ALLOWED", "Pengingat otomatis H-90/H-30/Expired dikirim ke Owner & Legal")
        st.success(f"📨 Notifikasi eskalasi berhasil dikirim untuk **{len(targets)} item** ({', '.join(targets)}) dan dicatat di Audit Trail!")

# ==============================================================================
# TAB 4: CAPTURED RECORDS REGISTER (RECORD BARU), JRA, LEGAL HOLD & AUTHORITY
# ==============================================================================
with tab4:
    st.subheader("🗄️ Register Rekaman Terbit (RETAIN), Jadwal Retensi Arsip (JRA) & Legal Hold")
    st.caption(
        "Dikotomi ISO 9001:7.5 & ISO 15489: **Rekaman (Record)** adalah bukti kegiatan yang telah terbit — **immutable** (tidak boleh ditimpa), "
        "mewarisi retensi dari **JRA**, dilindungi **SHA-256 Hash**, dan tunduk pada **Legal Hold**."
    )

    sub_rec, sub_jra, sub_auth = st.tabs([
        "📑 Register Record Terbit & Capture Baru",
        "⚖️ Jadwal Retensi Arsip (JRA) & Legal Hold",
        "📚 Authority List & Cross-Reference",
    ])

    def style_hold(val):
        if val != "Clear":
            return "background-color: #FEE2E2; color: #991B1B; font-weight: bold;"
        return "background-color: #DCFCE7; color: #166534; font-weight: bold;"

    def style_vital(val):
        if val == "Arsip Vital":
            return "background-color: #FEF3C7; color: #92400E; font-weight: bold;"
        return ""

    # --------------------------------------------------------------------------
    # SUB-TAB 4A: CAPTURED RECORDS REGISTER + FORM CAPTURE RECORD BARU
    # --------------------------------------------------------------------------
    with sub_rec:
        with st.expander("➕ Capture / Registrasi Record Baru (Bukti Kegiatan yang Baru Terbit)", expanded=True):
            st.markdown(
                "**Kontrol Integritas (ISO 15489 & PerANRI 6/2021):** Setiap record baru wajib ditautkan ke **Kode Klasifikasi JRA** agar masa retensi & target BIA "
                "terhitung otomatis. Unggah bukti file (opsional) untuk menghasilkan **SHA-256 Integrity Hash** secara otomatis."
            )

            rh1, rh2, rh3 = st.columns([1, 1.8, 1.6])
            with rh1:
                rec_func = st.selectbox("Fungsi Pencipta Record:", FUNGSI_LIST, key="rec_cap_func")
            jra_choices = [f"{r['Kode Klasifikasi']} — {r['Jenis Rekaman / Arsip'][:45]}" for _, r in df_jra.iterrows()]
            with rh2:
                rec_jra_pick = st.selectbox("Tautkan ke Klasifikasi JRA*:", jra_choices, key="rec_cap_jra")
                rec_jra_code = rec_jra_pick.split(" — ")[0].strip()
            sugg_rec_id = suggest_next_record_id(st.session_state.data["rec"], rec_func, ref_date.year)
            with rh3:
                st.info(f"💡 Saran Record ID Otomatis: **`{sugg_rec_id}`** (otomatis mewarisi retensi `{rec_jra_code}`).")

            with st.form("form_capture_record", clear_on_submit=True):
                rc_c1, rc_c2, rc_c3 = st.columns([1.2, 1.8, 1.2])
                with rc_c1:
                    in_rec_id = st.text_input("Record ID (Unik)*:", value=sugg_rec_id)
                    in_rec_date = st.date_input("Tanggal Terbit / Transaksi*:", value=ref_date)
                    in_rec_site = st.text_input("Site / Lokasi*:", value="Tanjung Enim (TAL)")
                    in_rec_tx = st.text_input("ID Transaksi / Aset / PO / WO:", placeholder="Misal: WO-2026-089 / HD785-08")
                with rc_c2:
                    in_rec_title = st.text_input("Judul / Perihal Rekaman*:", placeholder="Contoh: Checklist P2H Dump Truck HD785-08 Shift 1")
                    doc_ref_opts = ["(Tanpa Blank Form / Eksternal)"] + [f"{r['Doc ID']} ({r['Revisi']})" for _, r in df_ml[df_ml["Status Dokumen"] == "Berlaku"].iterrows()]
                    in_rec_docref = st.selectbox("Dokumen / Blank Form Acuan:", doc_ref_opts)
                    in_rec_loc = st.text_input("Locator Fisik (Gedung-Rak-Boks):", value=f"GD-{rec_func}-R01-B05")
                    in_rec_path = st.text_input("EDMS Path Penyimpanan:", value=f"/BA/{rec_func}/Records/{ref_date.year}/{ref_date.month:02d}")
                with rc_c3:
                    in_rec_media = st.selectbox("Media Rekaman:", ["Digital (Born-Digital PDF/A)", "Hybrid (Form Cetak + Scan PDF/A)", "Digital (e-Sign UU ITE)", "Fisik (Kertas Asli)"])
                    in_rec_hold = st.selectbox("Status Legal Hold Awal:", HOLD_LIST, index=0)
                    in_rec_file = st.file_uploader("Lampiran Bukti (Opsional — untuk SHA-256 Hash):", type=["pdf", "png", "jpg", "xlsx", "docx", "csv"])
                    st.caption("Jika tanpa lampiran, sistem membangkitkan hash dari metadata + timestamp.")

                confirm_immutable = st.checkbox(
                    "🔒 Saya menyatakan rekaman ini autentik, lengkap, dan terkunci sebagai bukti resmi (Immutable — koreksi hanya lewat record suplemen terlacak).",
                    value=True,
                )
                submit_rec = st.form_submit_button("✅ Capture & Kunci Record Baru ke Register", use_container_width=True)

                if submit_rec:
                    rid_clean = in_rec_id.strip().upper()
                    rtitle_clean = in_rec_title.strip()

                    if active_role == "MR / Lead Auditor Internal":
                        append_audit(active_user, active_role, "RECORD_CAPTURE_BLOCKED", rid_clean or "(kosong)", "DENIED", "Auditor Internal bersifat independen (Read-Only) dan tidak boleh menginput rekaman operasional")
                        st.error("🚫 ACCESS DENIED! Peran **MR / Lead Auditor Internal** bersifat independen (*Read-Only*) dan tidak boleh meng-capture rekaman operasional. Ganti peran ke **Operator / Penyusun / DC** di sidebar!")
                    elif not confirm_immutable:
                        st.warning("⚠️ Centang pernyataan autentisitas & *immutable* terlebih dahulu sebelum mengunci rekaman.")
                    elif not rid_clean or not rtitle_clean:
                        st.warning("⚠️ Record ID dan Judul / Perihal Rekaman wajib diisi.")
                    else:
                        cur_rec = st.session_state.data["rec"]
                        if rid_clean in set(cur_rec["Record ID"].astype(str).str.upper()):
                            st.error(f"🚫 DUPLIKASI! Record ID **`{rid_clean}`** sudah terdaftar dan tidak boleh ditimpa (ISO 15489 Integrity).")
                        else:
                            if in_rec_file is not None:
                                hash_val = compute_sha256_short(in_rec_file.getvalue())
                                file_note = f"File: {in_rec_file.name}"
                            else:
                                meta_seed = f"{rid_clean}|{rtitle_clean}|{in_rec_date}|{active_user}|{datetime.datetime.now().isoformat()}".encode("utf-8")
                                hash_val = compute_sha256_short(meta_seed)
                                file_note = "Metadata-Hash"

                            new_rno = int(pd.to_numeric(cur_rec["No"], errors="coerce").max() or 0) + 1
                            new_rec_df = pd.DataFrame([{
                                "No": new_rno,
                                "Record ID": rid_clean,
                                "Judul / Perihal Rekaman": rtitle_clean,
                                "Kode Klasifikasi JRA": rec_jra_code,
                                "Doc Acuan (Blank Form)": in_rec_docref,
                                "Fungsi / Owner": rec_func,
                                "Tanggal Terbit / Transaksi": in_rec_date,
                                "Site / Lokasi": in_rec_site.strip(),
                                "ID Transaksi / Aset": in_rec_tx.strip() or "-",
                                "Media": in_rec_media,
                                "Locator Fisik": in_rec_loc.strip(),
                                "EDMS Path": in_rec_path.strip(),
                                "Status Legal Hold": in_rec_hold,
                                "Hash Integritas (SHA-256)": hash_val,
                                "Captured By": active_user,
                            }])
                            st.session_state.data["rec"] = pd.concat([cur_rec, new_rec_df], ignore_index=True)
                            append_audit(active_user, active_role, "RECORD_CAPTURE", rid_clean, "ALLOWED", f"Capture '{rtitle_clean}' | JRA: {rec_jra_code} | SHA-256: {hash_val} ({file_note})")
                            st.success(f"✅ Record **`{rid_clean}`** berhasil di-capture dan dikunci! **SHA-256 Hash:** `{hash_val}` — otomatis terhubung ke JRA `{rec_jra_code}`.")
                            st.rerun()

        # Search & Display Captured Records Table
        rf1, rf2 = st.columns([2, 1])
        with rf1:
            q_rec = st.text_input("🔍 Cari Record ID / Judul / ID Transaksi / Hash:", placeholder="Misal: P2H, BAST, ISPS, WO-2026...")
        with rf2:
            sel_rec_func = st.multiselect("Filter Fungsi Record:", sorted(df_rec["Fungsi / Owner"].unique().tolist()))

        df_rec_view = df_rec.copy()
        if q_rec:
            rmask = (
                df_rec_view["Record ID"].str.contains(q_rec, case=False, na=False)
                | df_rec_view["Judul / Perihal Rekaman"].str.contains(q_rec, case=False, na=False)
                | df_rec_view["ID Transaksi / Aset"].str.contains(q_rec, case=False, na=False)
                | df_rec_view["Hash Integritas (SHA-256)"].str.contains(q_rec, case=False, na=False)
            )
            df_rec_view = df_rec_view[rmask]
        if sel_rec_func:
            df_rec_view = df_rec_view[df_rec_view["Fungsi / Owner"].isin(sel_rec_func)]

        rec_disp_cols = [
            "Record ID", "Judul / Perihal Rekaman", "Kode Klasifikasi JRA", "Kategori",
            "Fungsi / Owner", "Tanggal Terbit / Transaksi", "Akhir Retensi",
            "Status Legal Hold", "Status Disposisi", "ID Transaksi / Aset",
            "Locator Fisik", "Hash Integritas (SHA-256)", "Captured By"
        ]
        st.dataframe(
            df_rec_view[rec_disp_cols].style.map(style_hold, subset=["Status Legal Hold"]).map(style_vital, subset=["Kategori"]),
            use_container_width=True,
            hide_index=True,
        )

    # --------------------------------------------------------------------------
    # SUB-TAB 4B: JRA TABLE, LEGAL HOLD SIMULATOR & TAMBAH KLASIFIKASI JRA BARU
    # --------------------------------------------------------------------------
    with sub_jra:
        with st.expander("➕ Tambah Aturan Klasifikasi JRA Baru (Khusus DC / Approver)", expanded=False):
            with st.form("form_add_jra", clear_on_submit=True):
                jc1, jc2, jc3 = st.columns(3)
                with jc1:
                    j_kode = st.text_input("Kode Klasifikasi JRA*:", placeholder="Misal: BA-REC-ENV-01")
                    j_jenis = st.text_input("Jenis Rekaman / Arsip*:", placeholder="Misal: Laporan Pemantauan Kualitas Air & Emisi")
                    j_kat = st.selectbox("Kategori Arsip:", ["Dinamis", "Arsip Vital"])
                with jc2:
                    j_owner = st.text_input("Owner / Unit Pengolah:", value="HSE / Env")
                    j_akt = st.number_input("Retensi Aktif (Thn, 0 jika Permanen/Vital):", min_value=0, max_value=50, value=2)
                    j_inakt = st.number_input("Retensi Inaktif (Thn):", min_value=0, max_value=50, value=8)
                with jc3:
                    j_nasib = st.selectbox("Nasib Akhir (JRA):", ["Musnah", "Dinilai Kembali", "Permanen"])
                    j_hukum = st.text_input("Dasar Hukum / Standar:", value="KLHK / ISO 14001:2015 & UU 43/2009")
                    j_bia = st.text_input("Target BIA (RPO / RTO):", value="RPO 24j / RTO 48j")
                sub_jra_btn = st.form_submit_button("✅ Simpan Klasifikasi JRA Baru", use_container_width=True)
                if sub_jra_btn:
                    if active_role not in ("Document Controller (DC)", "Approver (Manajer / GM / KTT / Direksi)"):
                        append_audit(active_user, active_role, "JRA_ADD_BLOCKED", j_kode or "(kosong)", "DENIED", f"Peran {active_role} tidak berwenang menambah aturan JRA")
                        st.error("🚫 Hanya **Document Controller (DC)** atau **Approver/Legal** yang berwenang menambah aturan JRA!")
                    elif not j_kode.strip() or not j_jenis.strip():
                        st.warning("⚠️ Kode Klasifikasi dan Jenis Rekaman wajib diisi.")
                    else:
                        cur_jra = st.session_state.data["jra"]
                        new_jno = int(pd.to_numeric(cur_jra["No"], errors="coerce").max() or 0) + 1
                        new_jra_row = pd.DataFrame([{
                            "No": new_jno,
                            "Kode Klasifikasi": j_kode.strip().upper(),
                            "Jenis Rekaman / Arsip": j_jenis.strip(),
                            "Kategori Arsip": j_kat,
                            "Owner": j_owner.strip(),
                            "Retensi Aktif (Thn)": "Selama Berlaku" if j_kat == "Arsip Vital" and j_akt == 0 else int(j_akt),
                            "Retensi Inaktif (Thn)": int(j_inakt),
                            "Nasib Akhir (JRA)": j_nasib,
                            "Dasar Hukum / Standar": j_hukum.strip(),
                            "Status Legal Hold": "Clear",
                            "Locator Fisik": f"GD-{j_owner.split('/')[0].strip().upper()}-R01",
                            "Struktur EDMS Digital": f"/BA/{j_owner.split('/')[0].strip().upper()}/Records/{ref_date.year}",
                            "Target BIA (RPO / RTO)": j_bia.strip(),
                        }])
                        st.session_state.data["jra"] = pd.concat([cur_jra, new_jra_row], ignore_index=True)
                        append_audit(active_user, active_role, "JRA_ADD", j_kode.strip().upper(), "ALLOWED", f"Aturan JRA baru '{j_jenis.strip()}' ({j_nasib})")
                        st.success(f"✅ Klasifikasi JRA **`{j_kode.strip().upper()}`** berhasil ditambahkan dan siap dipakai di form Capture Record!")
                        st.rerun()

        st.dataframe(
            df_jra.style.map(style_hold, subset=["Status Legal Hold"]).map(style_vital, subset=["Kategori Arsip"]),
            use_container_width=True,
            hide_index=True,
        )

        st.markdown("---")
        st.markdown("##### ⚖️ Simulator Kontrol Legal Hold & Uji Pemusnahan (Praktik 8)")
        rec_labels = [f"{r['Kode Klasifikasi']} — {r['Jenis Rekaman / Arsip']}" for _, r in df_jra.iterrows()]
        sel_rec_lbl = st.selectbox("Pilih Klasifikasi JRA untuk Uji Hold / Disposisi:", rec_labels)
        rec_idx = rec_labels.index(sel_rec_lbl)
        rec_row = df_jra.iloc[rec_idx]

        cur_hold = rec_row["Status Legal Hold"] if rec_row["Status Legal Hold"] in HOLD_LIST else "Clear"
        lh1, lh2, lh3 = st.columns([1.4, 1.0, 1.0])
        with lh1:
            new_hold = st.selectbox("Ubah Status Legal Hold:", HOLD_LIST, index=HOLD_LIST.index(cur_hold))
        with lh2:
            st.markdown("<br/>", unsafe_allow_html=True)
            if st.button("🔒 Simpan Status Legal Hold", use_container_width=True):
                if active_role in ("Approver (Manajer / GM / KTT / Direksi)", "Document Controller (DC)", "MR / Lead Auditor Internal"):
                    st.session_state.data["jra"].at[rec_idx, "Status Legal Hold"] = new_hold
                    append_audit(active_user, active_role, "LEGAL_HOLD_UPDATE", rec_row["Kode Klasifikasi"], "ALLOWED", f"Status diubah dari {cur_hold} menjadi {new_hold}")
                    st.success(f"Status Legal Hold `{rec_row['Kode Klasifikasi']}` diperbarui ke **{new_hold}**!")
                    st.rerun()
                else:
                    append_audit(active_user, active_role, "LEGAL_HOLD_ATTEMPT", rec_row["Kode Klasifikasi"], "DENIED", f"Peran {active_role} tidak berwenang mengubah Legal Hold")
                    st.error("🚫 Hanya **Approver/Legal**, **DC**, atau **MR** yang berwenang mengubah status Legal Hold!")
        with lh3:
            st.markdown("<br/>", unsafe_allow_html=True)
            if st.button("🔥 Uji Eksekusi Pemusnahan", use_container_width=True):
                if rec_row["Status Legal Hold"] != "Clear":
                    append_audit(active_user, active_role, "DISPOSAL_BLOCKED", rec_row["Kode Klasifikasi"], "DENIED", f"Diblokir otomatis: {rec_row['Status Legal Hold']} aktif!")
                    st.error(f"🚫 PEMUSNAHAN DIBLOKIR OTOMATIS! `{rec_row['Kode Klasifikasi']}` dalam **{rec_row['Status Legal Hold']}**. Legal Hold mengesampingkan JRA!")
                elif rec_row["Nasib Akhir (JRA)"] == "Permanen":
                    append_audit(active_user, active_role, "DISPOSAL_BLOCKED", rec_row["Kode Klasifikasi"], "DENIED", "Diblokir otomatis: Arsip Vital / Nasib Akhir Permanen (UU 43/2009)")
                    st.error(f"🚫 PEMUSNAHAN DIBLOKIR! `{rec_row['Kode Klasifikasi']}` adalah **Arsip Permanen / Vital** (wajib simpan / serah ANRI).")
                elif active_role != "Document Controller (DC)":
                    append_audit(active_user, active_role, "DISPOSAL_ATTEMPT", rec_row["Kode Klasifikasi"], "DENIED", f"Peran {active_role} tidak berwenang mengeksekusi disposisi")
                    st.warning("🚫 Eksekusi disposisi hanya dapat dijalankan oleh **Document Controller** setelah persetujuan Owner & Legal.")
                else:
                    append_audit(active_user, active_role, "DISPOSAL_PROPOSED", rec_row["Kode Klasifikasi"], "ALLOWED", "Lolos cek Legal Hold; masuk Daftar Usul Musnah + BA Pemusnahan")
                    st.success("✅ Lolos verifikasi *Legal Hold* & JRA! Siap diproses ke **Daftar Usul Musnah + Persetujuan Legal + Berita Acara Pemusnahan**.")

    # --------------------------------------------------------------------------
    # SUB-TAB 4C: AUTHORITY LIST & CROSS-REFERENCE
    # --------------------------------------------------------------------------
    with sub_auth:
        st.markdown("##### 📚 Pencarian Authority List & Cross-Reference (Praktik 5)")
        q_auth = st.text_input("Ketik nama alias/vendor/lokasi (mis. *Vendor Aruna*, *Kertapati*, *BSI*):")
        if q_auth:
            m_auth = df_auth[
                df_auth["Tajuk Baku (Preferred Term)"].str.contains(q_auth, case=False, na=False)
                | df_auth["Alias / Variasi Tidak Baku"].str.contains(q_auth, case=False, na=False)
                | df_auth["Indeks Lokasi / Site"].str.contains(q_auth, case=False, na=False)
            ]
            if len(m_auth) > 0:
                for _, ar in m_auth.iterrows():
                    st.success(
                        f"**Tajuk Baku:** `{ar['Tajuk Baku (Preferred Term)']}`  \n"
                        f"**Cross-Reference:** {ar['Aturan Cross-Reference']}  \n"
                        f"**Subjek:** {ar['Indeks Subjek']} | **Lokasi:** {ar['Indeks Lokasi / Site']} | **ID:** `{ar['ID Transaksi']}`"
                    )
            else:
                st.warning("Tidak ditemukan di Authority List. Pastikan istilah didaftarkan ke DC sebelum membuat folder baru.")
        st.dataframe(df_auth, use_container_width=True, hide_index=True)

# ==============================================================================
# TAB 5: RBAC, WORKFLOW DCR, CROSS-REFERENCE ANRI-ISO & IMMUTABLE AUDIT TRAIL
# ==============================================================================
with tab5:
    st.subheader("🔄 Simulator Electronic DCR Workflow (6 Gate Paralel)")
    dcr_col1, dcr_col2 = st.columns([1.3, 1.0])

    with dcr_col1:
        df_dcr = pd.DataFrame(st.session_state.dcr_list)
        st.dataframe(df_dcr, use_container_width=True, hide_index=True)

        if len(st.session_state.dcr_list) > 0:
            sel_dcr_id = st.selectbox("Pilih DCR untuk Eksekusi Gate Berikutnya:", [d["DCR ID"] for d in st.session_state.dcr_list])
            dcr_obj = next(d for d in st.session_state.dcr_list if d["DCR ID"] == sel_dcr_id)
            cur_g = dcr_obj["Gate Saat Ini"]
            gate_roles = {
                1: ("Document Controller (DC)", "Validated (Format & Metadata OK)"),
                2: ("Reviewer Lintas Fungsi (HSE/Legal/QC)", "In Review (Paralel Selesai)"),
                3: ("Penyusun / Process Owner", "Ready to Approve (Konsolidasi Final)"),
                4: ("Approver (Manajer / GM / KTT / Direksi)", "Approved (e-Sign UU ITE)"),
                5: ("Document Controller (DC)", "Released / Efektif + Recall Aktif"),
            }
            if cur_g < 6:
                req_role, next_st = gate_roles[cur_g]
                if st.button(f"▶️ Lanjutkan {sel_dcr_id} ke Gate {cur_g + 1} (Butuh: {req_role})"):
                    if active_role == req_role:
                        dcr_obj["Gate Saat Ini"] = cur_g + 1
                        dcr_obj["Status"] = next_st
                        append_audit(active_user, active_role, f"DCR_GATE_{cur_g + 1}", sel_dcr_id, "ALLOWED", f"Status naik ke: {next_st}")
                        st.success(f"✅ {sel_dcr_id} berhasil naik ke **Gate {cur_g + 1}: {next_st}**!")
                        st.rerun()
                    else:
                        append_audit(active_user, active_role, f"DCR_GATE_{cur_g + 1}_BLOCKED", sel_dcr_id, "DENIED", f"Membutuhkan peran {req_role}, bukan {active_role}")
                        st.error(f"🚫 ACCESS DENIED! Gate {cur_g + 1} hanya dapat dieksekusi oleh **{req_role}** (peran Anda saat ini: **{active_role}**).")
            else:
                st.success(f"🎉 {sel_dcr_id} telah mencapai **Gate 6 (Released / Efektif)**!")

    with dcr_col2:
        with st.form("new_dcr_form"):
            st.markdown("##### ➕ Ajukan Document Change Request (DCR Baru)")
            n_doc = st.selectbox("Pilih Dokumen:", df_ml["Doc ID"].unique().tolist())
            n_reason = st.text_input("Alasan Perubahan / Analisis Dampak K3:", value="Pembaruan rute hauling & mitigasi risiko K3")
            n_track = st.radio("Jalur Workflow:", ["Normal (13 Hari Kerja)", "Emergency Fast-Track K3 (<= 24 Jam)"], horizontal=True)
            submitted = st.form_submit_button("Kirim DCR (Gate 1)")
            if submitted:
                new_id = f"BA-DCR-2026-{len(st.session_state.dcr_list) + 42:03d}"
                judul_match = df_ml[df_ml["Doc ID"] == n_doc]["Judul Dokumen"].iloc[0]
                st.session_state.dcr_list.insert(
                    0,
                    {
                        "DCR ID": new_id,
                        "Doc ID": n_doc,
                        "Judul": judul_match,
                        "Alasan": n_reason,
                        "Jalur": n_track,
                        "Gate Saat Ini": 1,
                        "Status": "Draft (v0.1)",
                        "Pengusul": active_user,
                    },
                )
                append_audit(active_user, active_role, "DCR_SUBMIT", f"{new_id} ({n_doc})", "ALLOWED", f"{n_track} — {n_reason}")
                st.success(f"✅ {new_id} berhasil diajukan ke Gate 1!")
                st.rerun()

    st.markdown("---")
    c_m1, c_m2 = st.columns(2)
    with c_m1:
        st.subheader("🔐 Matriks RBAC & SKKAD (ISO 27001 + ANRI Pilar 4)")
        st.dataframe(df_rbac, use_container_width=True, hide_index=True)
    with c_m2:
        st.subheader("⏱️ Standar Gate & SLA Workflow DCR")
        st.dataframe(df_wf, use_container_width=True, hide_index=True)

    st.markdown("---")
    st.subheader("🌐 Cross-Reference Terpadu: ANRI × ISO 9001:7.5 × ISO 30301 × ISO/IEC 27001")
    st.dataframe(df_xref, use_container_width=True, hide_index=True)

    st.markdown("---")
    st.subheader("📜 Immutable Audit Trail Log (Real-Time Tamper-Evident)")
    audit_df = pd.DataFrame(st.session_state.audit_log)
    if active_role in ("MR / Lead Auditor Internal", "Document Controller (DC)", "IT System Administrator", "Approver (Manajer / GM / KTT / Direksi)"):
        def style_res(val):
            return "background-color: #FEE2E2; color: #991B1B; font-weight: bold;" if val == "DENIED" else "background-color: #DCFCE7; color: #166534; font-weight: bold;"
        st.dataframe(audit_df.style.map(style_res, subset=["Result"]), use_container_width=True, hide_index=True)
    else:
        st.warning(f"🔒 Akses penuh *Immutable Audit Trail* dibatasi untuk **MR / Lead Auditor**, **DC**, **Approver**, & **IT Admin** (ISO/IEC 27001 A.8.15). Peran **{active_role}** hanya melihat aktivitas milik sendiri.")
        own_log = audit_df[audit_df["Actor"] == active_user]
        st.dataframe(own_log, use_container_width=True, hide_index=True)

# ==============================================================================
# TAB 6: ROADMAP 30-60-90 HARI, KPI & ROUND-TRIP EXPORT CENTER
# ==============================================================================
with tab6:
    st.subheader("🗺️ Roadmap Implementasi 30–60–90 Hari (Assess → Pilot → Scale)")
    avg_prog = float(df_road["% Selesai"].mean())
    st.progress(min(max(avg_prog / 100.0, 0.0), 1.0), text=f"Progres Implementasi Keseluruhan: {avg_prog:.1f}%")

    edited_road = st.data_editor(
        df_road,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Status": st.column_config.SelectboxColumn("Status", options=["Planned", "On Progress", "Completed", "Delayed"], required=True),
            "% Selesai": st.column_config.ProgressColumn("% Selesai", min_value=0, max_value=100, format="%.0f%%"),
        },
        disabled=["No", "Fase", "Rentang", "Program Kerja", "Deliverable / Bukti", "PIC Utama", "Target"],
        key="road_editor",
    )
    if not edited_road.equals(df_road):
        st.session_state.data["road"] = edited_road
        st.rerun()

    st.markdown("---")
    st.subheader("🎯 Monitoring KPI Pengendalian Dokumen & Kearsipan")
    kpi_disp = df_kpi.copy()
    kpi_disp["Baseline (%)"] = (kpi_disp["Baseline"] * 100).round(1)
    kpi_disp["Target (%)"] = (kpi_disp["Target PTBA"] * 100).round(1)
    kpi_disp["Aktual (%)"] = (kpi_disp["Aktual"] * 100).round(1)

    def style_kpi_st(val):
        if val == "TERCAPAI":
            return "background-color: #DCFCE7; color: #166534; font-weight: bold;"
        if val == "PERLU PERBAIKAN":
            return "background-color: #FEF3C7; color: #92400E; font-weight: bold;"
        return "background-color: #FEE2E2; color: #991B1B; font-weight: bold;"

    st.dataframe(
        kpi_disp[["No", "Indikator Kinerja (KPI)", "Formula / Cara Ukur", "Frekuensi", "Baseline (%)", "Target (%)", "Aktual (%)", "Status Pencapaian", "PIC"]].style.map(style_kpi_st, subset=["Status Pencapaian"]),
        use_container_width=True,
        hide_index=True,
    )

    st.markdown("---")
    st.subheader("📤 Export Center (Round-Trip Excel & Audit Trail)")
    st.info(
        "💡 **Tip Penyimpanan Permanen:** File Excel hasil unduhan di bawah sudah mencakup seluruh **Dokumen Baru**, **Record Terbit Baru**, "
        "**JRA**, & **Audit Trail**, serta **100% kompatibel** untuk diunggah kembali lewat Sidebar atau di-commit ke GitHub!"
    )
    ex1, ex2 = st.columns(2)
    audit_df_all = pd.DataFrame(st.session_state.audit_log)

    with ex1:
        export_dict = {
            "profil": profil,
            "ml": df_ml,
            "ext": df_ext,
            "jra": df_jra,
            "rec": df_rec,
            "auth": df_auth,
            "rbac": df_rbac,
            "wf": df_wf,
            "xref": df_xref,
            "road": edited_road,
            "kpi": df_kpi,
        }
        xlsx_bytes = build_export_excel(export_dict, audit_df_all)
        st.download_button(
            label="📥 Unduh Snapshot Lengkap EDMS (Dokumen + Record + Audit Trail) (.xlsx)",
            data=xlsx_bytes,
            file_name=f"Snapshot_EDMS_PTBA_{ref_date.strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    with ex2:
        csv_bytes = audit_df_all.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            label="📥 Unduh Immutable Audit Trail Log (.csv)",
            data=csv_bytes,
            file_name=f"Audit_Trail_EDMS_PTBA_{ref_date.strftime('%Y%m%d')}.csv",
            mime="text/csv",
            use_container_width=True,
        )
