# Corporate EDMS & Document Control Hub — PT Bukit Asam Tbk (Streamlit Prototype)

Aplikasi purwarupa **Electronic Document Management System (EDMS)** & **Governance Dashboard** berbasis Python (Streamlit) yang membaca langsung data dari `Template_Capstone_Document_Control_Filing_PTBA.xlsx`.

## Fitur Utama
1. **Executive Dashboard & Profil**: 5 KPI Cards otomatis, 2 grafik interaktif (Plotly), serta Kalkulator *Retrieval Ratio* (simulasi Praktik 4).
2. **Corporate Document Hub & Master List**: *Default View* khusus versi **Berlaku** untuk peran Operator, pratinjau dokumen dengan **Watermark Dinamis** (`UNCONTROLLED WHEN PRINTED`), serta tombol **Uji Negatif UAT** (blokir *release* oleh Penyusun & blokir unduh dokumen Sangat Rahasia ISPS Code).
3. **Radar Izin & Dokumen Eksternal**: Peringatan otomatis **H-180, H-90, H-30, EXPIRED - BLOKIR** (IUP, RKAB, SoCPF ISPS Code, AMDAL, Kalibrasi, IUJP).
4. **JRA, Legal Hold & Filing Hybrid**: Simulator *toggle* **Legal Hold** yang langsung memblokir pemusnahan (*Obsolete ≠ Musnah*) + pencarian *Authority List & Cross-Reference*.
5. **RBAC, Electronic DCR Workflow & Immutable Audit Trail**: Simulasi 6 Gate Workflow DCR lintas peran + *Cross-Reference* **4 Pilar ANRI × ISO 9001:7.5 × ISO 30301 × ISO/IEC 27001** + Log Audit *real-time*.
6. **Roadmap 30–60–90 Hari & Export Center**: Progres implementasi interaktif serta ekspor *snapshot* Excel & *Audit Trail* CSV.

## Cara Menjalankan di Laptop (1 Menit)
1. Ekstrak seluruh isi file ZIP ke dalam satu folder.
2. Buka Terminal / Command Prompt di folder tersebut, lalu jalankan:
   ```bash
   pip install -r requirements.txt
   streamlit run app_edms_ptba.py
   ```
3. Browser akan otomatis terbuka di `http://localhost:8501`.

## Cara Deploy Gratis ke Streamlit Community Cloud (Untuk Demo dari HP/Browser Mana Saja)
1. Unggah `app_edms_ptba.py`, `requirements.txt`, dan `Template_Capstone_Document_Control_Filing_PTBA.xlsx` ke repository GitHub.
2. Buka [share.streamlit.io](https://share.streamlit.io), pilih repository tersebut dan set main file path ke `app_edms_ptba.py`.
3. Klik **Deploy** — aplikasi siap dibuka lewat link publik dalam ~2 menit!
