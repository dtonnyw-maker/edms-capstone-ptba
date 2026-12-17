# Corporate EDMS & Document Control Hub v2 — PT Bukit Asam Tbk

Pembaruan v2 menambahkan fitur **Live Input langsung dari aplikasi**:
1. **Tab 2 — Registrasi Dokumen Terkendali Baru / Revisi Baru** (auto-saran nomor unik, blokir pakai ulang ID `Dicabut`, *auto-supersede* versi lama, kontrol RBAC DC vs Penyusun).
2. **Tab 4 — Capture Record / Rekaman Terbit Baru** (auto-ID `BA-[FUNGSI]-RC-[TAHUN]-[URUT]`, tautan otomatis ke JRA untuk retensi & target BIA, lampiran opsional dengan **SHA-256 Integrity Hash**, terkunci *immutable*, dan blokir peran Auditor Internal).
3. **Tab 4 — Tambah Klasifikasi JRA Baru** (khusus DC / Approver).
4. **Tab 6 & Sidebar — Round-Trip Export & Upload Excel** (hasil unduhan Excel memuat seluruh dokumen & record baru dan bisa langsung diunggah balik ke aplikasi atau ke GitHub).
