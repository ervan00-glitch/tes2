# Sistem Akuntansi Otomatis (Audit-Ready) — Blueprint Excel + Semi-ERP

> Blueprint lengkap untuk membangun **Sistem Akuntansi Otomatis** berbasis Microsoft Excel
> dengan UI/UX profesional, **minim input manual**, **audit-ready** (PSAK / IFRS-style),
> dan opsi upgrade ke **Semi-ERP** menggunakan Power Query + Data Model + DAX.

Repositori ini **bukan** file `.xlsx` jadi — melainkan **paket dokumentasi teknis lengkap**
(blueprint, formula per-cell, mockup visual, dan kode VBA siap-import) yang dapat
Anda rakit menjadi satu workbook Excel dalam < 2 jam.

---

## Daftar Isi (Build Order)

Ikuti urutan dokumen berikut. Setiap dokumen dapat berdiri sendiri tetapi saling melengkapi.

| # | Dokumen | Isi Singkat |
|---|---------|-------------|
| 00 | [README.md](./README.md) | Indeks ini |
| 01 | [docs/01_UI_UX_DESIGN_SYSTEM.md](./docs/01_UI_UX_DESIGN_SYSTEM.md) | Palet warna, tipografi, ikon, mockup ASCII per sheet |
| 02 | [docs/02_CHART_OF_ACCOUNTS.md](./docs/02_CHART_OF_ACCOUNTS.md) | COA 4-level audit-ready + mapping ke Neraca/LR/AK |
| 03 | [docs/03_SHEET_STRUCTURE.md](./docs/03_SHEET_STRUCTURE.md) | Definisi kolom & named-range setiap sheet |
| 04 | [docs/04_FORMULA_TEMPLATE.md](./docs/04_FORMULA_TEMPLATE.md) | Formula **per-cell** lengkap (siap copy-paste) |
| 05 | [docs/05_CALK_AUTOMATION.md](./docs/05_CALK_AUTOMATION.md) | Catatan Atas Laporan Keuangan otomatis + cross-ref |
| 06 | [docs/06_PERIOD_AUTOMATION.md](./docs/06_PERIOD_AUTOMATION.md) | Tutup buku bulanan, roll-forward, comparative |
| 07 | [docs/07_DASHBOARD_KPI.md](./docs/07_DASHBOARD_KPI.md) | Dashboard interaktif (chart, slicer, sparkline, gauge) |
| 08 | [docs/08_VBA_AUTOMATION.md](./docs/08_VBA_AUTOMATION.md) | Penjelasan modul VBA + cara import |
| 09 | [docs/09_SEMI_ERP_POWERQUERY.md](./docs/09_SEMI_ERP_POWERQUERY.md) | Arsitektur Semi-ERP (Power Query + Data Model + DAX) |

### Kode siap-pakai
- [vba/Module_Navigation.bas](./vba/Module_Navigation.bas) — Navigasi antar sheet
- [vba/Module_Validation.bas](./vba/Module_Validation.bas) — Validasi balance jurnal
- [vba/Module_AutoPosting.bas](./vba/Module_AutoPosting.bas) — Posting otomatis & closing
- [vba/Module_AuditLog.bas](./vba/Module_AuditLog.bas) — Audit trail (siapa, kapan)
- [vba/ThisWorkbook.cls](./vba/ThisWorkbook.cls) — Event-level (Open/BeforeSave)
- [vba/Sheet_JurnalUmum.cls](./vba/Sheet_JurnalUmum.cls) — Event sheet jurnal

---

## Arsitektur Workbook (10 Sheet)

```
┌───────────────────────────────────────────────────────────┐
│  0_DASHBOARD   ← entry point user (KPI, chart, navigasi)  │
├───────────────────────────────────────────────────────────┤
│  1_COA         ← master Chart of Accounts                 │
│  2_JURNAL      ← satu-satunya tempat input transaksi      │
│  3_BUKU_BESAR  ← tampilan filter per akun (otomatis)      │
│  4_NERACA_SLD  ← trial balance (SUMIFS dari Jurnal)       │
│  5_LABA_RUGI   ← format audited                           │
│  6_NERACA      ← format audited bersanding                │
│  7_ARUS_KAS    ← metode tidak langsung                    │
│  8_CALK        ← catatan atas laporan keuangan otomatis   │
│  9_AUDIT_LOG   ← log perubahan (di-write oleh VBA)        │
│ 10_PARAM       ← parameter (periode, entitas, mata uang)  │
└───────────────────────────────────────────────────────────┘
```

**Aliran data** (single source of truth):

```
COA + JURNAL  ──►  NERACA_SALDO  ──►  LABA_RUGI ─┐
                          │                      ├─►  CALK ─►  DASHBOARD
                          └─────►  NERACA ───────┤
                                    │            │
                                    └─►  ARUS_KAS┘
```

> **Aturan emas**: Hanya sheet `JURNAL` dan `COA` yang menerima input manual.
> Semua sheet lain **read-only** dan berisi formula / Power Query.

---

## Quick Start

1. Buat workbook baru di Excel (Microsoft 365 / 2021 disarankan agar `XLOOKUP`, `FILTER`, `LET` tersedia).
2. Buat 11 sheet dengan nama persis seperti tabel di atas (prefix angka penting untuk urutan tab).
3. Ikuti **Dokumen 01** untuk styling dasar (warna, font, freeze panes, hide gridlines).
4. Ikuti **Dokumen 02** untuk import COA — lalu buat **Excel Table** bernama `tblCOA`.
5. Ikuti **Dokumen 03** untuk membuat tabel `tblJurnal` di sheet Jurnal.
6. Ikuti **Dokumen 04** — copy-paste formula per cell.
7. Buka VBA editor (`Alt+F11`) → File → Import File → import semua `.bas` dan `.cls` dari folder `vba/`.
8. Save sebagai `.xlsm` (macro-enabled).
9. (Opsional) Untuk versi Semi-ERP: ikuti **Dokumen 09**.

---

## Standar Audit yang Diadopsi

- **PSAK / IFRS** — penyajian laporan keuangan (struktur Neraca, Laba Rugi, Arus Kas, CALK).
- **ISA 230** — dokumentasi audit (audit log, reference number per transaksi).
- **COSO Internal Control** — segregation of duties (kolom *Prepared By* / *Reviewed By* / *Approved By*).
- **Trial Balance check** — total Debit = total Kredit, dan total Aset = Liabilitas + Ekuitas.

---

## Versi & Roadmap

- **v1.0** — Workbook formula-only (tanpa VBA). Cocok untuk UMKM.
- **v1.5** — + VBA (navigasi, validasi, auto-posting, audit log). Cocok untuk koperasi / firma kecil.
- **v2.0 (Semi-ERP)** — + Power Query (multi-source) + Data Model (DAX) + multi-entitas + multi-currency.

---

## Lisensi

Bebas digunakan untuk keperluan internal perusahaan, edukasi, dan jasa konsultan.
Atribusi disarankan namun tidak wajib.
