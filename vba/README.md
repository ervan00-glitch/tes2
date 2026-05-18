# VBA Source Files

Berkas siap-import untuk Sistem Akuntansi Otomatis. Detail konsep tiap modul
ada di [`docs/08_VBA_AUTOMATION.md`](../docs/08_VBA_AUTOMATION.md).

## Daftar File

| File | Tipe | Lokasi VBE Project |
|---|---|---|
| `Module_Navigation.bas` | Standard Module | `Modules` |
| `Module_Validation.bas` | Standard Module | `Modules` |
| `Module_AutoPosting.bas` | Standard Module | `Modules` |
| `Module_AuditLog.bas` | Standard Module | `Modules` |
| `Module_PeriodMgmt.bas` | Standard Module | `Modules` |
| `ThisWorkbook.cls` | Workbook event class | object `ThisWorkbook` |
| `Sheet_JurnalUmum.cls` | Worksheet event class | object sheet `2_JURNAL_UMUM` |
| `Sheet_Dashboard.cls` | Worksheet event class | object sheet `0_DASHBOARD` |

## Cara Import

### A. Import Modul Standar (`*.bas`)

1. Buka workbook `.xlsm`. Tekan `Alt + F11` untuk membuka VBA Editor.
2. Di Project Explorer (kiri), klik kanan project workbook → `Import File...`.
3. Pilih `Module_Navigation.bas` → OK. Modul akan muncul di folder `Modules`.
4. Ulangi untuk file `.bas` lainnya.

### B. Pasang Class Event (`*.cls`)

File `.cls` di folder ini berisi event-handler yang harus **menempel** ke object
`ThisWorkbook` atau sheet tertentu (bukan menjadi class baru). Cara amannya:

1. Buka `ThisWorkbook.cls` di text editor → salin isinya **mulai dari** baris
   `Option Explicit` ke bawah (abaikan header `VERSION 1.0 CLASS … VB_Exposed`).
2. Di VBA Editor, double-click object **`ThisWorkbook`** di Project Explorer.
3. Paste isi tadi ke jendela code yang terbuka.
4. Untuk `Sheet_JurnalUmum.cls`: double-click sheet **`2_JURNAL_UMUM`** di
   Project Explorer (nama-nya akan terlihat seperti `Sheet2 (2_JURNAL_UMUM)`).
   Paste kontennya di sana.
5. Sama untuk `Sheet_Dashboard.cls` → paste ke object sheet `0_DASHBOARD`.

> Alternatif: gunakan `File > Import File...` → pilih `.cls`. Excel akan
> menambahkan class baru bernama `Sheet_JurnalUmum`. Pindahkan kodenya manual
> ke object sheet sesuai panduan di atas, lalu hapus class hasil import.

### C. Dependency Check

Beberapa modul memanggil prosedur dari modul lain:

- `Module_Navigation` → `Module_AuditLog.LogAudit`
- `Module_AutoPosting` → `Module_AuditLog.LogAudit`
- `Module_PeriodMgmt` → `Module_Validation.IsJurnalBalanced`, `Module_AuditLog.LogAudit`
- `ThisWorkbook` → `Module_Validation.PreSaveCheck`, `Module_AuditLog.LogAudit`
- `Sheet_JurnalUmum` → `Module_AuditLog.LogAudit`

Pastikan **semua** `.bas` di-import sebelum mengaktifkan event class.

### D. Reference Library

Modul ini membutuhkan reference berikut (biasanya sudah ada by default):

- `Visual Basic For Applications`
- `Microsoft Excel ##.# Object Library`
- `OLE Automation`
- `Microsoft Office ##.# Object Library`
- `Microsoft Scripting Runtime` (untuk `Scripting.Dictionary` di `Sheet_JurnalUmum`)

Untuk mengaktifkan: `Tools > References...` → centang `Microsoft Scripting Runtime`.
(Atau gunakan late-binding `CreateObject("Scripting.Dictionary")` — sudah dipakai
di code, jadi biasanya tidak perlu reference manual.)

### E. Persyaratan Sheet & Named Range

Sebelum macro berjalan tanpa error, pastikan:

1. Sheet berikut sudah ada dengan **nama persis**:
   - `0_DASHBOARD`, `1_COA`, `2_JURNAL_UMUM`, `3_BUKU_BESAR`,
     `4_NERACA_SALDO`, `5_LABA_RUGI`, `6_NERACA`, `7_ARUS_KAS`,
     `8_CALK`, `9_AUDIT_LOG`, `10_PARAM`.
2. Excel Tables sudah dibuat:
   - `tblCOA` (di sheet `1_COA`)
   - `tblJurnal` (di sheet `2_JURNAL_UMUM`)
   - `tblAuditLog` (di sheet `9_AUDIT_LOG`)
   - `tblTemplate` (di sheet `_TEMPLATE_JURNAL`, opsional — hanya untuk auto-posting)
3. Named range global sudah dibuat:
   - `nrEntitas`, `nrPeriodeAwal`, `nrPeriodeAkhir`,
     `nrPembAwal`, `nrPembAkhir`, `nrTarifPajak`, `nrLastClosed`.
4. Kolom-kolom yang dirujuk oleh code (mis. `tblJurnal.NoBukti`, `tblCOA.IsHeader`)
   harus ada — lihat dok 03 §3 dan §2.

### F. Save sebagai .xlsm

`File > Save As` → tipe **Excel Macro-Enabled Workbook (.xlsm)**.

Saat dibuka berikutnya, Excel akan menampilkan bar kuning *Security Warning* —
klik **Enable Content** untuk mengaktifkan macro.

### G. (Opsional) Self-sign Macro

Agar tidak perlu klik *Enable Content* setiap kali:

1. Buka **SelfCert.exe** (terinstall bersama Office).
2. Buat sertifikat dengan nama Anda.
3. Di VBA Editor: `Tools > Digital Signature` → pilih sertifikat → OK → save.
4. `File > Options > Trust Center > Trust Center Settings > Trusted Publishers`.

---

Untuk pertanyaan & troubleshooting, lihat
[docs/08_VBA_AUTOMATION.md](../docs/08_VBA_AUTOMATION.md) §10-12.
