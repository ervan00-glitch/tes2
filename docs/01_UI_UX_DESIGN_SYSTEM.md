# 01 — UI/UX Design System & Mockup Visual per Sheet

> Tujuan: workbook terlihat **seperti aplikasi**, bukan spreadsheet biasa.
> Prinsip: *Less is more*, *Consistency*, *Cognitive ease*, *Audit clarity*.

---

## 1. Design Tokens

### 1.1 Palet Warna (Hex)

| Token | Hex | Penggunaan |
|---|---|---|
| `--navy-900` | `#0E2A47` | Header utama / sidebar dashboard |
| `--navy-700` | `#1F4E79` | Header tabel, judul sheet |
| `--navy-100` | `#D9E2EC` | Highlight baris aktif, tab grup |
| `--gray-900` | `#2B2B2B` | Body text |
| `--gray-500` | `#7A8A99` | Sub-label, helper text |
| `--gray-200` | `#F2F4F7` | Baris zebra, baris total |
| `--gray-100` | `#FAFBFC` | Background sheet |
| `--white`    | `#FFFFFF` | Area input |
| `--green-600`| `#2E7D32` | Status BALANCE / positif |
| `--red-600`  | `#C62828` | Status UNBALANCE / negatif |
| `--amber-500`| `#F2A900` | Warning / approval pending |

> Hindari: warna neon, hijau-stabilo, oranye terang. Tidak boleh > 5 warna primer per sheet.

### 1.2 Tipografi

| Level | Font | Size | Weight | Color |
|---|---|---|---|---|
| H1 (Judul Sheet) | Segoe UI | 14 pt | Bold | `navy-900` |
| H2 (Section) | Segoe UI | 12 pt | Semibold | `navy-700` |
| Header Tabel | Segoe UI | 11 pt | Bold | `white` on `navy-700` |
| Body | Segoe UI | 10 pt | Regular | `gray-900` |
| Caption / footer | Segoe UI | 9 pt | Italic | `gray-500` |

> Alternatif font: Arial (jika Segoe tidak tersedia), Calibri (default Excel — terakhir).

### 1.3 Format Angka (mandatory)

```
_($* #,##0_);_($* (#,##0);_($* "-"??_);_(@_)
```

- Untuk persen: `0.0%;[Red]-0.0%;"-"`
- Untuk tanggal: `dd-mmm-yyyy` (contoh: 18-May-2026)
- Untuk kode akun: `Text` (jaga leading zero, contoh `1101`)

### 1.4 Spasi & Grid

- Tinggi baris header: **28 px** (≈ 21 pt).
- Tinggi baris isi: **20 px** (≈ 15 pt).
- Lebar kolom angka: minimum **14**, maximum **18**.
- Padding kiri-kanan cell teks: **2 spasi indent** (`Format Cells > Alignment > Indent = 1`).

---

## 2. Aturan Global Workbook

| Aturan | Cara |
|---|---|
| Sembunyikan gridlines | `View > Gridlines (uncheck)` di **setiap** sheet |
| Sembunyikan headings (A,B,C...) di sheet laporan | `View > Headings (uncheck)` |
| Sembunyikan formula bar di mode "rilis" | `View > Formula Bar (uncheck)` |
| Freeze pane standar | Tabel: freeze di bawah header tabel + 1 kolom kiri |
| Zoom default | 100% (jangan menyimpan workbook dalam zoom 80%) |
| Tab color | Beri warna tab sesuai grup: input=hijau, laporan=biru, master=abu, rahasia=merah |
| Protection | Sheet laporan di-protect (tanpa password atau password lemah `view`) — formula tidak bisa diubah |

### Tab color mapping
- `0_DASHBOARD` → `navy-900`
- `1_COA`, `10_PARAM` → `gray-500` (master)
- `2_JURNAL` → `green-600` (input)
- `3_BUKU_BESAR`...`8_CALK` → `navy-700` (laporan)
- `9_AUDIT_LOG` → `red-600` (rahasia)

---

## 3. Mockup ASCII per Sheet

> Mockup ini adalah blueprint visual. Kotak `█` = warna gelap (header), `░` = warna terang.

### 3.1 Sheet `0_DASHBOARD`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██████  PT. CONTOH SEJAHTERA — DASHBOARD KEUANGAN              [Periode ▼] ║  ← navy-900, putih
║ ██████  Sistem Akuntansi Otomatis v1.5                          May 2026   ║
╠══════════════════════════════════════════════════════════════════════════════╣
║                                                                              ║
║  ┌──────────────┐ ┌──────────────┐ ┌──────────────┐ ┌──────────────┐         ║
║  │ TOTAL ASET   │ │ TOTAL EKUITAS│ │ LABA BERSIH  │ │ KAS & SETARA │         ║
║  │  $1.2 M      │ │   $750 K     │ │   $98 K  ▲   │ │   $210 K     │         ║
║  │  ▲ 4.2% YoY  │ │  ▲ 6.1% YoY  │ │  ▲ 12% MoM   │ │  ▼ 1.8% MoM  │         ║
║  └──────────────┘ └──────────────┘ └──────────────┘ └──────────────┘         ║
║                                                                              ║
║  ┌─────────────────────────────────┐ ┌──────────────────────────────────┐   ║
║  │  TREN PENDAPATAN vs BEBAN       │ │  KOMPOSISI ASET (Pie / Donut)    │   ║
║  │  [Line chart 12 bulan]          │ │  [Donut chart kategori aset]     │   ║
║  └─────────────────────────────────┘ └──────────────────────────────────┘   ║
║                                                                              ║
║  ┌─────────────────────────────────┐ ┌──────────────────────────────────┐   ║
║  │  QUICK NAVIGATION               │ │  RASIO KEUANGAN                  │   ║
║  │  ▸ Jurnal Umum                  │ │  Current Ratio  : 2.14           │   ║
║  │  ▸ Buku Besar                   │ │  Debt-to-Equity : 0.45           │   ║
║  │  ▸ Neraca Saldo                 │ │  Net Profit Mgn : 12.4%          │   ║
║  │  ▸ Laba Rugi   ▸ Neraca         │ │  ROE            : 13.1%          │   ║
║  │  ▸ Arus Kas    ▸ CALK           │ │  ROA            :  8.2%          │   ║
║  └─────────────────────────────────┘ └──────────────────────────────────┘   ║
║                                                                              ║
║  Status: ● BALANCED   |   Last Update: 18-May-2026 14:22 by Admin            ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

**Spesifikasi**:
- Header bar atas full-width, navy-900, 60 px tinggi, ada logo (gambar sisipkan).
- 4 KPI cards (`merge cell`, border `gray-200` 1pt, background `white`, judul `gray-500` uppercase 9pt, angka 20pt navy-900 bold).
- Indikator `▲ ▼` warna otomatis (Conditional Formatting: hijau jika ≥ 0, merah jika < 0).
- Quick navigation = hyperlink (lihat dokumen 08 untuk versi VBA tombol).
- `Periode ▼` = data validation list yang mengontrol semua chart (lihat dok. 06).

### 3.2 Sheet `1_COA` (Chart of Accounts)

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ DAFTAR AKUN (CHART OF ACCOUNTS)                            [+ Tambah Akun]║
╠══════════════════════════════════════════════════════════════════════════════╣
║ Kode  │ Lvl │ Nama Akun                  │ Tipe       │ Posisi │ S.Awal Dr │ S.Awal Cr │
║ ──────┼─────┼────────────────────────────┼────────────┼────────┼───────────┼──────────│
║ 1     │  1  │ ASET                       │ Header     │ Debit  │           │          │
║ 11    │  2  │   Aset Lancar              │ Header     │ Debit  │           │          │
║ 1101  │  3  │     Kas                    │ Detail     │ Debit  │   50,000  │          │
║ 1102  │  3  │     Bank Mandiri           │ Detail     │ Debit  │  150,000  │          │
║ 1103  │  3  │     Piutang Usaha          │ Detail     │ Debit  │   80,000  │          │
║ ...                                                                          ║
║ 4     │  1  │ PENDAPATAN                 │ Header     │ Kredit │           │          │
║ 41    │  2  │   Pendapatan Usaha         │ Header     │ Kredit │           │          │
║ 4101  │  3  │     Penjualan              │ Detail     │ Kredit │           │          │
╚══════════════════════════════════════════════════════════════════════════════╝
TOTAL DEBIT: 280,000     TOTAL KREDIT: 280,000     STATUS: ● BALANCED
```

**Spesifikasi**:
- Tabel Excel (`Insert > Table`), beri nama `tblCOA`.
- Baris header: warna `navy-700`, font `white` bold 11pt.
- Baris `Header` (level 1 & 2): background `gray-200`, font `navy-900` bold.
- Baris `Detail` (level 3+): background `white`, font `gray-900` regular.
- Indent kolom Nama Akun: level 1 = 0, level 2 = 1, level 3 = 2.
- Conditional formatting kolom Posisi: `Debit` = chip biru muda, `Kredit` = chip ungu muda.

### 3.3 Sheet `2_JURNAL_UMUM`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ JURNAL UMUM                              [Periode: May-2026 ▼]            ║
║                                                                              ║
║   STATUS:  ● BALANCED   Total Dr: 1,240,000   Total Cr: 1,240,000           ║
║   Selisih:  -                                                                ║
╠══════════════════════════════════════════════════════════════════════════════╣
║Tgl │No.Bukti│Keterangan         │KodeAkun│Nama Akun (auto)│Debit │Kredit│Ref│User │
║────┼────────┼───────────────────┼────────┼────────────────┼──────┼──────┼───┼─────│
║01  │ JV-001 │ Setoran modal     │ 1102   │ Bank Mandiri   │500,00│      │D01│ AND │
║01  │ JV-001 │ Setoran modal     │ 3101   │ Modal Disetor  │      │500,00│D01│ AND │
║05  │ JV-002 │ Beli ATK          │ 6105   │ Beban ATK      │  200 │      │D02│ BUD │
║05  │ JV-002 │ Beli ATK          │ 1101   │ Kas            │      │  200 │D02│ BUD │
╚══════════════════════════════════════════════════════════════════════════════╝
```

**Spesifikasi**:
- Tabel `tblJurnal`. Baris status di **atas** tabel (di-merge), bukan di tabel.
- Status BALANCED: cell besar (font 14pt bold), background hijau muda jika balance, merah muda jika tidak.
- Kolom `Kode Akun`: data validation list dari `tblCOA[Kode]` (hanya level Detail).
- Kolom `Nama Akun`: read-only, formula `XLOOKUP` (lihat dok. 04).
- Kolom `Debit` & `Kredit`: format Accounting; tidak boleh keduanya terisi pada baris yang sama (CF warning merah).
- Kolom `Ref` (referensi dokumen pendukung): wajib isi untuk audit trail.
- Kolom `User`: otomatis terisi via VBA (`Application.UserName`) saat baris baru dibuat.
- Freeze pane: di bawah header tabel.

### 3.4 Sheet `3_BUKU_BESAR`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ BUKU BESAR — Pilih Akun: [1101 — Kas ▼]    Periode: [01-May → 31-May]    ║
║                                                                              ║
║ Saldo Awal:  $50,000      Mutasi Dr: $700,000     Mutasi Cr: $620,000       ║
║ Saldo Akhir: $130,000                                                        ║
╠══════════════════════════════════════════════════════════════════════════════╣
║ Tgl    │ No.Bukti │ Keterangan          │ Debit   │ Kredit  │ Saldo Berjalan║
║────────┼──────────┼─────────────────────┼─────────┼─────────┼───────────────║
║01-May  │ JV-001   │ Setoran modal       │ 500,000 │         │  550,000      ║
║05-May  │ JV-002   │ Beli ATK            │         │     200 │  549,800      ║
║...                                                                           ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

**Spesifikasi**:
- Dua dropdown: kode akun (data validation) + periode (date picker via VBA / two cells).
- Header info di atas tabel berisi summary (formula).
- Tabel di bawah menggunakan **dynamic array** (`FILTER` + `SORT`) — Excel 365.

### 3.5 Sheet `4_NERACA_SALDO`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ NERACA SALDO — Per 31-May-2026                                            ║
╠══════════════════════════════════════════════════════════════════════════════╣
║ Kode │ Nama Akun        │ S.Awal Dr │ S.Awal Cr │ Mut Dr │ Mut Cr │ S.Akh Dr │ S.Akh Cr ║
║──────┼──────────────────┼───────────┼───────────┼────────┼────────┼──────────┼──────────║
║ 1101 │ Kas              │   50,000  │           │700,000 │620,000 │ 130,000  │          ║
║ 1102 │ Bank Mandiri     │  150,000  │           │ 50,000 │ 30,000 │ 170,000  │          ║
║ 3101 │ Modal Disetor    │           │ 200,000   │        │500,000 │          │  700,000 ║
║...                                                                                       ║
║──────┼──────────────────┼───────────┼───────────┼────────┼────────┼──────────┼──────────║
║      │ TOTAL            │  280,000  │  280,000  │1,2 M   │ 1,2 M  │ 1,5 M    │ 1,5 M    ║
║                                                          STATUS: ● BALANCED              ║
╚══════════════════════════════════════════════════════════════════════════════════════════╝
```

### 3.6 Sheet `5_LABA_RUGI`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ LAPORAN LABA RUGI — Untuk Periode 01-May s.d. 31-May-2026                ║
║    PT CONTOH SEJAHTERA — (dalam Rupiah)                                      ║
╠══════════════════════════════════════════════════════════════════════════════╣
║                                              Note   Periode Ini   Periode Lalu║
║ PENDAPATAN                                                                    ║
║   Penjualan                                  CALK-1   1,000,000      850,000 ║
║   (Retur & Diskon)                           CALK-1     (50,000)     (30,000)║
║   ─────────────────────────────────────────────────  ──────────   ──────────║
║   Pendapatan Bersih                                    950,000      820,000 ║
║                                                                              ║
║ BEBAN POKOK PENJUALAN                        CALK-2   (550,000)    (500,000)║
║                                                       ──────────   ──────────║
║ LABA KOTOR                                             400,000      320,000 ║
║                                                                              ║
║ BEBAN OPERASIONAL                                                            ║
║   Beban Gaji                                 CALK-3   (180,000)    (160,000)║
║   Beban ATK                                  CALK-3    (10,000)      (8,000)║
║   Beban Sewa                                 CALK-3    (60,000)     (60,000)║
║   Beban Penyusutan                           CALK-4    (25,000)     (25,000)║
║                                                       ──────────   ──────────║
║   Total Beban Operasional                             (275,000)    (253,000)║
║                                                                              ║
║ LABA USAHA                                             125,000       67,000 ║
║   Pendapatan Lain-lain                       CALK-5      8,000        5,000 ║
║   Beban Lain-lain                            CALK-5     (3,000)      (2,000)║
║                                                                              ║
║ LABA SEBELUM PAJAK                                     130,000       70,000 ║
║   Beban Pajak                                CALK-6    (32,000)     (17,500)║
║                                                       ──────────   ──────────║
║ LABA BERSIH                                             98,000       52,500 ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

**Spesifikasi**:
- Layout 4 kolom: Label | Note (CALK ref) | Periode Ini | Periode Lalu.
- Garis tipis di atas subtotal (border bottom `gray-500` 0.5pt).
- Garis ganda di atas Laba Bersih (border bottom + top double).
- Angka negatif tampil dalam kurung (sudah by format Accounting).
- Label level 1 (PENDAPATAN, dst.): bold uppercase navy-900.
- Indent label level 2: 1 indent.

### 3.7 Sheet `6_NERACA` (Posisi Keuangan)

```
╔════════════════════════════════════════════════════════════════════════════════╗
║ ██ LAPORAN POSISI KEUANGAN — Per 31-May-2026                                 ║
╠════════════════════════════════════════════════════════════════════════════════╣
║  ASET                              Note   Saldo    │ LIABILITAS & EKUITAS    Note   Saldo  ║
║  ─────────────────────────────────────────────────│──────────────────────────────────────  ║
║  Aset Lancar                                       │ Liabilitas Jk. Pendek                  ║
║    Kas & Setara Kas        CALK-7   180,000        │   Hutang Usaha       CALK-10  120,000  ║
║    Piutang Usaha           CALK-8   220,000        │   Hutang Pajak       CALK-11   30,000  ║
║    Persediaan              CALK-9   150,000        │   ────────────────────────────────      ║
║    ────────────────────────────                    │   Total LJP                   150,000  ║
║    Total Aset Lancar                550,000        │                                         ║
║                                                    │ Liabilitas Jk. Panjang                  ║
║  Aset Tetap                                        │   Hutang Bank        CALK-12  300,000  ║
║    Tanah & Bangunan       CALK-9    700,000        │                                         ║
║    Akm. Penyusutan        CALK-9    (50,000)       │ EKUITAS                                 ║
║    ────────────────────────────                    │   Modal Disetor      CALK-13  500,000  ║
║    Total Aset Tetap                 650,000        │   Saldo Laba         CALK-14  250,000  ║
║                                                    │   ────────────────────────────         ║
║                                                    │   Total Ekuitas               750,000  ║
║                                                    │                                         ║
║  ─────────────────────────                         │ ────────────────────────────           ║
║  TOTAL ASET                       1,200,000        │ TOTAL LIAB. + EKUITAS       1,200,000  ║
║                                                                                              ║
║                       STATUS: ● BALANCED  (Selisih: 0)                                       ║
╚══════════════════════════════════════════════════════════════════════════════════════════════╝
```

### 3.8 Sheet `7_ARUS_KAS` (Indirect Method)

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ LAPORAN ARUS KAS — Metode Tidak Langsung — Periode May-2026              ║
╠══════════════════════════════════════════════════════════════════════════════╣
║                                                Note   Saldo                 ║
║ AKTIVITAS OPERASI                                                            ║
║   Laba Bersih                                  CALK-15      98,000          ║
║   Penyesuaian:                                                               ║
║     (+) Beban Penyusutan                       CALK-15      25,000          ║
║     (+) Beban Pajak Tangguhan                  CALK-15           -          ║
║     (-) Kenaikan Piutang Usaha                 CALK-15     (40,000)         ║
║     (-) Kenaikan Persediaan                    CALK-15     (20,000)         ║
║     (+) Kenaikan Hutang Usaha                  CALK-15      30,000          ║
║   ──────────────────────────────────────────────────────────────             ║
║   Kas Bersih dari Operasi                                   93,000          ║
║                                                                              ║
║ AKTIVITAS INVESTASI                                                          ║
║   (-) Pembelian Aset Tetap                     CALK-16    (100,000)         ║
║   ──────────────────────────────────────────────────────────────             ║
║   Kas Bersih dari Investasi                               (100,000)         ║
║                                                                              ║
║ AKTIVITAS PENDANAAN                                                          ║
║   (+) Penambahan Modal                         CALK-17       50,000         ║
║   (-) Pembayaran Hutang Bank                   CALK-17      (20,000)        ║
║   ──────────────────────────────────────────────────────────────             ║
║   Kas Bersih dari Pendanaan                                  30,000         ║
║                                                                              ║
║ ─────────────────────────────────────────────────────────────────            ║
║ KENAIKAN (PENURUNAN) KAS BERSIH                              23,000          ║
║ Kas Awal Periode                                            157,000          ║
║ ─────────────────────────────────────────────────────────────────            ║
║ KAS AKHIR PERIODE                                           180,000          ║
║                                                                              ║
║                  CHECK: Kas Akhir di Neraca = 180,000  ✓                     ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

### 3.9 Sheet `8_CALK`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ CATATAN ATAS LAPORAN KEUANGAN (CALK) — Periode May-2026                  ║
╠══════════════════════════════════════════════════════════════════════════════╣
║ CALK-1   Pendapatan                                                          ║
║          Penjualan diakui ketika barang telah diserahkan & risiko beralih.   ║
║          Komposisi: Produk A $700K, Produk B $300K. (lihat detail tabel)     ║
║ ──────────────────────────────────────────────────────────────────           ║
║ CALK-2   Beban Pokok Penjualan                                               ║
║          Metode persediaan: FIFO. Rincian: Bahan Baku $400K, TKL $80K, ...   ║
║ ──────────────────────────────────────────────────────────────────           ║
║ CALK-3   Beban Operasional                                                   ║
║ ...                                                                          ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

### 3.10 Sheet `9_AUDIT_LOG`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ AUDIT LOG — read-only (di-write oleh VBA)                                 ║
╠══════════════════════════════════════════════════════════════════════════════╣
║ Timestamp           │ User      │ Aksi      │ Sheet   │ Cell │ Old │ New │   ║
║ 2026-05-18 09:14:01 │ andika    │ INSERT    │ Jurnal  │ A23  │     │ 18-May║
║ 2026-05-18 09:14:01 │ andika    │ INSERT    │ Jurnal  │ F23  │     │500000║
║ 2026-05-18 14:22:08 │ budi      │ UPDATE    │ Jurnal  │ C25  │ ATK │Snack ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

### 3.11 Sheet `10_PARAM`

```
╔══════════════════════════════════════════════════════════════════════════════╗
║ ██ PARAMETER SISTEM                                                          ║
╠══════════════════════════════════════════════════════════════════════════════╣
║ Nama Entitas             │ PT Contoh Sejahtera                              ║
║ NPWP                     │ 01.234.567.8-901.000                              ║
║ Mata Uang Pelaporan      │ IDR                                               ║
║ Periode Aktif (Awal)     │ 01-May-2026                                       ║
║ Periode Aktif (Akhir)    │ 31-May-2026                                       ║
║ Periode Pembanding Awal  │ 01-Apr-2026                                       ║
║ Periode Pembanding Akhir │ 30-Apr-2026                                       ║
║ Tarif Pajak Badan        │ 22%                                               ║
║ Last Closed Period       │ 30-Apr-2026                                       ║
╚══════════════════════════════════════════════════════════════════════════════╝
```

---

## 4. Komponen UI Reusable

### 4.1 KPI Card

```
┌────────────────────────┐
│ TOTAL ASET             │  ← caption (gray-500, 9pt uppercase, letter-spacing)
│  $1,200,000            │  ← value (navy-900, 20pt bold)
│  ▲ 4.2% vs Apr-2026    │  ← delta (green-600 / red-600, 9pt)
└────────────────────────┘
```
Cara membuat: merge 4×3 cell, border-radius dengan trick `Insert > Shape > Rounded Rectangle` → group dengan cell di belakangnya.

### 4.2 Status Pill

```
●  BALANCED       ← background green-600 + white text, padding 4 6
●  UNBALANCED     ← background red-600 + white text
●  PENDING        ← background amber-500 + white text
```
Cara: gunakan Conditional Formatting "Format only cells that contain text", lalu beri fill + font white + border kotak.

### 4.3 Tombol Hyperlink (versi tanpa VBA)

```
┌──────────────────────┐
│   ▸ Buku Besar       │ ← merge 1×3, fill navy-700, font white bold
└──────────────────────┘
```
Formula hyperlink:
```excel
=HYPERLINK("#'3_BUKU_BESAR'!A1","▸ Buku Besar")
```

### 4.4 Tombol VBA (versi tombol asli)
- `Developer > Insert > Button (Form Control)` → assign macro `goJurnal`.
- Atau `Insert > Shape > Rounded Rectangle` → klik kanan → *Assign Macro*.
- Style shape: fill navy-700, no outline, font Segoe UI 11pt bold white, drop shadow lembut.

---

## 5. Tips UX Detail (yang bikin bedanya kelihatan)

1. **Conditional Formatting "data bar"** untuk kolom Saldo di Neraca Saldo → langsung kelihatan akun mana yang besar.
2. **Sparkline** di kolom paling kanan Neraca Saldo (mini chart 12 bulan).
3. **Icon set** untuk kolom delta YoY: ▲ ▶ ▼.
4. **Sheet `0_DASHBOARD` di-set sebagai sheet aktif saat Open** (`Workbook_Open` → `Worksheets("0_DASHBOARD").Activate`).
5. **Cetak (Print Layout)**: setiap sheet laporan diatur Page Setup → Fit to 1 page wide, header `&"Segoe UI,Bold"&14 [Nama Entitas]`, footer halaman & timestamp.
6. **Watermark "DRAFT"** di sheet laporan jika `10_PARAM!LastClosedPeriod < periode aktif` (insert via WordArt + VBA toggle).
7. **Print Area** ditetapkan agar export PDF bersih.
8. **Hide row 1** di sheet laporan formal — judul justru ditempatkan di row 2-3 dengan margin yang lega.
9. **Kolom A sangat sempit** (lebar 2) di setiap sheet — sebagai "padding kiri" agar konten tidak menempel ke tepi.
10. **Baris 1 dijadikan tinggi 8 px** sebagai padding atas (biar napas).

---

## 6. Checklist Akhir UI/UX

- [ ] Semua sheet: gridlines off, headings off, zoom 100%.
- [ ] Tab color sesuai grup.
- [ ] Freeze pane di sheet bertabel.
- [ ] Format Accounting di semua kolom angka.
- [ ] Conditional Formatting status BALANCED/UNBALANCED aktif.
- [ ] Hyperlink navigasi dari dashboard ke setiap sheet.
- [ ] Print area & page setup tiap sheet laporan.
- [ ] Sheet `9_AUDIT_LOG` dan `10_PARAM` di-hide bila perlu (`Format > Hide Sheet`).
- [ ] Workbook Open → langsung mendarat di `0_DASHBOARD`.
