# 02 — Chart of Accounts (COA) Audit-Ready & Mapping Laporan

> COA adalah **tulang punggung** sistem. Salah desain di sini = semua laporan ikut salah.
> Dokumen ini memberi: (1) struktur penomoran 4-level, (2) daftar akun standar UMKM/jasa/dagang,
> (3) mapping ke setiap baris Neraca, Laba Rugi, Arus Kas, dan CALK.

---

## 1. Filosofi Penomoran

Gunakan **kode numerik 4 digit** (cukup untuk 9.999 akun, cukup untuk perusahaan menengah).

```
Digit 1  → Klasifikasi utama (1=Aset, 2=Liabilitas, 3=Ekuitas, 4=Pendapatan, 5=HPP, 6=Beban, 7=Pendapatan Lain, 8=Beban Lain, 9=Pajak)
Digit 2  → Sub-klasifikasi (mis. 11=Aset Lancar, 12=Aset Tidak Lancar)
Digit 3-4 → Akun detail (mis. 1101=Kas, 1102=Bank Mandiri)
```

**Level di tabel COA:**
- **Level 1** (1 digit) — Header utama, contoh `1` (ASET).
- **Level 2** (2 digit) — Sub header, contoh `11` (Aset Lancar).
- **Level 3** (3 digit) — Sub-sub header opsional, contoh `110` (Kas & Setara Kas).
- **Level 4** (4 digit) — Akun detail (yang bisa dipakai di Jurnal). Hanya level ini yang muncul di dropdown jurnal.

> Aturan: **Hanya akun Level 4 yang boleh menerima posting**. Header (Level 1-3) hanya untuk roll-up di laporan.

---

## 2. Struktur Tabel `tblCOA`

Sheet `1_COA` berisi satu Excel Table bernama `tblCOA` dengan kolom berikut:

| # | Kolom | Tipe | Wajib | Contoh | Keterangan |
|---|---|---|---|---|---|
| A | `Kode` | Text | ✓ | `1101` | Pakai Text agar leading-zero tetap. |
| B | `Level` | Integer | ✓ | `4` | 1-4 |
| C | `Parent` | Text | ✓ | `110` | kode parent (untuk roll-up). Level 1 = kosong. |
| D | `Nama` | Text | ✓ | `Kas` | nama akun yang ditampilkan |
| E | `Tipe` | Enum | ✓ | `Aset` | Aset / Liabilitas / Ekuitas / Pendapatan / Beban / HPP / PendapatanLain / BebanLain / Pajak |
| F | `Posisi` | Enum | ✓ | `Debit` | Debit / Kredit (saldo normal) |
| G | `IsHeader` | Bool | ✓ | `FALSE` | TRUE untuk Level 1-3 (tidak boleh diposting) |
| H | `MapNeraca` | Text |   | `Aset Lancar > Kas & Setara Kas` | Path mapping ke baris Neraca |
| I | `MapLR` | Text |   | `Pendapatan > Penjualan` | Path mapping ke baris Laba Rugi (kosong untuk akun neraca) |
| J | `MapAK` | Text |   | `Operasi - Penyesuaian Piutang` | Path mapping ke baris Arus Kas |
| K | `CALKRef` | Text |   | `CALK-7` | Nomor catatan terkait |
| L | `SaldoAwalDr` | Number |   | `50000` | saldo pembuka periode |
| M | `SaldoAwalCr` | Number |   |   | saldo pembuka kredit |
| N | `Aktif` | Bool | ✓ | `TRUE` | hanya akun aktif yang muncul di dropdown |

**Validasi data table:**
- `Tipe` → list: `Aset, Liabilitas, Ekuitas, Pendapatan, HPP, Beban, PendapatanLain, BebanLain, Pajak`
- `Posisi` → list: `Debit, Kredit`
- `IsHeader` → list: `TRUE, FALSE`
- `Aktif` → list: `TRUE, FALSE`

---

## 3. Daftar COA Standar (Template Awal)

> Gunakan ini sebagai **starter pack**. Tambah/ubah sesuai kebutuhan entitas.
> Hanya kolom esensial yang ditampilkan di sini; kolom mapping ada di bagian §4.

### 3.1 ASET (1xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 1 | 1 |   | ASET | Aset | Debit | TRUE |
| 11 | 2 | 1 | Aset Lancar | Aset | Debit | TRUE |
| 110 | 3 | 11 | Kas & Setara Kas | Aset | Debit | TRUE |
| 1101 | 4 | 110 | Kas Kecil | Aset | Debit | FALSE |
| 1102 | 4 | 110 | Kas Besar | Aset | Debit | FALSE |
| 1103 | 4 | 110 | Bank Mandiri | Aset | Debit | FALSE |
| 1104 | 4 | 110 | Bank BCA | Aset | Debit | FALSE |
| 1105 | 4 | 110 | Deposito Berjangka | Aset | Debit | FALSE |
| 111 | 3 | 11 | Piutang | Aset | Debit | TRUE |
| 1111 | 4 | 111 | Piutang Usaha | Aset | Debit | FALSE |
| 1112 | 4 | 111 | Piutang Karyawan | Aset | Debit | FALSE |
| 1119 | 4 | 111 | Cad. Kerugian Piutang (CKP) | Aset | Kredit | FALSE |
| 112 | 3 | 11 | Persediaan | Aset | Debit | TRUE |
| 1121 | 4 | 112 | Persediaan Bahan Baku | Aset | Debit | FALSE |
| 1122 | 4 | 112 | Persediaan Barang Dalam Proses | Aset | Debit | FALSE |
| 1123 | 4 | 112 | Persediaan Barang Jadi | Aset | Debit | FALSE |
| 1124 | 4 | 112 | Persediaan Barang Dagangan | Aset | Debit | FALSE |
| 113 | 3 | 11 | Beban Dibayar Dimuka | Aset | Debit | TRUE |
| 1131 | 4 | 113 | Sewa Dibayar Dimuka | Aset | Debit | FALSE |
| 1132 | 4 | 113 | Asuransi Dibayar Dimuka | Aset | Debit | FALSE |
| 1133 | 4 | 113 | Pajak Dibayar Dimuka (PPN Masukan) | Aset | Debit | FALSE |
| 12 | 2 | 1 | Aset Tidak Lancar | Aset | Debit | TRUE |
| 120 | 3 | 12 | Aset Tetap | Aset | Debit | TRUE |
| 1201 | 4 | 120 | Tanah | Aset | Debit | FALSE |
| 1202 | 4 | 120 | Bangunan | Aset | Debit | FALSE |
| 1203 | 4 | 120 | Kendaraan | Aset | Debit | FALSE |
| 1204 | 4 | 120 | Peralatan & Mesin | Aset | Debit | FALSE |
| 1205 | 4 | 120 | Inventaris Kantor | Aset | Debit | FALSE |
| 121 | 3 | 12 | Akumulasi Penyusutan | Aset | Kredit | TRUE |
| 1211 | 4 | 121 | Akm. Penyusutan Bangunan | Aset | Kredit | FALSE |
| 1212 | 4 | 121 | Akm. Penyusutan Kendaraan | Aset | Kredit | FALSE |
| 1213 | 4 | 121 | Akm. Penyusutan Peralatan | Aset | Kredit | FALSE |
| 1214 | 4 | 121 | Akm. Penyusutan Inventaris | Aset | Kredit | FALSE |
| 122 | 3 | 12 | Aset Tidak Berwujud | Aset | Debit | TRUE |
| 1221 | 4 | 122 | Software & Lisensi | Aset | Debit | FALSE |
| 1222 | 4 | 122 | Akm. Amortisasi Software | Aset | Kredit | FALSE |

### 3.2 LIABILITAS (2xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 2 | 1 |   | LIABILITAS | Liabilitas | Kredit | TRUE |
| 21 | 2 | 2 | Liabilitas Jangka Pendek | Liabilitas | Kredit | TRUE |
| 2101 | 4 | 21 | Hutang Usaha | Liabilitas | Kredit | FALSE |
| 2102 | 4 | 21 | Hutang Bank Jk. Pendek | Liabilitas | Kredit | FALSE |
| 2103 | 4 | 21 | Hutang Gaji | Liabilitas | Kredit | FALSE |
| 2104 | 4 | 21 | Hutang Pajak (PPh 21) | Liabilitas | Kredit | FALSE |
| 2105 | 4 | 21 | Hutang Pajak (PPh 23) | Liabilitas | Kredit | FALSE |
| 2106 | 4 | 21 | Hutang Pajak (PPh 25/29) | Liabilitas | Kredit | FALSE |
| 2107 | 4 | 21 | Hutang PPN Keluaran | Liabilitas | Kredit | FALSE |
| 2108 | 4 | 21 | Pendapatan Diterima Dimuka | Liabilitas | Kredit | FALSE |
| 2109 | 4 | 21 | Beban Yang Masih Harus Dibayar | Liabilitas | Kredit | FALSE |
| 22 | 2 | 2 | Liabilitas Jangka Panjang | Liabilitas | Kredit | TRUE |
| 2201 | 4 | 22 | Hutang Bank Jk. Panjang | Liabilitas | Kredit | FALSE |
| 2202 | 4 | 22 | Hutang Leasing | Liabilitas | Kredit | FALSE |
| 2203 | 4 | 22 | Liabilitas Imbalan Pasca Kerja | Liabilitas | Kredit | FALSE |

### 3.3 EKUITAS (3xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 3 | 1 |   | EKUITAS | Ekuitas | Kredit | TRUE |
| 3101 | 4 | 3 | Modal Disetor | Ekuitas | Kredit | FALSE |
| 3102 | 4 | 3 | Tambahan Modal Disetor | Ekuitas | Kredit | FALSE |
| 3103 | 4 | 3 | Saldo Laba Ditahan | Ekuitas | Kredit | FALSE |
| 3104 | 4 | 3 | Laba Tahun Berjalan | Ekuitas | Kredit | FALSE |
| 3105 | 4 | 3 | Prive / Dividen | Ekuitas | Debit | FALSE |

### 3.4 PENDAPATAN (4xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 4 | 1 |   | PENDAPATAN | Pendapatan | Kredit | TRUE |
| 4101 | 4 | 4 | Penjualan Barang | Pendapatan | Kredit | FALSE |
| 4102 | 4 | 4 | Pendapatan Jasa | Pendapatan | Kredit | FALSE |
| 4901 | 4 | 4 | Retur Penjualan | Pendapatan | Debit | FALSE |
| 4902 | 4 | 4 | Diskon Penjualan | Pendapatan | Debit | FALSE |

### 3.5 HARGA POKOK PENJUALAN (5xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 5 | 1 |   | HARGA POKOK PENJUALAN | HPP | Debit | TRUE |
| 5101 | 4 | 5 | HPP - Bahan Baku | HPP | Debit | FALSE |
| 5102 | 4 | 5 | HPP - Tenaga Kerja Langsung | HPP | Debit | FALSE |
| 5103 | 4 | 5 | HPP - Overhead Pabrik | HPP | Debit | FALSE |
| 5104 | 4 | 5 | HPP - Barang Dagangan | HPP | Debit | FALSE |

### 3.6 BEBAN OPERASIONAL (6xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 6 | 1 |   | BEBAN OPERASIONAL | Beban | Debit | TRUE |
| 61 | 2 | 6 | Beban Penjualan | Beban | Debit | TRUE |
| 6101 | 4 | 61 | Beban Iklan & Promosi | Beban | Debit | FALSE |
| 6102 | 4 | 61 | Beban Komisi Penjualan | Beban | Debit | FALSE |
| 6103 | 4 | 61 | Beban Pengiriman | Beban | Debit | FALSE |
| 62 | 2 | 6 | Beban Administrasi & Umum | Beban | Debit | TRUE |
| 6201 | 4 | 62 | Beban Gaji & Tunjangan | Beban | Debit | FALSE |
| 6202 | 4 | 62 | Beban BPJS | Beban | Debit | FALSE |
| 6203 | 4 | 62 | Beban Sewa Kantor | Beban | Debit | FALSE |
| 6204 | 4 | 62 | Beban Listrik, Air, Telepon | Beban | Debit | FALSE |
| 6205 | 4 | 62 | Beban ATK & Cetakan | Beban | Debit | FALSE |
| 6206 | 4 | 62 | Beban Perjalanan Dinas | Beban | Debit | FALSE |
| 6207 | 4 | 62 | Beban Penyusutan | Beban | Debit | FALSE |
| 6208 | 4 | 62 | Beban Amortisasi | Beban | Debit | FALSE |
| 6209 | 4 | 62 | Beban Pemeliharaan | Beban | Debit | FALSE |
| 6210 | 4 | 62 | Beban Asuransi | Beban | Debit | FALSE |
| 6211 | 4 | 62 | Beban Perizinan & Legal | Beban | Debit | FALSE |
| 6212 | 4 | 62 | Beban Audit & Konsultan | Beban | Debit | FALSE |
| 6299 | 4 | 62 | Beban Lain-lain Operasional | Beban | Debit | FALSE |

### 3.7 PENDAPATAN & BEBAN LAIN (7xxx, 8xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 7 | 1 |   | PENDAPATAN LAIN-LAIN | PendapatanLain | Kredit | TRUE |
| 7101 | 4 | 7 | Pendapatan Bunga | PendapatanLain | Kredit | FALSE |
| 7102 | 4 | 7 | Laba Selisih Kurs | PendapatanLain | Kredit | FALSE |
| 7103 | 4 | 7 | Laba Penjualan Aset Tetap | PendapatanLain | Kredit | FALSE |
| 8 | 1 |   | BEBAN LAIN-LAIN | BebanLain | Debit | TRUE |
| 8101 | 4 | 8 | Beban Bunga Bank | BebanLain | Debit | FALSE |
| 8102 | 4 | 8 | Rugi Selisih Kurs | BebanLain | Debit | FALSE |
| 8103 | 4 | 8 | Beban Administrasi Bank | BebanLain | Debit | FALSE |

### 3.8 PAJAK (9xxx)

| Kode | Lvl | Parent | Nama | Tipe | Posisi | Header |
|---|---|---|---|---|---|---|
| 9 | 1 |   | PAJAK | Pajak | Debit | TRUE |
| 9101 | 4 | 9 | Beban Pajak Kini (PPh Badan) | Pajak | Debit | FALSE |
| 9102 | 4 | 9 | Beban Pajak Tangguhan | Pajak | Debit | FALSE |

> Total ±100 akun. Sudah cukup audit-ready untuk perusahaan jasa, dagang, dan manufaktur skala kecil-menengah.

---

## 4. Mapping Akun → Baris Laporan (Audit Crosswalk)

Mapping ini wajib **konsisten** dan menjadi acuan formula `SUMIFS` di sheet laporan.
Gunakan kolom `Tipe`, `Posisi`, dan **prefix kode** sebagai kunci agregasi.

### 4.1 Mapping ke Laporan Posisi Keuangan (Neraca)

| Baris di Neraca | Logika Agregasi | CALK |
|---|---|---|
| Kas & Setara Kas | `LEFT(Kode,3)="110"` | CALK-7 |
| Piutang Usaha (neto) | `Kode IN (1111, 1119)` | CALK-8 |
| Persediaan | `LEFT(Kode,3)="112"` | CALK-9 |
| Beban Dibayar Dimuka | `LEFT(Kode,3)="113"` | CALK-9 |
| Total Aset Lancar | `LEFT(Kode,2)="11"` | — |
| Tanah | `Kode=1201` | CALK-10 |
| Bangunan (neto) | `Kode IN (1202, 1211)` | CALK-10 |
| Kendaraan (neto) | `Kode IN (1203, 1212)` | CALK-10 |
| Peralatan (neto) | `Kode IN (1204, 1213)` | CALK-10 |
| Inventaris (neto) | `Kode IN (1205, 1214)` | CALK-10 |
| Aset Tidak Berwujud (neto) | `LEFT(Kode,3)="122"` | CALK-10 |
| Total Aset Tidak Lancar | `LEFT(Kode,2)="12"` | — |
| **TOTAL ASET** | `LEFT(Kode,1)="1"` | — |
| Hutang Usaha | `Kode=2101` | CALK-11 |
| Hutang Bank Jk. Pendek | `Kode=2102` | CALK-11 |
| Hutang Pajak | `LEFT(Kode,3)="210" AND Kode IN (2104..2107)` | CALK-12 |
| Beban YMH Dibayar | `Kode=2109` | CALK-11 |
| Total Liabilitas Jk. Pendek | `LEFT(Kode,2)="21"` | — |
| Hutang Bank Jk. Panjang | `Kode=2201` | CALK-13 |
| Hutang Leasing | `Kode=2202` | CALK-13 |
| Imbalan Pasca Kerja | `Kode=2203` | CALK-13 |
| Total Liabilitas Jk. Panjang | `LEFT(Kode,2)="22"` | — |
| **TOTAL LIABILITAS** | `LEFT(Kode,1)="2"` | — |
| Modal Disetor | `Kode=3101` | CALK-14 |
| Tambahan Modal | `Kode=3102` | CALK-14 |
| Saldo Laba Ditahan | `Kode=3103` | CALK-14 |
| Laba Tahun Berjalan | `=Laba Bersih dari LR` | CALK-14 |
| Prive / Dividen | `Kode=3105` (negatif) | CALK-14 |
| **TOTAL EKUITAS** | sum di atas | — |
| **TOTAL LIAB. + EKUITAS** | sum total | — |

### 4.2 Mapping ke Laba Rugi

| Baris di Laba Rugi | Logika Agregasi | CALK |
|---|---|---|
| Penjualan Bruto | `Kode IN (4101, 4102)` | CALK-1 |
| (Retur & Diskon) | `Kode IN (4901, 4902)` (negatif) | CALK-1 |
| Pendapatan Bersih | sum di atas | — |
| Beban Pokok Penjualan | `LEFT(Kode,1)="5"` (negatif) | CALK-2 |
| Laba Kotor | sum di atas | — |
| Beban Penjualan | `LEFT(Kode,2)="61"` (negatif) | CALK-3 |
| Beban Adm. & Umum | `LEFT(Kode,2)="62"` (negatif) | CALK-3 |
| Beban Penyusutan | `Kode=6207` (subset CALK-4) | CALK-4 |
| Total Beban Operasional | `LEFT(Kode,1)="6"` | — |
| Laba Usaha | LK − Beban Op. | — |
| Pendapatan Lain | `LEFT(Kode,1)="7"` | CALK-5 |
| Beban Lain | `LEFT(Kode,1)="8"` (negatif) | CALK-5 |
| Laba Sebelum Pajak | sum | — |
| Beban Pajak | `LEFT(Kode,1)="9"` (negatif) | CALK-6 |
| **Laba Bersih** | sum | — |

### 4.3 Mapping ke Arus Kas (Indirect Method)

> Arus kas dihitung dari **selisih saldo** (saldo akhir − saldo awal) untuk setiap akun, kecuali untuk Laba Bersih dan beban non-kas.

| Baris di Arus Kas | Sumber |
|---|---|
| Laba Bersih | dari sheet `5_LABA_RUGI` |
| (+) Beban Penyusutan | total `Kode=6207` periode (saldo, bukan delta) |
| (+) Beban Amortisasi | total `Kode=6208` periode |
| (-) Kenaikan Piutang Usaha | `Δ(1111)` — positif jika naik (kurangkan) |
| (+) Penurunan Piutang Usaha | `Δ(1111)` — negatif → tambah |
| (-) Kenaikan Persediaan | `Δ(LEFT=112)` |
| (-) Kenaikan B. Dibayar Dimuka | `Δ(LEFT=113)` |
| (+) Kenaikan Hutang Usaha | `Δ(2101)` — positif jika naik (tambah) |
| (+) Kenaikan B. YMH Dibayar | `Δ(2109)` |
| (+) Kenaikan Hutang Pajak | `Δ(2104..2107)` |
| **Kas Bersih dari Operasi** | sum di atas |
| (-) Pembelian Aset Tetap | `Δ(LEFT=120, sisi Debit)` |
| (+) Penjualan Aset Tetap | `Δ(LEFT=120) negatif` |
| (-) Pembelian Aset Tidak Berwujud | `Δ(1221)` |
| **Kas Bersih dari Investasi** | sum |
| (+) Penambahan Modal | `Δ(3101) + Δ(3102)` |
| (+) Pinjaman Bank Baru | `Δ(2102) + Δ(2201)` (positif jika naik) |
| (-) Pembayaran Dividen | `Kode=3105` periode |
| **Kas Bersih dari Pendanaan** | sum |
| Kenaikan (Penurunan) Kas | total 3 aktivitas |
| Kas Awal Periode | total `LEFT=110` saldo awal |
| Kas Akhir Periode | total `LEFT=110` saldo akhir |
| **Check** | "Kas Akhir" hasil hitung = "Kas Akhir" di Neraca |

> Implementasi formula → lihat **dokumen 04** §AK.

### 4.4 Mapping ke CALK (Catatan Atas Laporan Keuangan)

| Note # | Judul | Akun yang dirinci |
|---|---|---|
| CALK-1 | Pendapatan | 4101, 4102, 4901, 4902 |
| CALK-2 | Beban Pokok Penjualan | 5101..5104 |
| CALK-3 | Beban Operasional | 6101..6299 |
| CALK-4 | Penyusutan & Amortisasi | 6207, 6208, 1211..1214, 1222 |
| CALK-5 | Pendapatan & Beban Lain | 71xx, 81xx |
| CALK-6 | Pajak Penghasilan | 9101, 9102 |
| CALK-7 | Kas & Setara Kas | 1101..1105 |
| CALK-8 | Piutang Usaha | 1111, 1119 |
| CALK-9 | Persediaan & Beban Dibayar Dimuka | 1121..1124, 1131..1133 |
| CALK-10 | Aset Tetap & Tidak Berwujud | 1201..1214, 1221..1222 |
| CALK-11 | Liabilitas Jk. Pendek (non-pajak) | 2101, 2102, 2103, 2108, 2109 |
| CALK-12 | Hutang Pajak | 2104..2107 |
| CALK-13 | Liabilitas Jk. Panjang | 2201..2203 |
| CALK-14 | Ekuitas | 3101..3105 |
| CALK-15 | Kebijakan Akuntansi | naratif (tidak ada akun) |
| CALK-16 | Kejadian Setelah Periode Pelaporan | naratif |
| CALK-17 | Komitmen & Kontinjensi | naratif |
| CALK-18 | Pihak Berelasi | naratif + akun spesifik |

---

## 5. Best Practice & Aturan Audit

1. **Jangan pernah menghapus akun**. Jika tidak dipakai → set `Aktif = FALSE` (soft delete).
2. **Jangan pernah meng-edit kode akun lama** (akan merusak histori jurnal). Tambah akun baru jika perlu rename total.
3. **Setiap akun wajib punya Tipe & Posisi**. Tanpa ini, semua roll-up akan error.
4. **Header (Level 1-3) tidak boleh muncul di dropdown jurnal** — gunakan `XMATCH(Level,4)` atau filter `IsHeader=FALSE`.
5. **Akun "Laba Tahun Berjalan" (3104)** tidak diposting manual — ia diisi otomatis oleh formula = Laba Bersih dari LR.
6. **Validasi keseimbangan** wajib di 3 titik:
   - Jurnal: Σ Debit = Σ Kredit per voucher.
   - Neraca Saldo: Σ Saldo Dr = Σ Saldo Cr.
   - Neraca: Total Aset = Total Liab + Ekuitas.
7. **Mapping (kolom H, I, J, K)** harus konsisten dengan formula `SUMIFS` di laporan. Lebih aman: gunakan **prefix kode** (`LEFT(Kode,n)`) sebagai logika agregasi, bukan teks mapping bebas. Kolom `MapNeraca` dll. tetap berguna untuk dokumentasi dan untuk versi DAX (lihat dokumen 09).
8. **CALKRef**: pastikan setiap akun pendapatan/beban/aset/liabilitas detail punya satu (dan hanya satu) `CALKRef`. Akun pajak boleh berbeda dengan beban operasional.

---

## 6. Cara Import Cepat ke Excel

1. Buat sheet `1_COA`.
2. Copy seluruh tabel di §3 (semua section) dan paste ke A2.
3. Tambah kolom mapping (`MapNeraca`, `MapLR`, `MapAK`, `CALKRef`, `SaldoAwalDr`, `SaldoAwalCr`, `Aktif`) — isi dari §4.
4. Pilih semua data → `Insert > Table` → centang "My table has headers".
5. Klik `Table Design` → ubah Table Name menjadi `tblCOA`.
6. Sembunyikan kolom mapping bila ingin tampilan ringkas (`Right click > Hide`).
7. Buat **named range** untuk dropdown jurnal (hanya akun aktif & non-header):
   ```excel
   nrKodeAkunAktif = FILTER(tblCOA[Kode], (tblCOA[Aktif]=TRUE)*(tblCOA[IsHeader]=FALSE))
   ```
   (Gunakan `Formulas > Name Manager`).
8. Set Data Validation di kolom Kode Akun di `tblJurnal` ke `=nrKodeAkunAktif`.

> Selesai. COA siap digunakan oleh seluruh sistem.
