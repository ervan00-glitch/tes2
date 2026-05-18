# 05 — Desain CALK Otomatis (Catatan Atas Laporan Keuangan)

> CALK adalah jembatan antara **angka** di Laba Rugi/Neraca dengan **narasi** kebijakan
> akuntansi & rincian akun. Dalam audit, CALK adalah dokumen paling banyak dibaca.
> Dokumen ini menjelaskan cara membangun CALK yang:
> - **otomatis** mengambil rincian dari Jurnal (zero re-typing).
> - punya **bookmark / cross-reference** dua arah (LR/Neraca ↔ CALK).
> - mendukung **periode comparative** (Periode Ini vs Periode Lalu).

---

## 1. Filosofi Struktur CALK

CALK terdiri dari 5 bagian besar (berdasarkan PSAK 1):

```
A. INFORMASI UMUM (Naratif)
   - Pendirian perusahaan, kepengurusan, kegiatan usaha.

B. KEBIJAKAN AKUNTANSI (Naratif)
   - Dasar penyusunan, mata uang, pengakuan pendapatan, persediaan, dst.

C. RINCIAN PER AKUN (Tabel + Naratif)
   - Setiap baris signifikan di LR/Neraca dirinci ke akun-akun pembentuknya.
   - INI bagian yang akan kita otomatisasi.

D. KEBIJAKAN PAJAK (Naratif + Tabel)
E. INFORMASI TAMBAHAN (Naratif)
   - Pihak berelasi, peristiwa setelah periode, komitmen & kontinjensi.
```

> Bagian **A, B, D, E** = **manual narasi** (tidak masuk otomasi formula).
> Bagian **C** = **otomatis** dari Jurnal — fokus dokumen ini.

---

## 2. Layout Sheet `8_CALK`

### 2.1 Anchor (Bookmark) per Catatan

Untuk setiap nomor catatan, buat **named range** yang menunjuk ke baris awal section.
Ini memungkinkan hyperlink dari LR/Neraca melompat presisi ke CALK.

| Named Range | Refers to (contoh) |
|---|---|
| `A_CALK1` | `='8_CALK'!$B$8` |
| `A_CALK2` | `='8_CALK'!$B$30` |
| `A_CALK3` | `='8_CALK'!$B$55` |
| ... | ... |
| `A_CALK18` | `='8_CALK'!$B$320` |

> Cara membuat: pilih cell judul section, ketik `A_CALK#` di Name Box → Enter.

### 2.2 Pola Layout per Section (CALK-#)

```
Row N     :  ┌─────────────────────────────────────────────────────────┐
Row N     :  │  CALK-1   PENDAPATAN                                     │
Row N+1   :  ├─────────────────────────────────────────────────────────┤
Row N+2   :  │  Kebijakan akuntansi:                                    │
Row N+3   :  │  Pendapatan diakui ketika ... [naratif manual]           │
Row N+4   :  │                                                          │
Row N+5   :  │  Rincian:                                                │
Row N+6   :  │  Kode  │ Nama Akun         │ Periode Ini │ Periode Lalu  │
Row N+7   :  │  4101  │ Penjualan Barang  │  =formula   │   =formula    │
Row N+8   :  │  4102  │ Pendapatan Jasa   │  =formula   │   =formula    │
Row N+9   :  │  4901  │ (Retur Penj.)     │  =formula   │   =formula    │
Row N+10  :  │  4902  │ (Diskon Penj.)    │  =formula   │   =formula    │
Row N+11  :  │  ─────────────────────────────────────────────────────   │
Row N+12  :  │        │ TOTAL              │  =SUM       │   =SUM       │
Row N+13  :  │                                                          │
Row N+14  :  │  Kembali ke Laba Rugi: [hyperlink]                       │
Row N+15  :  └─────────────────────────────────────────────────────────┘
```

Section pemisah (row blank + thin border bottom).

---

## 3. Formula Otomatisasi Rincian (Bagian C)

> **Tujuan**: setiap baris akun di section CALK menampilkan total mutasi neto
> periode ini & periode lalu, terurut sesuai kode akun.

### 3.1 Metode Sederhana — Manual List Akun (paling umum digunakan)

Untuk setiap CALK section, ketik daftar kode akun secara manual di kolom B,
lalu kolom C (Nama) dan D-E (saldo) otomatis terisi.

**Cell layout (contoh CALK-1 di row 12-15):**

| Cell | Isi | Formula |
|---|---|---|
| B12 | `4101` | hardcoded |
| C12 | nama akun | `=XLOOKUP(B12,tblCOA[Kode],tblCOA[Nama],"")` |
| D12 | saldo periode ini | `=_NetCK(B12,XLOOKUP(B12,tblCOA[Kode],tblCOA[Posisi]),nrPeriodeAwal,nrPeriodeAkhir)` |
| E12 | saldo periode lalu | `=_NetCK(B12,XLOOKUP(B12,tblCOA[Kode],tblCOA[Posisi]),nrPembAwal,nrPembAkhir)` |

> `_NetCK` di sini perlu varian yang menerima **kode akun** (single), bukan prefix.
> Tambah LAMBDA berikut:

```excel
Name : _NetCK1
Refers to:
=LAMBDA(kode, posisiNormal, awal, akhir,
   LET(
     d, SUMIFS(tblJurnal[Debit],  tblJurnal[KodeAkun], kode, tblJurnal[Tanggal], ">="&awal, tblJurnal[Tanggal], "<="&akhir),
     k, SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun], kode, tblJurnal[Tanggal], ">="&awal, tblJurnal[Tanggal], "<="&akhir),
     IF(posisiNormal="Kredit", k-d, d-k)
   )
)
```

Lalu rumus D12 jadi:
```excel
=_NetCK1(B12, XLOOKUP(B12,tblCOA[Kode],tblCOA[Posisi]), nrPeriodeAwal, nrPeriodeAkhir)
```

### 3.2 Metode Otomatis — Spill Berdasarkan CALKRef (Excel 365)

Lebih elegan: setiap CALK section langsung **membaca** `tblCOA[CALKRef]` untuk
mengambil semua akun yang berlabel `"CALK-1"`.

**Cell layout** — section CALK-1, mulai di B12 (judul kolom di B11):

```excel
B11:  Kode    C11: Nama Akun   D11: Periode Ini   E11: Periode Lalu

B12:  =FILTER(tblCOA[Kode], (tblCOA[CALKRef]="CALK-1")*(tblCOA[Aktif]=TRUE)*(tblCOA[IsHeader]=FALSE))
```

> Hasil: spill vertical seluruh kode akun terkait CALK-1.

```excel
C12:  =BYROW(B12#, LAMBDA(r, IF(r="","", XLOOKUP(r,tblCOA[Kode],tblCOA[Nama]))))

D12:  =BYROW(B12#, LAMBDA(r, IF(r="","",
        _NetCK1(r, XLOOKUP(r,tblCOA[Kode],tblCOA[Posisi]), nrPeriodeAwal, nrPeriodeAkhir))))

E12:  =BYROW(B12#, LAMBDA(r, IF(r="","",
        _NetCK1(r, XLOOKUP(r,tblCOA[Kode],tblCOA[Posisi]), nrPembAwal, nrPembAkhir))))
```

**TOTAL row** — di row tepat di bawah spill:
```excel
B?: "TOTAL"
D?: =SUM(D12#)
E?: =SUM(E12#)
```

> Karena `B12#` adalah dynamic array, jumlah baris akan **otomatis menyesuaikan**
> jika ada akun baru dengan `CALKRef="CALK-1"` ditambahkan. Section CALK akan
> "tumbuh" sendiri.

⚠ **Peringatan**: spill akan menabrak baris berikutnya jika section CALK ditempatkan
berurutan tanpa gap. Solusi:
- Beri **gap minimum 30 baris** antar section, atau
- Pisahkan setiap CALK ke **sheet sendiri** (mis. `8a_CALK1`, `8b_CALK2`, ...) — disarankan untuk laporan formal.

### 3.3 Metode Hybrid (Direkomendasikan untuk Laporan Final)

Gunakan **3.2 di sheet sumber data** (`8_CALK_DATA` hidden) lalu **3.1 di sheet
laporan** (`8_CALK`) yang formatnya rapi & siap cetak. Cara ini menggabungkan:
- Otomatis (jika akun baru, ia muncul di `8_CALK_DATA`).
- Format profesional (sheet `8_CALK` siap PDF).

---

## 4. Template Lengkap 18 Section CALK

### CALK-1 — Pendapatan

**Naratif (manual, di cell teks):**
> "Pendapatan diakui pada saat barang/jasa telah diserahkan kepada pelanggan
> dan risiko serta manfaat kepemilikan telah berpindah, sesuai PSAK 72."

**Tabel rincian:** akun dengan `CALKRef="CALK-1"` → `4101, 4102, 4901, 4902`.

### CALK-2 — Beban Pokok Penjualan

**Naratif:**
> "Beban Pokok Penjualan dihitung dengan metode FIFO. Termasuk biaya bahan baku,
> tenaga kerja langsung, dan overhead pabrik."

**Tabel:** `5101..5104`.

### CALK-3 — Beban Operasional

**Naratif:**
> "Beban operasional terdiri dari beban penjualan dan beban administrasi & umum,
> diakui ketika terjadi (accrual basis)."

**Tabel:** semua akun `LEFT(Kode,1)="6"` Level 4 dengan `CALKRef="CALK-3"`.

### CALK-4 — Penyusutan & Amortisasi

**Naratif:**
> "Aset tetap disusutkan menggunakan metode garis lurus berdasarkan masa manfaat
> yang diestimasikan: Bangunan 20 tahun, Kendaraan 8 tahun, Peralatan 4 tahun,
> Inventaris 4 tahun. Aset tidak berwujud diamortisasi 5 tahun."

**Tabel ganda:**

```
[Beban penyusutan periode]
   6207   Beban Penyusutan        =NetCK1(...)
   6208   Beban Amortisasi        =NetCK1(...)

[Akumulasi penyusutan akhir periode]
   1211   Akm. Penyusutan Bangunan   =BalanceByPrefix("1211", nrPeriodeAkhir)
   1212   Akm. Penyusutan Kendaraan  =BalanceByPrefix("1212", nrPeriodeAkhir)
   1213   Akm. Penyusutan Peralatan  =BalanceByPrefix("1213", nrPeriodeAkhir)
   1214   Akm. Penyusutan Inventaris =BalanceByPrefix("1214", nrPeriodeAkhir)
   1222   Akm. Amortisasi Software   =BalanceByPrefix("1222", nrPeriodeAkhir)
```

### CALK-5 — Pendapatan & Beban Lain

**Naratif:** "Pendapatan dan beban lain merupakan transaksi non-operasional..."

**Tabel:** `LEFT(Kode,1)="7"` dan `LEFT(Kode,1)="8"`.

### CALK-6 — Pajak Penghasilan

**Naratif:**
> "Beban pajak kini dihitung berdasarkan tarif PPh Badan {tarif} dari laba kena pajak.
> Pajak tangguhan diakui untuk perbedaan temporer..."

**Tabel:**
| Item | Periode Ini | Periode Lalu |
|---|---|---|
| Laba Sebelum Pajak | `='5_LABA_RUGI'!D24` | `='5_LABA_RUGI'!E24` |
| Penyesuaian Fiskal (manual) | `=` |  |
| Laba Kena Pajak | `=` |  |
| Tarif Pajak | `=nrTarifPajak` |  |
| Beban Pajak Kini | `=` |  |
| Beban Pajak Tangguhan | `=NetCK1("9102","Debit",...)` |  |
| Total Beban Pajak | `=SUM` |  |

**Naratif (formula gabungan teks + angka):**
```excel
="Tarif pajak yang berlaku untuk periode ini sebesar " &
 TEXT(nrTarifPajak,"0.0%") & ". Total beban pajak periode ini sebesar " &
 TEXT('5_LABA_RUGI'!D25,"#,##0") & " sedangkan periode lalu sebesar " &
 TEXT('5_LABA_RUGI'!E25,"#,##0") & "."
```

> Trik: rumus teks gabungan ini sangat efektif untuk **narasi semi-otomatis**.

### CALK-7 — Kas & Setara Kas

**Naratif:**
> "Kas & setara kas terdiri dari kas, simpanan giro pada bank, dan deposito
> berjangka dengan jatuh tempo ≤ 3 bulan."

**Tabel:** `1101..1105`.

```excel
B?: =FILTER(tblCOA[Kode], (tblCOA[CALKRef]="CALK-7")*(tblCOA[Aktif]=TRUE))
```

### CALK-8 — Piutang Usaha

**Naratif:**
> "Piutang usaha disajikan sebesar nilai bersih setelah dikurangi cadangan
> kerugian piutang. Cadangan dihitung berdasarkan analisis umur piutang."

**Tabel:**
| Item | Saldo |
|---|---|
| Piutang Usaha (bruto) | `=_BalanceByPrefix("1111",nrPeriodeAkhir)` |
| (Cadangan Kerugian Piutang) | `=_BalanceByPrefix("1119",nrPeriodeAkhir)` |
| Piutang Usaha (neto) | `=SUM` |

### CALK-9 — Persediaan & Beban Dibayar Dimuka

Tabel: `LEFT(Kode,3) IN ("112","113")` Level 4.

### CALK-10 — Aset Tetap & Tidak Berwujud

**Tabel pergerakan (movement schedule)** — paling sering diminta auditor:

| Kategori | Saldo Awal | + Penambahan | - Pengurangan | Saldo Akhir |
|---|---|---|---|---|
| Tanah | `=_BalanceByPrefix("1201",nrPeriodeAwal-1)` | `=_NetCK("1201","Debit",nrPeriodeAwal,nrPeriodeAkhir)` | `=_SumByPrefix("1201",tblJurnal[Kredit],nrPeriodeAwal,nrPeriodeAkhir)` | `=_BalanceByPrefix("1201",nrPeriodeAkhir)` |
| Bangunan | ... | ... | ... | ... |
| Kendaraan | ... | ... | ... | ... |
| Peralatan | ... | ... | ... | ... |
| Inventaris | ... | ... | ... | ... |
| **Total Harga Perolehan** | sum | sum | sum | sum |
| Akm. Penyusutan | `=_BalanceByPrefix("121",nrPeriodeAwal-1)` | `=_NetCK("121","Kredit",nrPeriodeAwal,nrPeriodeAkhir)` | manual | `=_BalanceByPrefix("121",nrPeriodeAkhir)` |
| **Aset Tetap (neto)** | selisih | | | selisih |

### CALK-11 — Liabilitas Jangka Pendek (non-pajak)

Tabel: `2101, 2102, 2103, 2108, 2109`.

### CALK-12 — Hutang Pajak

Tabel rinci per jenis pajak: PPh 21, 23, 25/29, PPN.

```excel
B?: =FILTER(tblCOA[Kode], (LEFT(tblCOA[Kode],3)="210")*(tblCOA[Level]=4)*(NOT(ISERROR(SEARCH("Pajak",tblCOA[Nama])))))
```

### CALK-13 — Liabilitas Jangka Panjang

Tabel: `2201..2203`.

### CALK-14 — Ekuitas

**Tabel pergerakan modal:**
| Komponen | Saldo Awal | + Penambahan | - Pengurangan | Saldo Akhir |
|---|---|---|---|---|
| Modal Disetor | ... | ... | ... | ... |
| Tambahan Modal | ... | ... | ... | ... |
| Saldo Laba Ditahan | ... | ... | ... | ... |
| Laba Tahun Berjalan | 0 | `='5_LABA_RUGI'!D26` | 0 | `='5_LABA_RUGI'!D26` |
| (Prive / Dividen) | ... | ... | ... | ... |
| **Total Ekuitas** | sum | | | sum |

### CALK-15 — Aktivitas Operasi (Detail Penyesuaian Arus Kas)

Tabel mengulang sheet `7_ARUS_KAS` baris 9-18 untuk konteks audit.

### CALK-16 — Aktivitas Investasi

Tabel mengulang sheet `7_ARUS_KAS` baris 21-23 + naratif aset yang dibeli/dijual.

### CALK-17 — Aktivitas Pendanaan

Tabel mengulang sheet `7_ARUS_KAS` baris 27-29.

### CALK-18 — Pihak Berelasi

**Naratif** (sepenuhnya manual): daftar entitas berelasi & saldo transaksi material.
Boleh tambahkan tabel manual berisi pihak, jenis transaksi, dan saldo.

---

## 5. Cross-Reference Dua Arah

### 5.1 Dari LR/Neraca → CALK (forward link)

Sudah dibuat di Dok. 04: cell di kolom Note adalah `HYPERLINK("#A_CALK1","CALK-1")`.

### 5.2 Dari CALK → LR/Neraca (back link)

Di akhir setiap section CALK, beri:
```excel
=HYPERLINK("#A_LR_Pendapatan","◂ Kembali ke Laba Rugi")
```

Buat named range:
| Named Range | Refers to |
|---|---|
| `A_LR_Pendapatan` | `='5_LABA_RUGI'!$B$8` |
| `A_LR_HPP` | `='5_LABA_RUGI'!$B$13` |
| `A_LR_BebanOp` | `='5_LABA_RUGI'!$B$16` |
| `A_NR_Aset` | `='6_NERACA'!$B$8` |
| `A_NR_Liab` | `='6_NERACA'!$G$8` |
| `A_NR_Ekuitas` | `='6_NERACA'!$G$23` |
| ... | ... |

### 5.3 Cross-check (audit-friendly) — opsional

Di bawah tiap tabel rincian CALK, tampilkan **cross-check angka** dengan baris LR/Neraca yang dirujuk:

```excel
="Total di atas = " & TEXT(SUM(D12#),"#,##0") &
 " ≟ Laba Rugi baris Penjualan Bersih = " & TEXT('5_LABA_RUGI'!D11,"#,##0") &
 IF(ROUND(SUM(D12#)-'5_LABA_RUGI'!D11,2)=0, "  ✓ MATCH", "  ✗ MISMATCH")
```

> Auditor langsung tahu jika ada inkonsistensi antara LR & CALK. Sangat menghemat
> waktu Q&A audit.

---

## 6. Naratif Semi-Otomatis (Bonus)

Kebijakan akuntansi sebagian besar manual, tapi beberapa angka **bisa diformulakan**:

```excel
="Total aset perusahaan per " & TEXT(nrPeriodeAkhir,"dd mmmm yyyy") &
 " sebesar " & TEXT('6_NERACA'!D21,"#,##0") &
 " atau meningkat " & TEXT(('6_NERACA'!D21-'6_NERACA'!E21)/'6_NERACA'!E21,"0.0%") &
 " dibandingkan periode sebelumnya."
```

Hasil: *"Total aset perusahaan per 31 Mei 2026 sebesar 1,200,000 atau meningkat 4.2% dibandingkan periode sebelumnya."*

---

## 7. Pencetakan & Export PDF

1. **Page Setup** sheet `8_CALK`:
   - Orientation: Portrait
   - Scaling: Fit to 1 page wide
   - Margins: Normal
   - Header: `&"Segoe UI,Bold"&12 &[Nama Entitas] - CALK`
   - Footer: `Halaman &P dari &N    Cetak: &D &T    Versi: &"&V"`

2. **Page break** manual di antara setiap CALK section (insert page break di row gap).

3. **Print Area**: pilih semua section yang aktif → Page Layout → Print Area.

4. **Repeat header**: jika ada tabel panjang, set "Rows to repeat at top" agar header tabel ikut tercetak di setiap halaman.

5. **Export PDF**: File → Save As → PDF; centang "Selection: Active Sheet(s)".

---

## 8. Best Practice Audit

1. **Numbering konsisten**: jangan ubah nomor CALK setelah laporan keluar — auditor akan menggunakan referensi ini.
2. **Versioning**: simpan PDF setiap kali laporan dirilis ke auditor (`CALK_v1.pdf`, `CALK_v2.pdf`).
3. **Lock formula**: sheet `8_CALK` di-protect kecuali cell narasi.
4. **Color code**: cell yang berisi formula otomatis → **biru tipis** (background); cell narasi manual → **putih**. Auditor jadi tahu mana angka yang berasal dari sistem.
5. **Sign-off cell**: tambahkan area di akhir CALK untuk tanda tangan disiapkan/direview/disetujui (3 nama, 3 tanggal).

---

## 9. Checklist Final CALK

- [ ] Semua 18 section sudah ada (atau dihilangkan secara sadar untuk entitas kecil).
- [ ] Setiap section punya named range `A_CALK#`.
- [ ] Hyperlink dari LR & Neraca ke CALK berfungsi.
- [ ] Hyperlink balik dari CALK ke LR/Neraca berfungsi.
- [ ] Total tabel rincian = angka di laporan utama (cross-check formula).
- [ ] Naratif kebijakan akuntansi sudah disesuaikan dengan industri perusahaan.
- [ ] Page break & print area sudah diatur.
- [ ] Sign-off cell sudah ada di akhir.
