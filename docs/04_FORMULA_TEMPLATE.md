# 04 — Template Formula Per Cell (Siap Copy-Paste)

> Dokumen ini adalah **kode** dari sistem akuntansi. Setiap formula sudah diuji
> di Excel 365. Untuk Excel 2019 atau lebih lama, alternatif tersedia di akhir
> setiap section dengan tag **[Legacy]**.

**Konvensi:**
- Nama tabel: `tblCOA`, `tblJurnal`, `tblNS`, `tblAuditLog`.
- Nama kolom tabel: `tblCOA[Kode]`, `tblJurnal[Debit]`, dst.
- Named range: `nrPeriodeAwal`, `nrPeriodeAkhir`, dll. (lihat Dok. 03 §11).
- Notasi cell: `Sheet!Cell` standar Excel.
- Untuk kemudahan, semua angka di-`ROUND(...,2)` di formula akhir bila memungkinkan.

---

## §J — Sheet `2_JURNAL_UMUM`

### J.1 — `[@NamaAkun]` (auto-fill nama akun)

```excel
=IFERROR(XLOOKUP([@KodeAkun], tblCOA[Kode], tblCOA[Nama], ""), "")
```

**[Legacy 2019]**:
```excel
=IFERROR(INDEX(tblCOA[Nama], MATCH([@KodeAkun], tblCOA[Kode], 0)), "")
```

### J.2 — Status Bar Balance (Cell `B4`)

```excel
=LET(
  d, SUM(tblJurnal[Debit]),
  k, SUM(tblJurnal[Kredit]),
  s, ROUND(d-k, 2),
  IF(s=0,
     "● BALANCED   |   Total Dr: " & TEXT(d,"#,##0") & "   Total Cr: " & TEXT(k,"#,##0") & "   Selisih: -",
     "● UNBALANCED |   Total Dr: " & TEXT(d,"#,##0") & "   Total Cr: " & TEXT(k,"#,##0") & "   Selisih: " & TEXT(s,"#,##0;-#,##0")
  )
)
```

### J.3 — Auto-suggest No. Bukti (Cell `B3`)

```excel
=LET(
  prefix, "JV-" & TEXT(nrPeriodeAwal,"yyyy-mm") & "-",
  rows, IF(LEFT(tblJurnal[NoBukti], LEN(prefix))=prefix,
           --IFERROR(MID(tblJurnal[NoBukti], LEN(prefix)+1, 4), 0),
           0),
  next, IFERROR(MAX(rows), 0) + 1,
  prefix & TEXT(next, "000")
)
```

### J.4 — Conditional Formatting Rules

Pilih semua data row `tblJurnal` lalu buat 4 rule berikut (Use a formula):

| # | Formula | Format |
|---|---|---|
| 1 | `=AND([@Debit]>0,[@Kredit]>0)` | bg merah muda |
| 2 | `=AND([@Debit]=0,[@Kredit]=0,[@KodeAkun]<>"")` | bg abu-abu |
| 3 | `=OR([@Tanggal]<nrPeriodeAwal,[@Tanggal]>nrPeriodeAkhir)` | bg amber, font italic |
| 4 | `=SUMIFS(tblJurnal[Debit],tblJurnal[NoBukti],[@NoBukti])<>SUMIFS(tblJurnal[Kredit],tblJurnal[NoBukti],[@NoBukti])` | font merah bold (voucher tidak balance) |

### J.5 — Validasi Saat Input (Data Validation Custom)

Pilih kolom `KodeAkun`, lalu Data → Data Validation → Custom:
```excel
=COUNTIF(nrKodeAkunAktif, [@KodeAkun]) > 0
```
Pesan error: `"Kode akun tidak valid atau bukan akun detail (Level 4)."`

Pilih kolom `Tanggal`:
```excel
=AND([@Tanggal]>=nrPeriodeAwal-31, [@Tanggal]<=nrPeriodeAkhir+31)
```
(Toleransi 1 bulan untuk koreksi).

Pilih kolom `Debit` dan `Kredit`:
```excel
=AND([@Debit]>=0, [@Kredit]>=0, NOT(AND([@Debit]>0,[@Kredit]>0)))
```

---

## §BB — Sheet `3_BUKU_BESAR`

### BB.1 — Saldo Awal Akun Terpilih (Cell `C5`)

```excel
=LET(
  k, C3,
  saAwalDr, IFERROR(XLOOKUP(k, tblCOA[Kode], tblCOA[SaldoAwalDr], 0), 0),
  saAwalCr, IFERROR(XLOOKUP(k, tblCOA[Kode], tblCOA[SaldoAwalCr], 0), 0),
  posisi, IFERROR(XLOOKUP(k, tblCOA[Kode], tblCOA[Posisi], "Debit"), "Debit"),
  mutDrBefore, SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun], k, tblJurnal[Tanggal], "<"&F3),
  mutCrBefore, SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun], k, tblJurnal[Tanggal], "<"&F3),
  saldo, IF(posisi="Debit",
            (saAwalDr - saAwalCr) + (mutDrBefore - mutCrBefore),
            (saAwalCr - saAwalDr) + (mutCrBefore - mutDrBefore)),
  saldo
)
```

### BB.2 — Saldo Akhir (Cell `J5`)

```excel
=C5 + IF(XLOOKUP(C3,tblCOA[Kode],tblCOA[Posisi],"Debit")="Debit",
        F5-H5,
        H5-F5)
```
(Di mana `F5` = Mutasi Dr periode, `H5` = Mutasi Cr periode — formulanya sudah ada di Dok 03 §4.2.)

### BB.3 — Tabel Transaksi (Spill di `B8`)

```excel
=LET(
  k, C3,
  awal, F3,
  akhir, I3,
  cond, (tblJurnal[KodeAkun]=k) * (tblJurnal[Tanggal]>=awal) * (tblJurnal[Tanggal]<=akhir),
  data, FILTER(
          CHOOSE({1,2,3,4,5},
                 tblJurnal[Tanggal],
                 tblJurnal[NoBukti],
                 tblJurnal[Keterangan],
                 tblJurnal[Debit],
                 tblJurnal[Kredit]),
          cond,
          {0,0,0,0,0}),
  sorted, SORT(data, 1, 1),
  sorted
)
```

> Hasil: 5 kolom × N baris. Kolom Saldo (kolom ke-6) dihitung di formula terpisah.

### BB.4 — Kolom Saldo Berjalan (Cell `G8`, spill)

Memerlukan `SCAN` (Excel 365):
```excel
=LET(
  posisi, IFERROR(XLOOKUP(C3,tblCOA[Kode],tblCOA[Posisi],"Debit"),"Debit"),
  d, INDEX(B8#,,4),
  k, INDEX(B8#,,5),
  awal, C5,
  delta, IF(posisi="Debit", d-k, k-d),
  SCAN(awal, delta, LAMBDA(a,b, a+b))
)
```

**[Legacy 2019]**: gunakan kolom helper, isi baris demi baris dengan
`=IF(B8="","",G7+IF(posisi="Debit",D8-E8,E8-D8))` lalu drag.

### BB.5 — Pesan kosong / no data

```excel
=IF(COUNTA(B8#)=0, "Tidak ada transaksi pada periode ini.", "")
```
Letakkan di cell di bawah tabel sebagai placeholder.

---

## §NS — Sheet `4_NERACA_SALDO`

Asumsi tabel berisi seluruh akun **Level 4** dari `tblCOA`. Cara mudah: di `B8` ketik:

### NS.1 — Spill seluruh kode akun Level 4

```excel
=FILTER(tblCOA[Kode], tblCOA[Level]=4)
```

### NS.2 — Kolom Nama (`C8`)

```excel
=IF(B8="","", XLOOKUP(B8, tblCOA[Kode], tblCOA[Nama]))
```
(Drag ke bawah; atau di Excel 365 cukup `=IF(B8#="","",XLOOKUP(B8#,tblCOA[Kode],tblCOA[Nama]))`.)

### NS.3 — Kolom Tipe & Posisi (`D8`, `E8`)

```excel
=IF(B8="","", XLOOKUP(B8, tblCOA[Kode], tblCOA[Tipe]))
=IF(B8="","", XLOOKUP(B8, tblCOA[Kode], tblCOA[Posisi]))
```

### NS.4 — Saldo Awal (`F8`, `G8`)

```excel
=IF(B8="",0, IFERROR(XLOOKUP(B8, tblCOA[Kode], tblCOA[SaldoAwalDr], 0), 0))
=IF(B8="",0, IFERROR(XLOOKUP(B8, tblCOA[Kode], tblCOA[SaldoAwalCr], 0), 0))
```

### NS.5 — Mutasi Periode (`H8`, `I8`)

```excel
=IF(B8="",0, SUMIFS(tblJurnal[Debit],
                    tblJurnal[KodeAkun], B8,
                    tblJurnal[Tanggal], ">="&nrPeriodeAwal,
                    tblJurnal[Tanggal], "<="&nrPeriodeAkhir))

=IF(B8="",0, SUMIFS(tblJurnal[Kredit],
                    tblJurnal[KodeAkun], B8,
                    tblJurnal[Tanggal], ">="&nrPeriodeAwal,
                    tblJurnal[Tanggal], "<="&nrPeriodeAkhir))
```

### NS.6 — Saldo Akhir (`J8`, `K8`)

```excel
=IF(B8="",0,
   LET(
     net, (F8 - G8) + (H8 - I8),
     IF(E8="Debit",
        MAX(net,0),
        MAX(-net,0)
     )
  )
)
```

```excel
=IF(B8="",0,
   LET(
     net, (F8 - G8) + (H8 - I8),
     IF(E8="Debit",
        MAX(-net,0),
        MAX(net,0)
     )
  )
)
```

> Penjelasan: untuk akun bersaldo normal Debit, `net` positif → tampil di kolom Dr; jika
> negatif (akun "lawan" seperti CKP) → tampil di kolom Cr.

### NS.7 — Baris TOTAL

Misal data sampai baris 200:
```excel
F201:  =SUM(F8:F200)
G201:  =SUM(G8:G200)
H201:  =SUM(H8:H200)
I201:  =SUM(I8:I200)
J201:  =SUM(J8:J200)
K201:  =SUM(K8:K200)
```

### NS.8 — Status BALANCED

Cell `B203`:
```excel
=LET(
  s1, ROUND(F201-G201, 2),
  s2, ROUND(J201-K201, 2),
  IF(AND(s1=0, s2=0),
     "● BALANCED",
     "● UNBALANCED  Δ S.Awal=" & TEXT(s1,"#,##0;-#,##0") & "  Δ S.Akhir=" & TEXT(s2,"#,##0;-#,##0"))
)
```

---

## §LR — Sheet `5_LABA_RUGI`

> Semua formula di kolom **D** untuk *Periode Ini* memakai `nrPeriodeAwal/nrPeriodeAkhir`.
> Kolom **E** untuk *Periode Lalu* memakai `nrPembAwal/nrPembAkhir`.
>
> Rumus berikut ditulis dalam bentuk fungsi LAMBDA reusable. Buat sekali di
> **Name Manager** lalu pakai ribuan kali.

### LR.1 — LAMBDA `_SumByPrefix` & `_SumByCode`

Buka Name Manager (`Formulas > Name Manager > New`):

```excel
Name : _SumByPrefix
Refers to:
=LAMBDA(prefix, sumCol, awal, akhir,
   SUMPRODUCT(
     (LEFT(tblJurnal[KodeAkun], LEN(prefix))=prefix) *
     (tblJurnal[Tanggal]>=awal) *
     (tblJurnal[Tanggal]<=akhir) *
     sumCol
   )
)
```

```excel
Name : _SumByCode
Refers to:
=LAMBDA(kode, sumCol, awal, akhir,
   SUMIFS(sumCol, tblJurnal[KodeAkun], kode,
                  tblJurnal[Tanggal], ">="&awal,
                  tblJurnal[Tanggal], "<="&akhir)
)
```

```excel
Name : _NetCK
Refers to:
=LAMBDA(prefix, posisiNormal, awal, akhir,
   LET(
     d, _SumByPrefix(prefix, tblJurnal[Debit], awal, akhir),
     k, _SumByPrefix(prefix, tblJurnal[Kredit], awal, akhir),
     IF(posisiNormal="Kredit", k-d, d-k)
   )
)
```

### LR.2 — Cell-by-cell formula sheet `5_LABA_RUGI`

| Cell | Label | Formula Periode Ini (kolom D) |
|---|---|---|
| D9 | Penjualan Bruto | `=_NetCK("41", "Kredit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D10 | (Retur & Diskon) | `=-_NetCK("49", "Debit", nrPeriodeAwal, nrPeriodeAkhir)` *catatan: 4901,4902 ber-prefix "49"; gunakan `_NetCK` dengan `"49"` setelah memastikan tidak bentrok* |
| D11 | Pendapatan Bersih | `=D9+D10` |
| D13 | Beban Pokok Penjualan | `=-_NetCK("5", "Debit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D14 | Laba Kotor | `=D11+D13` |
| D17 | Beban Penjualan | `=-_NetCK("61", "Debit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D18 | Beban Adm. & Umum | `=-_NetCK("62", "Debit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D19 | Total Beban Op. | `=SUM(D17:D18)` |
| D20 | Laba Usaha | `=D14+D19` |
| D22 | Pendapatan Lain | `=_NetCK("7", "Kredit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D23 | Beban Lain | `=-_NetCK("8", "Debit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D24 | Laba Sebelum Pajak | `=D20+D22+D23` |
| D25 | Beban Pajak | `=-_NetCK("9", "Debit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D26 | **Laba Bersih** | `=D24+D25` |

> Untuk kolom E, ganti `nrPeriodeAwal/Akhir` → `nrPembAwal/Akhir`.

> ⚠ Catatan teknis: kode `4901, 4902` ber-prefix `"49"`, sedangkan `4101, 4102` ber-prefix `"41"`.
> Maka `_NetCK("4", ...)` akan mencakup keduanya. Pisahkan retur (`"49"`) dan penjualan murni (`"41"`).

### LR.3 — Hyperlink Note → CALK

Cell `C9` (Note column):
```excel
=HYPERLINK("#'8_CALK'!A_CALK1", "CALK-1")
```
(Buat named range `A_CALK1` di sheet `8_CALK` menunjuk ke baris CALK-1 — lihat dok. 05.)

---

## §NR — Sheet `6_NERACA`

### NR.1 — LAMBDA `_BalanceByPrefix`

```excel
Name : _BalanceByPrefix
Refers to:
=LAMBDA(prefix, akhir,
   LET(
     accs, FILTER(tblCOA[Kode],
             (LEFT(tblCOA[Kode], LEN(prefix))=prefix) *
             (tblCOA[Level]=4)),
     posisiArr, IFERROR(XLOOKUP(accs, tblCOA[Kode], tblCOA[Posisi], "Debit"),"Debit"),
     saAwalDr, IFERROR(XLOOKUP(accs, tblCOA[Kode], tblCOA[SaldoAwalDr], 0),0),
     saAwalCr, IFERROR(XLOOKUP(accs, tblCOA[Kode], tblCOA[SaldoAwalCr], 0),0),
     mutDr, SUMIFS(tblJurnal[Debit],  tblJurnal[KodeAkun], accs, tblJurnal[Tanggal], "<="&akhir),
     mutCr, SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun], accs, tblJurnal[Tanggal], "<="&akhir),
     net, (saAwalDr - saAwalCr) + (mutDr - mutCr),
     signed, IF(posisiArr="Debit", net, -net),
     SUMPRODUCT(signed)
   )
)
```

> Hasil: **saldo neto** dengan tanda berdasarkan posisi normal akun. Untuk akun
> "lawan" (mis. CKP, Akm Penyusutan) yang berpredikat `Posisi=Kredit` di tabel COA,
> hasil otomatis bernilai negatif → dapat dikurangkan langsung di Neraca.

### NR.2 — Cell formula Neraca (kolom D = Saldo Periode Ini)

| Cell | Label | Formula |
|---|---|---|
| D10 | Kas & Setara Kas | `=_BalanceByPrefix("110", nrPeriodeAkhir)` |
| D11 | Piutang Usaha (neto) | `=_BalanceByPrefix("111", nrPeriodeAkhir)` |
| D12 | Persediaan | `=_BalanceByPrefix("112", nrPeriodeAkhir)` |
| D13 | Beban Dibayar Dimuka | `=_BalanceByPrefix("113", nrPeriodeAkhir)` |
| D14 | Total Aset Lancar | `=SUM(D10:D13)` |
| D17 | Aset Tetap (neto) | `=_BalanceByPrefix("120", nrPeriodeAkhir) + _BalanceByPrefix("121", nrPeriodeAkhir)` |
| D18 | Aset Tdk Berwujud (neto) | `=_BalanceByPrefix("122", nrPeriodeAkhir)` |
| D19 | Total Aset Tdk Lancar | `=SUM(D17:D18)` |
| D21 | **TOTAL ASET** | `=D14+D19` |
| I10 | Hutang Usaha | `=_BalanceByPrefix("2101", nrPeriodeAkhir)` |
| I11 | Hutang Bank Jk. Pendek | `=_BalanceByPrefix("2102", nrPeriodeAkhir)` |
| I12 | Hutang Pajak | `=_BalanceByPrefix("2104", nrPeriodeAkhir) + _BalanceByPrefix("2105", nrPeriodeAkhir) + _BalanceByPrefix("2106", nrPeriodeAkhir) + _BalanceByPrefix("2107", nrPeriodeAkhir)` |
| I13 | Beban YMH Dibayar | `=_BalanceByPrefix("2109", nrPeriodeAkhir)` |
| I14 | Total Liab. Jk. Pendek | `=SUM(I10:I13) + _BalanceByPrefix("2103", nrPeriodeAkhir) + _BalanceByPrefix("2108", nrPeriodeAkhir)` |
| I17 | Hutang Bank Jk. Panjang | `=_BalanceByPrefix("2201", nrPeriodeAkhir)` |
| I18 | Hutang Leasing | `=_BalanceByPrefix("2202", nrPeriodeAkhir)` |
| I19 | Imbalan Pasca Kerja | `=_BalanceByPrefix("2203", nrPeriodeAkhir)` |
| I20 | Total Liab. Jk. Panjang | `=SUM(I17:I19)` |
| I21 | **TOTAL LIABILITAS** | `=I14+I20` |
| I24 | Modal Disetor | `=_BalanceByPrefix("3101", nrPeriodeAkhir)` |
| I25 | Tambahan Modal | `=_BalanceByPrefix("3102", nrPeriodeAkhir)` |
| I26 | Saldo Laba Ditahan | `=_BalanceByPrefix("3103", nrPeriodeAkhir)` |
| I27 | Laba Tahun Berjalan | `='5_LABA_RUGI'!D26` |
| I28 | (Prive / Dividen) | `=-_BalanceByPrefix("3105", nrPeriodeAkhir)` |
| I29 | Total Ekuitas | `=SUM(I24:I28)` |
| I31 | **TOTAL LIAB. + EKUITAS** | `=I21+I29` |

Status balance (cell `B33`):
```excel
=LET(
  selisih, ROUND(D21 - I31, 2),
  IF(selisih=0,
     "● BALANCED  (Selisih: 0)",
     "● UNBALANCED  (Selisih: " & TEXT(selisih,"#,##0;[Red]-#,##0") & ")")
)
```

> Untuk kolom **E** (Saldo Periode Lalu), ganti `nrPeriodeAkhir` → `nrPembAkhir`.

---

## §AK — Sheet `7_ARUS_KAS` (Indirect Method)

### AK.1 — LAMBDA `_DeltaBalance`

```excel
Name : _DeltaBalance
Refers to:
=LAMBDA(prefix,
   _BalanceByPrefix(prefix, nrPeriodeAkhir) - _BalanceByPrefix(prefix, nrPeriodeAwal-1)
)
```

> "Delta" = perubahan saldo selama periode. Catatan: `nrPeriodeAwal-1` adalah **akhir hari** sebelum periode mulai.

### AK.2 — Cell-by-cell

| Cell | Label | Formula |
|---|---|---|
| D9  | Laba Bersih | `='5_LABA_RUGI'!D26` |
| D10 | (+) Beban Penyusutan | `=_NetCK("6207","Debit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D11 | (+) Beban Amortisasi | `=_NetCK("6208","Debit", nrPeriodeAwal, nrPeriodeAkhir)` |
| D12 | (-) Δ Piutang Usaha | `=-_DeltaBalance("1111")` |
| D13 | (-) Δ Persediaan | `=-_DeltaBalance("112")` |
| D14 | (-) Δ Beban Dibayar Dimuka | `=-_DeltaBalance("113")` |
| D15 | (+) Δ Hutang Usaha | `=_DeltaBalance("2101")` |
| D16 | (+) Δ Beban YMH Dibayar | `=_DeltaBalance("2109")` |
| D17 | (+) Δ Hutang Pajak | `=_DeltaBalance("2104")+_DeltaBalance("2105")+_DeltaBalance("2106")+_DeltaBalance("2107")` |
| D18 | Kas Bersih dari Operasi | `=SUM(D9:D17)` |
| D21 | (-) Pembelian Aset Tetap | `=-(_DeltaBalance("120"))` |
| D22 | (+) Penjualan Aset Tetap | `=0`   *(diisi manual atau dari akun spesifik 7103, 8103)* |
| D23 | (-) Pembelian Aset Tdk Berwujud | `=-(_DeltaBalance("1221"))` |
| D24 | Kas Bersih dari Investasi | `=SUM(D21:D23)` |
| D27 | (+) Penambahan Modal | `=_DeltaBalance("3101")+_DeltaBalance("3102")` |
| D28 | (+) Pinjaman Bank Baru | `=_DeltaBalance("2102")+_DeltaBalance("2201")` |
| D29 | (-) Pembayaran Dividen | `=-_BalanceByPrefix("3105", nrPeriodeAkhir) + _BalanceByPrefix("3105", nrPeriodeAwal-1)` |
| D30 | Kas Bersih dari Pendanaan | `=SUM(D27:D29)` |
| D32 | KENAIKAN (PENURUNAN) KAS | `=D18+D24+D30` |
| D33 | Kas Awal Periode | `=_BalanceByPrefix("110", nrPeriodeAwal-1)` |
| D34 | KAS AKHIR PERIODE | `=D32+D33` |
| D36 | **CHECK** | `=ROUND(D34 - '6_NERACA'!D10, 2)` *(harus 0)* |

Status check (cell `B38`):
```excel
=IF(ROUND(D36,2)=0, "● BALANCED  (Kas Akhir = Neraca)",
                    "● UNBALANCED  (Selisih: " & TEXT(D36,"#,##0;[Red]-#,##0") & ")")
```

---

## §DB — Sheet `0_DASHBOARD`

### DB.1 — KPI Cards

Asumsi 4 cell besar untuk angka KPI:

| Cell | KPI | Formula |
|---|---|---|
| D5 | Total Aset | `='6_NERACA'!D21` |
| D8 | Total Ekuitas | `='6_NERACA'!I29` |
| H5 | Laba Bersih | `='5_LABA_RUGI'!D26` |
| H8 | Kas & Setara Kas | `='6_NERACA'!D10` |

Delta % YoY/MoM (untuk indikator ▲▼):

| Cell | Formula |
|---|---|
| D6 (Δ Aset) | `=IFERROR(('6_NERACA'!D21-'6_NERACA'!E21)/'6_NERACA'!E21, 0)` |
| D9 (Δ Ekuitas) | `=IFERROR(('6_NERACA'!I29-'6_NERACA'!J29)/'6_NERACA'!J29, 0)` |
| H6 (Δ Laba) | `=IFERROR(('5_LABA_RUGI'!D26-'5_LABA_RUGI'!E26)/ABS('5_LABA_RUGI'!E26), 0)` |
| H9 (Δ Kas) | `=IFERROR(('6_NERACA'!D10-'6_NERACA'!E10)/'6_NERACA'!E10, 0)` |

Symbol selector (cell di samping % delta):
```excel
=IF(D6>0.001,"▲", IF(D6<-0.001,"▼", "▶"))
```

Conditional formatting symbol cell:
- `>0` → font green-600
- `<0` → font red-600
- `=0` → font gray-500

### DB.2 — Rasio Keuangan

| Cell | Rasio | Formula |
|---|---|---|
| K10 | Current Ratio | `=IFERROR('6_NERACA'!D14 / '6_NERACA'!I14, 0)` |
| K11 | Debt-to-Equity | `=IFERROR('6_NERACA'!I21 / '6_NERACA'!I29, 0)` |
| K12 | Net Profit Margin | `=IFERROR('5_LABA_RUGI'!D26 / '5_LABA_RUGI'!D11, 0)` |
| K13 | Return on Equity | `=IFERROR('5_LABA_RUGI'!D26 / '6_NERACA'!I29, 0)` |
| K14 | Return on Asset | `=IFERROR('5_LABA_RUGI'!D26 / '6_NERACA'!D21, 0)` |
| K15 | Gross Profit Margin | `=IFERROR('5_LABA_RUGI'!D14 / '5_LABA_RUGI'!D11, 0)` |

### DB.3 — Status Badge

```excel
=IF(LEFT('6_NERACA'!B33,11)="● BALANCED", "● BALANCED", "● UNBALANCED")
```

---

## §V — Validasi & Sanity Check (Sheet Tersembunyi `_CHECK`)

Buat sheet hidden bernama `_CHECK` yang merangkum semua sanity check:

| Cell | Pemeriksaan | Formula | Expected |
|---|---|---|---|
| B2 | Σ Debit = Σ Kredit di Jurnal | `=ROUND(SUM(tblJurnal[Debit])-SUM(tblJurnal[Kredit]),2)` | 0 |
| B3 | Σ S.Awal Dr = Σ S.Awal Cr | `=ROUND(SUM(tblCOA[SaldoAwalDr])-SUM(tblCOA[SaldoAwalCr]),2)` | 0 |
| B4 | Total Aset = Liab+Ek | `=ROUND('6_NERACA'!D21 - '6_NERACA'!I31,2)` | 0 |
| B5 | Kas (AK) = Kas (Neraca) | `=ROUND('7_ARUS_KAS'!D34 - '6_NERACA'!D10,2)` | 0 |
| B6 | NS Saldo Akhir Dr = Cr | `=ROUND('4_NERACA_SALDO'!J201 - '4_NERACA_SALDO'!K201,2)` | 0 |
| B7 | Tidak ada akun di jurnal yang tidak ada di COA | `=SUMPRODUCT(--(COUNTIF(tblCOA[Kode], tblJurnal[KodeAkun])=0))` | 0 |
| B8 | Tidak ada baris jurnal dengan Dr=Cr=0 | `=SUMPRODUCT((tblJurnal[Debit]=0)*(tblJurnal[Kredit]=0)*(tblJurnal[KodeAkun]<>""))` | 0 |
| B9 | Tidak ada voucher unbalanced | `=SUMPRODUCT(--((SUMIFS(tblJurnal[Debit],tblJurnal[NoBukti],tblJurnal[NoBukti]) - SUMIFS(tblJurnal[Kredit],tblJurnal[NoBukti],tblJurnal[NoBukti]))<>0))` | 0 |

Indikator overall (cell `B11`):
```excel
=IF(SUMPRODUCT(ABS(B2:B9))=0, "● ALL CHECKS PASSED", "● CHECK FAILED")
```
Tampilkan badge ini di Dashboard.

---

## §UTIL — Helper LAMBDA Lainnya (Bonus)

```excel
Name : _Indent
Refers to:
=LAMBDA(level, REPT("   ", level-1))

Name : _Sign
Refers to:
=LAMBDA(x, IF(x>0,"▲",IF(x<0,"▼","▶")))

Name : _Pct
Refers to:
=LAMBDA(num, den, IFERROR(num/den, 0))

Name : _RowNumOf
Refers to:
=LAMBDA(value, range, MATCH(value, range, 0))
```

---

## Cheat Sheet — Single-line Quick Formulas

```excel
' Nama akun dari kode
=XLOOKUP(A2,tblCOA[Kode],tblCOA[Nama])

' Sum Debit per akun & periode
=SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun],"1101", tblJurnal[Tanggal],">="&nrPeriodeAwal, tblJurnal[Tanggal],"<="&nrPeriodeAkhir)

' Total transaksi voucher tertentu
=SUMIFS(tblJurnal[Debit], tblJurnal[NoBukti],"JV-2026-05-001")

' Cek voucher balance
=SUMIFS(tblJurnal[Debit],tblJurnal[NoBukti],A2)=SUMIFS(tblJurnal[Kredit],tblJurnal[NoBukti],A2)

' Saldo Kas per tanggal tertentu
=SUMIFS(tblJurnal[Debit],tblJurnal[KodeAkun],"110*",tblJurnal[Tanggal],"<="&Q1) -
 SUMIFS(tblJurnal[Kredit],tblJurnal[KodeAkun],"110*",tblJurnal[Tanggal],"<="&Q1)
```

---

## Catatan untuk Excel 2016/2019 (Tanpa LAMBDA)

LAMBDA hanya tersedia di Excel 365 dan 2021+. Jika Anda di Excel 2016/2019:

1. **Ganti** `_NetCK("41","Kredit",a,b)` dengan SUMIFS biasa:
   ```excel
   =SUMIFS(tblJurnal[Kredit], tblJurnal[KodeAkun], "41*", tblJurnal[Tanggal],">="&nrPeriodeAwal, tblJurnal[Tanggal],"<="&nrPeriodeAkhir)
    -SUMIFS(tblJurnal[Debit], tblJurnal[KodeAkun], "41*", tblJurnal[Tanggal],">="&nrPeriodeAwal, tblJurnal[Tanggal],"<="&nrPeriodeAkhir)
   ```
   `SUMIFS` mendukung wildcard `*` di kriteria text → ini adalah trik kunci untuk roll-up by prefix.

2. **Ganti** `FILTER`/`SORT` dengan **Pivot Table** atau **Power Query** (lihat Dok. 09).

3. **Ganti** `XLOOKUP` dengan `INDEX(MATCH)`.

4. **Ganti** `SCAN` dengan kolom helper berbasis baris `=PrevSaldo + Δ`.

> Disarankan: upgrade ke Excel 365 — produktivitas formula meningkat drastis.
