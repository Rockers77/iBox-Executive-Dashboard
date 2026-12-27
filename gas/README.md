# iBox Business Intelligence Dashboard — Revision 4 (UI/UX only)

Revision 4 hanya memperbarui antarmuka. **Code.gs dan seluruh kalkulasi/data API dipertahankan tanpa perubahan.** Tema dark mode hitam-ungu, navigasi, serta alur fitur yang sudah ada tetap digunakan.

Perubahan UI mencakup badge cut-off periode, label GAP Proyeksi yang lebih tegas, peningkatan kontras/ukuran teks, pembeda chart tren dan komposisi, crop/fallback foto Staff, indikator unmatched SKU, tabel ringkas Low DOS dan Slow moving, tooltip titik 0% Payment, serta tombol Export CSV/PDF dan Copy Closing.

Tombol PDF menggunakan dialog cetak browser: pilih **Save as PDF**. Tabel Low DOS dan Slow moving menampilkan hasil dari 30 baris yang sedang ditampilkan pada halaman Stock; keterangan ini ditampilkan agar cakupannya jelas. Export CSV berisi ringkasan dan seri grafik yang sudah tersedia pada dashboard, bukan ekspor seluruh raw data spreadsheet.

---

# iBox Business Intelligence Dashboard — Revised Source

Project Google Apps Script Web App yang dikembangkan dari source code existing. Backend tetap memakai Google Apps Script, database tetap Google Sheets, dan frontend tetap HTML/CSS/Vanilla JavaScript dengan Chart.js, GSAP, Lucide, DM Sans, dan Manrope.

## File project

Buat/update file berikut di project Google Apps Script dengan nama persis seperti ini:

- `Code.gs`
- `Index.html`
- `Styles.html`
- `Scripts.html`
- `Dashboard.html`
- `Summary.html`
- `Staff.html`
- `Breakdown.html`
- `Payment.html`
- `Stock.html` **(baru)**
- `Target.html` **(baru)**
- `About.html` **(baru)**
- `Unavailable.html`
- `Components.html`
- `appsscript.json` (project manifest, bila dikelola melalui manifest)

## Spreadsheet source

- Spreadsheet: **Dashboard 2**
- Spreadsheet ID: `1oOqQJw0H3hk3Za1bTrgevljFBx2BGJWWjJXVZfJzZJQ`
- Time zone: `Asia/Makassar`
- Sheet yang digunakan: `Data Sales`, `Data Payment`, `Breakdown`, `Stock`, `Target`, dan `Staff`.

### Integrasi yang sudah dibuat

- **Data Sales**: sumber sales, gross/SRP, quantity, transaksi unik POS, ranking staff, category, product, tren tanggal, MoM, dan WoW.
- **Data Payment**: sumber payment, Payment method, Type 2, payment trend, dan Financing provider comparison.
- **Breakdown**: sumber KPI staff individual.
- **Stock**: monitoring inventory per Plant; default Plant adalah `X089` (iBox Lippo Plaza Kendari). Pilihan Plant lain berasal dari sheet. Filter kategori menggunakan `Material Group Desc.`, `MCH 1 Description`, dan `MCH 2 Description` agar hanya perangkat iPhone, iPad, MacBook, dan Apple Watch ditampilkan; casing, strap, charger, screen protector, dan aksesori lain dikecualikan.
- **Target**: target store per kategori dan target individual staff.
- **Staff**: master NIK, nama, posisi, status, dan kolom `Foto` yang sudah tersedia di sheet (saat audit terakhir nilainya masih kosong). Upload melalui halaman Staff mengisi kolom ini otomatis.

## Penting mengenai satuan Target dan Breakdown

Nilai angka pada `Target` dan `Breakdown` terbukti disimpan dalam **ribuan Rupiah**, sedangkan angka `Gross`/`SRP` pada `Data Sales` merupakan Rupiah penuh. Source code mengonversi nilai nominal `Target` dan `Breakdown` dengan faktor `1.000` melalui konfigurasi berikut di `Code.gs`:

```js
TARGET_SCALE: 1000
```

Jangan menghapus atau mengubah faktor ini kecuali satuan sumber spreadsheet sudah diubah menjadi Rupiah penuh. Nilai `Qty`, `AR`, dan persentase tidak dikalikan.

## Batasan data yang teridentifikasi

1. Sheet `Target` saat ini belum memiliki kolom bulan/periode. Karena itu, target dari baris `TOTAL CATEGORY` dipakai sebagai target referensi untuk bulan yang dipilih. Untuk histori bulanan yang akurat, tambahkan kolom periode dan sesuaikan pemetaan target.
2. Sheet `Staff` pada audit terakhir memiliki kolom `NIK`, `Nama`, `Posisi`, `Status`, dan `Foto`. Kolom `Foto` dipakai langsung; upload dari halaman Staff akan menyimpan file ke folder Drive `iBox BI - Staff Photos` dan mengisi URL ke kolom tersebut. Halaman Staff memakai roster dari sheet Staff; nama ERO di Data Sales yang tidak tercantum di master tetap masuk ranking Dashboard tetapi tidak dibuatkan kartu Staff.
3. Profil About bernama Fadlan. Foto profil About diambil dari `APP.ABOUT_PHOTO_URL` di `Code.gs`; isi konstanta tersebut dengan URL gambar yang dapat diakses oleh Web App. Foto staff operasional tetap diambil dari kolom foto pada sheet `Staff`. Jika memakai Google Drive, setel file agar dapat dilihat oleh pengguna Web App yang berwenang.
4. Sheet `Target` belum memiliki target spesifik per provider Financing. Karena itu GAP per provider ditampilkan sebagai tidak tersedia, sedangkan perubahan terhadap Last Month tetap dihitung.
5. `Staff Management`, `Data Management`, `Settings`, dan VAS masih placeholder karena belum ada kebutuhan/API sumber data yang lengkap untuk fitur administrasi tersebut.

## Perhitungan utama

- **MoM**: bulan terpilih dibandingkan bulan sebelumnya; bulan berjalan dibandingkan jumlah hari yang setara pada bulan sebelumnya.
- **WoW**: minggu Senin–Minggu terpilih dibandingkan minggu sebelumnya; minggu berjalan dibandingkan jumlah hari yang setara.
- **Monthly estimate**: actual MTD dibagi hari berjalan, dikalikan jumlah hari dalam bulan. Jika kelak tersedia kalender hari operasional, formula dapat disesuaikan.
- **Store GAP**: estimated closing dikurangi monthly store target.
- **Financing Share**: kontribusi MTD masing-masing provider dibagi total financing MTD.
- **Payment Type 2**: opsi filter dibuat dinamis dari kolom `TYPE 2`.

## Revisi UI terbaru

- **Staff** memiliki toggle `Profile View` dan `Leaderboard View`. Profile View menampilkan portrait besar, pemilih avatar, kontribusi kategori yang dipetakan dari `Cat Apple`, `Item Group 2`, dan `item_group_desc`, serta KPI per staff. Leaderboard View memiliki pilihan Basis Unit (Device) atau Basis Struk (POS).
- **Upload foto staff** dilakukan langsung melalui tombol di Profile View. Format yang didukung JPG, PNG, dan WEBP; ukuran maksimal pada browser 5 MB. Foto disimpan di Google Drive dan URL-nya ditulis ke kolom `Foto` pada sheet Staff. Pengguna pertama kali perlu memberikan izin Drive saat fungsi upload dijalankan.
- **Financing Comparison** ditampilkan sebagai kartu per provider agar MTD, Last Month, Estimate, Share, dan perubahan dapat dibaca per penyedia. GAP per provider tetap tidak tersedia sampai sheet Target memiliki target per provider.
- **Dashboard chart** memakai bentuk visual yang berbeda untuk revenue trend, payment mix, MoM, WoW, category contribution, dan monthly target.
- **Stock** hanya menyertakan empat kelompok perangkat Apple; penyaringan didasarkan pada taxonomy produk di sheet, bukan hanya kata kunci deskripsi.

## Cara implementasi

1. Buka project Apps Script yang sekarang digunakan oleh dashboard.
2. Backup source code existing sebelum mengganti file.
3. Perbarui isi file berdasarkan file dalam paket ini. Tambahkan `Stock.html`, `Target.html`, dan `About.html`.
4. Pastikan `appsscript.json` memakai timezone `Asia/Makassar` dan runtime V8.
5. Simpan seluruh file.
6. Jalankan `testDashboardConnection()` sekali dari Apps Script Editor dan berikan izin akses yang diminta.
7. Periksa log. Test mengembalikan hasil koneksi untuk Dashboard, Payment, Breakdown, Staff, Stock, Target, dan About.
8. Deploy melalui **Deploy → Manage deployments → Edit** (atau buat deployment baru sesuai proses kerja tim).
9. Buka URL Web App dan periksa semua halaman, filter, chart, foto, dan tabel.

## Catatan keamanan

Data penjualan dan pembayaran merupakan data bisnis. Batasi akses Web App untuk audiens yang memang berwenang. Jangan mengaktifkan akses publik tanpa persetujuan organisasi.

## Validasi yang dilakukan pada paket ini

- Struktur spreadsheet dan header relevan diperiksa secara read-only melalui koneksi Google Sheets. Sheet `Staff` memiliki kolom `Foto`; sheet `Stock` menyediakan material group hierarchy; sheet `Target` belum memiliki target khusus Financing.
- Backend `Code.gs` dan JavaScript pada `Scripts.html` lulus pemeriksaan sintaks lokal (`node --check`).
- Referensi ID komponen frontend diperiksa terhadap HTML; ID yang tidak ditemukan hanya elemen yang dibuat dinamis oleh JavaScript.
- Pengujian langsung Google Apps Script, otorisasi Drive untuk upload, dan pemeriksaan visual setelah deployment belum dilakukan dari lingkungan ini. Jalankan `testDashboardConnection()` di Apps Script, otorisasi akses Drive ketika diminta, lalu uji semua halaman setelah deployment.


## Revisi visual dan dashboard (24 Desember 2026)

- Tema visual diubah menjadi **black / charcoal** dengan aksen **lavender**. State aktif sidebar/tab, tombol utama, chart, toggle Staff, dan elemen fokus mengikuti warna tersebut.
- Dashboard disusun ulang mengikuti referensi: tiga KPI utama; kalender omzet harian; tren omzet harian; aktual vs sisa target; kartu proyeksi run-rate; donut kontribusi kategori; dan gauge achievement toko.
- Nilai Rupiah memakai format ringkas: **Jt** untuk jutaan, **M** untuk miliaran, dan **B** untuk triliunan. Nilai tabel, KPI, tooltip, ringkasan, dan chart yang menggunakan formatter umum ikut diringkas.
- Perbandingan Financing di halaman Payment menggunakan **donut chart**. Tiap provider ditampilkan dengan revenue MTD dan persentase share pada legend.
- Foto Staff dan profil Fadlan dicari dari folder Drive yang diberikan, dengan pencocokan nama file terhadap nama Staff. File sebaiknya memuat nama Staff (contoh: `Fadlan.jpg` atau `Nama Staff - Profile.png`).

### Catatan akses folder foto

Folder foto dikonfigurasi melalui `STAFF_PHOTO_FOLDER_ID` di `Code.gs`. Akun Google yang menjalankan deployment Web App harus memiliki akses ke folder tersebut. Selain itu, setiap orang yang membuka website harus memiliki izin untuk melihat file gambar; bila website dibuka oleh pengguna yang tidak punya akses ke Drive, atur izin file/folder sesuai kebijakan organisasi. Source ini **tidak** mengubah semua foto lama menjadi publik secara otomatis.

Setelah mengganti file source, simpan project, jalankan `testDashboardConnection()` untuk memicu otorisasi Google Sheets dan Google Drive, lalu deploy Web App dengan **New version**.


## Revisi analitik lanjutan dan sumber opsional

### Pace target harian dinamis

Perhitungan pace membaca dua sumber opsional. Tanpa sumber ini dashboard tetap berjalan dengan pembagian rata per hari.

- `Target Pace Settings`: header yang didukung `Date`/`Tanggal`, `Day Type`/`Type`/`Jenis Hari`, dan `Weight`/`Bobot`/`Multiplier`. Untuk bobot jenis hari, isi `weekday`, `weekend`, atau `payday`; bobot adalah pengali relatif (contoh: weekday 1, weekend 1,2, payday 1,5). Baris tanggal khusus meng-override bobot jenis hari.
- `Calendar Events`: header tanggal `Date`/`Tanggal`/`Event Date`, judul `Event`/`Title`/`Nama Event`, jenis `Type`/`Category`/`Jenis`, serta keterangan opsional. Gunakan jenis `Holiday`, `Promo`, `Product Launch`, atau `Payday`. Event Payday ikut mempengaruhi bobot hari ketika bobot `payday` sudah dikonfigurasi.

Target harian untuk sisa bulan dihitung ulang dari sisa target dan bobot setiap tanggal yang tersisa. Bila bobot belum tersedia, sistem memakai pembagian rata dan menampilkan catatan tersebut.

### Stok, DOS, dan aging

- DOS dihitung sebagai stok aktual (atau unrestricted bila stok aktual tidak tersedia) dibagi rata-rata unit terjual per hari selama 30 hari data terbaru.
- Produk dengan DOS paling banyak 7 hari menjadi alert kritis; slow-moving ditandai bila tidak terjual selama 30 hari atau DOS minimal 60 hari.
- Untuk menghitung umur sejak pergerakan terakhir, tambahkan sheet `Stock History` dengan header `Material`, `Plant`, dan `Last Movement Date` (alias `Last Movement`, `Last Sale Date`, atau `Tanggal Pergerakan Terakhir` juga dikenali). Tanpa sheet tersebut, angka aging kalender ditampilkan sebagai tidak tersedia; indikator DOS tetap berfungsi untuk produk yang cocok antara Data Sales dan Stock.
- Pencocokan produk dilakukan dari deskripsi produk yang dinormalisasi secara exact. Produk yang tidak cocok tidak diberi DOS palsu dan ditandai `Sales belum match`.

### Laporan PDF harian

Fungsi `generateDailyPdfReport()` membuat PDF ringkasan ke folder Drive privat `iBox BI - Daily PDF Reports`. Uji manual fungsi ini dari Apps Script Editor. Untuk mengaktifkan jadwal otomatis, jalankan `setupDailyPdfReportTrigger()` satu kali dan berikan otorisasi Google Docs, Drive, serta trigger. Jadwal dibuat sekitar pukul 21.30 WITA setiap hari. Trigger tidak aktif otomatis hanya karena source ditempel atau deployment diperbarui.

### Catatan interpretasi

- Perbandingan WoW menampilkan jendela 4 minggu (28 hari) terakhir dibanding 4 minggu sebelumnya, dengan rentang tanggal yang tertulis.
- Net belum tersedia sebagai kolom terpisah pada Data Sales; dashboard tidak menghitung Net dengan asumsi sendiri.
- Rekonsiliasi Staff membandingkan total sales toko dengan jumlah seluruh roster Staff yang ada di sheet Staff. Selisih dapat muncul bila ada transaksi tanpa nama staff, staff belum masuk master, atau filter kategori sedang digunakan.
