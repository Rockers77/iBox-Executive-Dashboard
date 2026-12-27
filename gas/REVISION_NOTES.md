# Revision Pack — iBox Business Intelligence Dashboard

## Updated files
- Code.gs
- Scripts.html
- Styles.html
- Dashboard.html
- Staff.html
- Payment.html
- Stock.html
- README.md

## Preserved files
All other project files from the existing baseline are included unchanged in this package.

## Main changes
- Staff Profile View / Leaderboard View toggle.
- Profile presentation with large portrait, avatar switching, category contribution, and KPI detail.
- Staff photo upload directly from the web app to Google Drive; the generated URL is written to the existing `Foto` field in the Staff sheet.
- Staff category mapping uses `Cat Apple`, `Item Group 2`, and `item_group_desc`.
- Original dark navy / blue theme restored from the baseline palette.
- Financing comparison redesigned as provider cards with clearer MTD, Last Month, Estimate, Share, and trend information. Per-provider GAP remains unavailable until the Target sheet contains provider-level targets.
- Stock restricted to the four device classes using the existing material taxonomy: iPhone, iPad, MacBook, and Apple Watch. Accessories are intentionally excluded.
- Dashboard charts use different chart types for revenue, payment mix, MoM, WoW, category contribution, and target progress.

## Deployment caveat
The source package passes local syntax checks. Apps Script deployment, Drive authorization, file sharing policy, and visual end-to-end checks must still be completed in the Google Apps Script project. Restrict web app access to authorized users because photo upload writes to the Staff sheet and Drive using the deployment's execution identity.


## Update visual 24 Desember 2026

1. Tema global disesuaikan menjadi hitam/charcoal dengan highlight lavender; state navigasi, tombol, toggle, dan warna chart ikut diperbarui.
2. Dashboard memakai pemetaan visual seperti referensi: kalender omzet, tren harian, aktual-vs-sisa target, proyeksi run-rate, kontribusi kategori berbentuk donut, dan gauge achievement.
3. Semua tampilan Rupiah yang menggunakan helper global diringkas ke Jt/M/B sesuai skala nominal.
4. Financing comparison pada halaman Payment diganti menjadi donut share per provider dengan revenue dan persentase share di samping chart.
5. Folder foto Drive ID `1Ulji031Enu_p8ZrtKHZZlGVgpFhRzxze` dipakai sebagai fallback foto Staff dan foto profil Fadlan melalui pencocokan nama file. Akses Drive oleh akun deployment dan akses lihat file oleh pengunjung harus disiapkan sesuai izin organisasi.


## Revision 3 — Analitik & UX
- Pace target menampilkan expected progress, achievement, sisa target, kebutuhan rata-rata per hari, dan aktual rata-rata per hari. Target harian untuk tanggal tersisa memakai bobot weekday/weekend/payday bila `Target Pace Settings` atau `Calendar Events` disediakan.
- Tren harian memakai bar aktual dan garis tanpa smoothing untuk bulan lalu, target harian dinamis, dan rata-rata aktual; marker event serta anomali dapat ditampilkan dari `Calendar Events`.
- MoM menampilkan aktual bulan berjalan dan sisa proyeksi terpisah; WoW menggunakan perbandingan 4 minggu (28 hari) dan menuliskan rentang tanggal.
- Staff menampilkan perbandingan rata-rata tim, sparkline, filter kategori, legenda status, dan rekonsiliasi total staff terhadap total toko.
- Payment menampilkan komposisi Tunai/Kartu/QRIS/Kredit-Leasing dan tren porsi nominal kredit bila klasifikasi tersedia pada kolom PAYMENT.
- Stock menampilkan sales 30 hari, rata-rata penjualan harian, DOS, top-seller alerts, slow-moving (tidak terjual 30 hari atau DOS ≥60), dan aging jika `Stock History` tersedia.
- `generateDailyPdfReport()` dan `setupDailyPdfReportTrigger()` tersedia; trigger perlu diaktifkan manual oleh pemilik Apps Script setelah otorisasi.
- Sumber opsional dan skema header dijelaskan di README.


## Revision 4 — UI/UX only

- Tidak ada perubahan pada `Code.gs`, API, sumber data, atau rumus kalkulasi.
- Menambahkan label cut-off berdasarkan rentang tanggal yang sedang aktif.
- Semua tampilan GAP yang menggunakan field `monthlyTarget.gap` dilabeli sebagai **GAP Proyeksi**, dengan penjelasan bahwa nilai tersebut bukan GAP aktual MTD. Tidak dibuat metrik GAP baru.
- Meningkatkan kontras dan ukuran teks sekunder/angka chart serta mengurangi pemotongan teks nama.
- Mempertegas perbedaan tren harian dan komposisi kategori melalui sub-label dan aksen panel.
- Menambahkan status pencapaian pada area badge Staff dan fallback inisial untuk foto yang gagal dimuat.
- Tooltip Payment membedakan porsi kredit/leasing 0% yang tercatat.
- Stock menampilkan jumlah SKU yang belum match, serta tabel Low DOS/Slow moving dari hasil halaman aktif (maksimal 30 baris yang sedang dimuat).
- Export CSV menyusun ringkasan dashboard dari data yang telah dimuat. Export PDF membuka print dialog browser. Copy Closing menyalin ringkasan yang sudah tersedia tanpa menulis kembali ke spreadsheet.
