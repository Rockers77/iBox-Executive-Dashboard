# iBox Executive Dashboard

Dashboard Business Intelligence untuk **iBox Lippo Plaza Kendari (X089)** yang berjalan sebagai **Web App statis di GitHub Pages** dengan **auto-refresh berkala dari Google Sheets (`Dashboard 2`)** melalui GitHub Actions, serta tetap menyertakan kode sumber lengkap Google Apps Script di folder `gas/`.

## Struktur Repository

- `index.html`, `assets/styles.css`, `assets/gas-engine.js` — Web App statis siap tayang di GitHub Pages (menggunakan mesin kalkulasi yang sama persis dengan `gas/Code.gs`).
- `data/sheets.json` — Snapshot data terbaru dari Google Sheets (`Data Sales`, `Data Payment`, `Breakdown`, `Stock`, `Target`, `Staff`). Kolom sensitif (email pelanggan, nomor HP, IMEI, nomor kartu) otomatis disaring.
- `scripts/sync-sheets.mjs` — Script sinkronisasi data dari Google Sheets ke `data/sheets.json` (tanpa dependency eksternal).
- `scripts/build-static.mjs` — Script rebuild `index.html` & `assets/` setiap kali ada perubahan di folder `gas/`.
- `.github/workflows/refresh-data.yml` — GitHub Actions untuk **refresh data otomatis setiap 1 jam** (dan bisa dijalankan manual kapan saja lewat tab **Actions → Refresh Google Sheets Data → Run workflow**).
- `gas/` — Seluruh file sumber Google Apps Script (`Code.gs`, `Index.html`, `Styles.html`, `Scripts.html`, dll.).

## Cara Mengaktifkan Auto-Refresh Berkala dari Google Sheets

Workflow `.github/workflows/refresh-data.yml` mendukung **2 metode akses** ke Google Sheets `Dashboard 2`:

### Opsi A — Paling Cepat (Tanpa Secret, jika sheet boleh view-only via link)
1. Buka Google Sheets **Dashboard 2** → klik **Share**.
2. Ubah *General access* menjadi **Anyone with the link → Viewer**.
3. Selesai — GitHub Actions akan otomatis menarik data terbaru setiap jam dan memperbarui GitHub Pages.

### Opsi B — Sheet Tetap Private (Memakai Google Service Account)
1. Buat Service Account di Google Cloud Console, aktifkan **Google Sheets API**, lalu buat JSON key.
2. Share Google Sheets **Dashboard 2** ke alamat email Service Account (`...@...iam.gserviceaccount.com`) sebagai **Viewer**.
3. Di repository GitHub ini, buka **Settings → Secrets and variables → Actions → New repository secret**:
   - Name: `GOOGLE_SERVICE_ACCOUNT_JSON`
   - Secret: tempel seluruh isi file JSON Service Account.
4. Jalankan workflow **Refresh Google Sheets Data** secara manual sekali untuk verifikasi.

## Rebuild Lokal (jika mengubah kode di folder `gas/`)

```bash
node scripts/build-static.mjs
```
