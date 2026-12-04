# Rekap Piutang

Aplikasi web untuk mengimpor workbook Excel, memilih sheet, dan menelusuri data piutang. Workbook dibaca langsung di browser; tidak ada file yang diunggah ke server.

## Menjalankan aplikasi

```sh
npm install
npm run dev
```

Pilih file `.xlsx`, lalu gunakan pemilih sheet, pencarian, dan filter status. Aplikasi mencari baris header berdasarkan nama kolom, sehingga judul atau catatan di atas tabel tidak mengganggu pembacaan. Baris data yang hanya terisi sebagian tetap ditampilkan.

Kolom yang ditampilkan: Ditujukan, Kategori, Nama kegiatan, DPP, PPN, PB1, Total tagihan, PPh, Pembayaran, No invoice, dan Status. Nilai numerik pada kolom tagihan ditampilkan dalam format Rupiah; nilai lain diambil dari sel sumber.

## Pemeriksaan

```sh
npm test
npm run build
```