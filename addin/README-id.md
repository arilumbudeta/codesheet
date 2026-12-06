# CodeSheet — agent spreadsheet untuk Excel

Pane gelap dengan kedalaman 3D di dalam Excel: chat streaming, tool timeline,
preview range, izin per-edit, undo, autocomplete gaya VS Code.

    Excel task pane (HTTPS https://localhost:3000)
        -> server lokal (node server.mjs)
            -> /api/*  ->  gateway lokal (OpenAI-compatible)

API key hanya ada di `config.json` server. Pane tidak pernah melihat key.

## Jalankan

    cd C:\Users\Lumi\Documents\CodeSheet\addin
    npm start

## Pasang di Excel

    npm run sideload

Tab Home memuat grup **CodeSheet** dengan tombol **CodeSheet**. Kalau belum muncul:
restart Excel sekali (bukan cuma workbook), atau **Insert > My Add-ins > Developer Add-ins**.
Cabut: `npm run unload`.

## Autocomplete (gaya VS Code)

Popup muncul di atas composer, navigasi `↑` `↓`, terima `Tab` atau `Enter`, tutup `Esc`.

| trigger | isi |
|---|---|
| `/` | perintah: `/tabel`, `/ringkas`, `/format`, `/rumus`, `/cari`, `/undo`, `/clear`, `/settings` |
| `@` atau potongan nama | nama worksheet; dipilih jadi `Sheet1!` siap diikuti alamat |
| kata ≥ 3 huruf | prompt yang pernah dikirim, urut terbaru |

Nama sheet diambil langsung dari workbook saat pane fokus. `/undo`, `/clear`,
`/settings` langsung jalan; sisanya menyisipkan kerangka prompt.

## Auto-approve

- Centang **auto-approve** di bar composer (atau "izinkan semua edit" di Pengaturan):
  semua tool yang mengubah workbook jalan tanpa kartu izin.
- Tanpa centang, `write_values`, `write_formulas`, `format_range`, `insert_rows`,
  `delete_rows`, `add_sheet` memunculkan kartu `IZIN DIPERLUKAN` dengan preview nilai.
  `Enter` izinkan, `Shift+Enter` izinkan semua, `Esc` tolak.
- Pilihan disimpan di localStorage, jadi tetap sama setelah pane dibuka lagi.

## Edit saat sel sedang diedit

Kalau kamu sedang mengetik di sel ketika CodeSheet menulis, Excel menolak operasi
pertama. Pane mendeteksinya, menampilkan status `sel sedang diedit — menunggu…`,
lalu mengulang tulis sampai 5 kali (jeda 400 ms) — begitu edit selesai, nilai langsung
masuk tanpa perlu menekan apa pun lagi.

## Tanpa restart

- Perubahan file `taskpane.js` / `.css` / `.html` langsung disajikan server (cache `no-store`).
- Pane memeriksa versi aset tiap 6 detik; kalau berubah, muncul tombol **muat ulang** —
  klik itu, bukan restart Excel.
- Yang butuh restart hanya `server.mjs` (server node) dan `manifest.xml` (sideload ulang).

## Tool

| tool | ubah workbook | isi |
|---|---|---|
| `list_sheets` | tidak | daftar worksheet |
| `used_range` | tidak | alamat/ukuran data terpakai + header |
| `read_range` | tidak | nilai range |
| `current_selection` | tidak | alamat + isi seleksi |
| `write_values` | ya | tulis array-of-rows, `style: cantik/rapi/polos` untuk tata letak otomatis |
| `write_formulas` | ya | tulis rumus, `style` sama seperti `write_values` |
| `format_range` | ya | bold, italic, ukuran/warna font, fill, numberFormat, align, wrap, lebar kolom, tinggi baris, border, merge |
| `autofit_columns` | ya | lebarkan kolom sesuai isi |
| `freeze_panes` | ya | bekukan baris/kolom header |
| `insert_rows` | ya | sisip baris |
| `delete_rows` | ya | hapus baris |
| `add_sheet` | ya | tambah worksheet |

Batas default: 5000 sel per baca/tulis, 20 langkah (maks 60), hasil tool 12k
karakter. Semua bisa diubah di Pengaturan. Kalau langkah habis, muncul tombol
**lanjutkan** di akhir giliran — pekerjaan tidak berhenti diam-diam.

## Tabel yang "cantik"

`write_values` dan `write_formulas` punya parameter `style`:

| nilai | hasil |
|---|---|
| `cantik` | judul merge selebar tabel (putih di `#111827`, font 16), baris napas, header bold putih di `#2563EB`, border grid `#D1D5DB`, kolom angka rata kanan `#,##0`, baris total bold + fill `#F3F4F6` + garis tebal atas, lebar kolom dihitung dari isi, header di-freeze |
| `rapi` | header bold, border grid, lebar kolom — tanpa warna dan judul |
| `polos` | hanya nilai + autofit |

Agent diminta selalu memakai `style: "cantik"` saat menulis tabel, jadi hasilnya
tidak bergantung pada kerajinan model memanggil `format_range` belasan kali.
Bentuk data yang dibaca preset: baris 1 judul (satu sel terisi), baris 2 kosong,
baris 3 header, baris terakhir berlabel `Total`/`Jumlah`.

`format_range` tetap ada untuk penyesuaian di luar preset: warna brand, font
tertentu, merge khusus, format tanggal, atau kolom dengan format berbeda.
Kalau hasilnya masih terlalu polos, tulis gaya yang diinginkan di instruksi
tambahan (⚙): warna brand, font, atau contoh layout.

## Provider sendiri

Pane bisa memanggil provider OpenAI-compatible apa pun, bukan cuma gateway
bawaan. Buka **⚙ → provider**:

- pilih preset (OmniRoute, OpenAI, OpenRouter, Groq, Together, Ollama, LM Studio)
  atau isi **base URL** sendiri, lengkap dengan `/v1` kalau provider butuh;
- isi **API key** — disimpan di `config.json` server, bukan di localStorage;
  field kosong saat menyimpan tidak menimpa key lama;
- isi **model default**, atau ketik model langsung di header (datalist, bisa
  diisi bebas);
- **tes & muat model** menyimpan config, memanggil `GET {baseUrl}/models`, dan
  mengisi daftar model. Provider yang tidak punya `/models` tetap bisa dipakai:
  tulis model manual.

Endpoint yang dipakai pane: `GET/POST /api/provider`, `GET /api-models?refresh=1`.
Proxy `/api/*` meneruskan ke base URL aktif; key disuntik di server.

## Pengaturan

| bagian | isi |
|---|---|
| provider | base URL, API key, model default, tes koneksi |
| model | temperature, langkah maks, sel maks |
| perilaku | auto-approve, sertakan seleksi default |
| instruksi tambahan | teks yang ditempel ke system prompt |
| data | hapus riwayat, muat ulang pane |
| tentang | provider aktif, jumlah tool, versi |

## Konfigurasi server — `config.json`

Salin dari `config.example.json` saat pertama pasang; file asli tidak ikut git.

| field | arti |
|---|---|
| `port` | port pane, default 3000 |
| `provider.label` | nama tampilan provider |
| `provider.baseUrl` | endpoint OpenAI-compatible, misal `https://api.openai.com/v1` |
| `provider.apiKey` | key provider, disuntik ke header Bearer |
| `provider.model` | model default saat pane dibuka |
| `provider.models` | daftar model tambahan kalau `/models` tidak tersedia/lambat |

Pengaturan provider juga bisa diubah dari pane; server menulis balik ke file ini.

## Cek cepat

    node smoke-test.mjs        # aset + streaming
    node smoke-roundtrip.mjs   # tool call -> tool result -> jawaban

## Troubleshooting

- **Pane putih** — sertifikat dev belum dipercaya: `npx office-addin-dev-certs install`, restart Excel.
- **`office.js tidak termuat`** — tutup pane, buka lagi; cek akses ke `appsforoffice.microsoft.com`.
- **`gateway 502`** — provider mati atau `baseUrl` salah.
- **`model list timeout`** — provider lambat di `/models`; isi model manual di header atau tambahkan ke `provider.models`.
- **Autocomplete kosong** — daftar sheet butuh host Excel; di browser biasa kosong.
- **Tulisan ditolak berulang** — sheet dilindungi, atau range kena merged cell.
- **Berhenti di tengah pekerjaan** — langkah habis: klik **lanjutkan**. Naikkan `langkah maks` di Pengaturan kalau sering kejadian.
- **Angka/tanggal tampil `####`** — kolom terlalu sempit; minta agent `autofit_columns` atau lebarkan manual.
- **Port 3000 dipakai** — ubah `port` dan semua URL di `manifest.xml`, lalu sideload ulang.
