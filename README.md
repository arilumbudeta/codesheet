# CodeSheet di Excel

Dua jalur, pilih sesuai kebutuhan:

| jalur | bentuk | cocok untuk |
|---|---|---|
| **`addin/`** | task pane gaya Cline: chat, agent loop, baca/tulis range | kerja sehari-hari, perintah multi-langkah |
| **`CodeSheet.bas`** | modul VBA: `=AI(...)` + batch runner | fallback kalau add-in diblokir kebijakan kantor |

Mulai dari `addin/README-id.md`.

## Server pane (otomatis)

Pane butuh `addin/server.mjs` hidup di port 3000.

| perintah | efek |
|---|---|
| `run_server.bat` | start di jendela ini, log ke console |
| `run_server.bat /bg` | start tanpa jendela lewat `run_server_hidden.vbs` |
| `run_server.bat /stop` | matikan proses yang pegang port 3000 |
| `run_server.bat /status` | cek port + pid |

Autostart terpasang: shortcut **CodeSheet Server** di folder Startup menjalankan
`run_server_hidden.vbs` saat login, log ke `addin\server.log`. Kalau port 3000
sudah dipakai, script keluar diam-diam — tidak pernah dobel.

## Kalau grup CodeSheet hilang dari ribbon

Itu bukan server (server cuma isi pane). Ribbon dibaca Excel dari
`HKCU\Software\Microsoft\Office\16.0\WEF\Developer` saat Excel **start**.
Kalau entrinya hilang/berubah, grup ikut hilang.

| langkah | perintah |
|---|---|
| 1. daftarkan ulang | `repair_addin.bat` |
| 2. tutup semua jendela Excel | (simpan dulu) |
| 3. buka Excel lagi | grup muncul di tab Home |

`repair_addin.bat` membaca `<Id>` dari `addin/manifest.xml`, menulis entri
registry yang benar, dan membuang entri lama yang menunjuk manifest sama.
`run_server_hidden.vbs` menjalankan langkah yang sama tiap login (`/q`), jadi
registrasi pulih sendiri tanpa disentuh.

Pasang ulang dari nol kalau perlu:
`npx office-addin-dev-settings sideload addin\manifest.xml`

Troubleshooting:

| gejala | penyebab | aksi |
|---|---|---|
| pane putih / "server pane mati" | node mati | `run_server.bat` |
| `EADDRINUSE` di `addin\server.log` | port dipakai proses lain | `run_server.bat /stop`, lalu start lagi |
| dua server saat login | shortcut dobel di folder Startup | sisakan satu |
| log kosong setelah login | node tidak ada di PATH | jalankan `run_server.bat` manual, baca pesannya |

Shortcut hilang? Jalankan `run_server.bat /bg`, atau bikin shortcut manual ke
`run_server_hidden.vbs` (target `wscript.exe`, window minimized).

## VBA (`CodeSheet.bas`)

## 1. Pasang

1. Buka Excel > `Alt + F11` (VBA editor).
2. `File > Import File...` > pilih `C:\Users\Lumi\Documents\CodeSheet\CodeSheet.bas`.
3. Simpan workbook sebagai `.xlsm` (macro-enabled), bukan `.xlsx`.

## 2. Isi API key

Modul dikirim dengan `API_KEY` kosong. Isi salah satu:

- **Modul:** buka `CodeSheet`, ubah `Private Const API_KEY`.
- **Env var (lebih aman, tidak ikut ke-share):**
  `setx CODESHEET_API_KEY "sk-..."` lalu restart Excel. Env lama `NINEROUTER_API_KEY` masih dibaca sebagai fallback.

Untuk add-in, key disimpan di `addin/config.json` (lihat `addin/config.example.json`).

Base URL default `http://localhost:20128/v1`. Kalau gateway pindah host/port,
ubah `BASE_URL` di modul.

## 3. Tes

`Ctrl + G` di VBA editor, jalankan:

    ?CodeSheetChat("Reply with exactly: pong", "", "You are a connectivity probe.")

Harus keluar `pong`. Kalau keluar `HTTP 401`, key salah/kosong. Kalau
`network error`, gateway belum hidup atau port beda.

## 4. Pakai

- Sel: `=AI("ringkas teks ini";"Kamu editor terse.")` — argumen system opsional.
- Batch (rekomendasi): taruh prompt di A1:A50, lalu di Immediate window:

      CodeSheetFill Range("A1:A50"), "", "Jawab singkat, bahasa Indonesia."

  Hasil masuk ke kolom B. Status bar menunjukkan progres.

## Catatan teknis

- Model default `first`. Ganti lewat argumen `model` atau konstanta `DEFAULT_MODEL`.
  Daftar model valid: `curl -H "Authorization: Bearer <key>" http://localhost:20128/v1/models`
- Timeout 120 detik per request (`TIMEOUT_MS`).
- UDF `AI()` bersifat sinkron; satu sel = satu request. Untuk 100+ baris pakai
  `CodeSheetFill`, bukan kolom formula, supaya recalc tidak menembak API berulang.
- Respons diparse tanpa library JSON; kalau gateway mengubah bentuk payload,
  cek `ExtractContent` dulu.
- VBA hanya ada di Excel desktop Windows/macOS. Excel web tidak menjalankan makro.
