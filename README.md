# Crucial Tools untuk CorelDRAW 2024 & 2026

Paket pemasang toolbar **Crucial Tools** + macro **Auto Power Clip** (dan tombol Grafisin) untuk CorelDRAW Graphics Suite 2024 dan 2026.

## Isi paket

| File | Fungsi |
| --- | --- |
| `Install-CrucialTools.ps1` | Skrip pemasang (PowerShell, dijalankan saat CorelDRAW **tertutup**) |
| `bin/CrucialToolsMacros.gms` | Project VBA berisi macro `AutoPowerClipSelected` |
| `bin/GRAFISin_Collections2018.gms` | Macro Grafisin untuk 7 tombol toolbar |
| `src/AutoPowerClip.bas` | Source VBA Auto Power Clip (bisa dibaca/diedit untuk perubahan kode) |
| `patch/crucial-tools.xml` | Definisi toolbar, item perintah, dan daftar ikon |
| `patch/shortcutKeyTables-2026-merged.xml` | Shortcut custom 2024 + `[` Auto Power Clip di atas tabel default 2026 (untuk `-Restore2024Shortcuts` di 2026) |
| `patch/shortcutKeyTables.xml` | Shortcut custom 2024 + `[` Auto Power Clip (untuk `-Restore2024Shortcuts` di 2024) |
| `icons/*.ico` | 9 ikon toolbar |
| `workspace/_default.cdws` | Workspace referensi (opsional, untuk `-FullWorkspace`) |

## Cara pasang dari GitHub

1. **Tutup CorelDRAW 2026** (wajib; Corel menimpa `_default.cdws` saat keluar).
2. Clone atau unduh ZIP repo ini:

```powershell
git clone https://github.com/chiearrchie/CrucialTools-CorelDRAW.git
cd CrucialTools-CorelDRAW
```

Atau tanpa git: klik **Code > Download ZIP**, ekstrak, lalu buka folder hasil ekstrak di PowerShell.
4. Di PowerShell jalankan:

```powershell
powershell -ExecutionPolicy Bypass -File .\Install-CrucialTools.ps1
```

Secara default skrip **menambahkan/memperbarui hanya toolbar Crucial Tools** di workspace yang sudah ada (tidak menimpa shortcut & pengaturan lain). File lama otomatis dicadangkan ke `backups\<tanggal-jam>\`.

Kalau ingin mengganti workspace sepenuhnya dengan workspace referensi:

```powershell
powershell -ExecutionPolicy Bypass -File .\Install-CrucialTools.ps1 -FullWorkspace
```

Kalau setelah reset workspace (F8) ingin mengembalikan shortcut 2024 sekaligus toolbar:
```powershell
powershell -ExecutionPolicy Bypass -File .\Install-CrucialTools.ps1 -Restore2024Shortcuts
```
Pada 2026, opsi ini mempertahankan tabel shortcut default 2026 lalu menimpa/ditambahkan 14 shortcut custom 2024 (termasuk `]` untuk Print) dan `[` untuk Auto Power Clip. Jangan menimpa seluruh tabel shortcut 2024 ke 2026 karena dapat mengganggu Print Preview.

Untuk 2024:
```powershell
powershell -ExecutionPolicy Bypass -File .\Install-CrucialTools.ps1 -CorelSuite "CorelDRAW Graphics Suite 2024" -Restore2024Shortcuts
```
Skrip otomatis memilih blok shortcut sesuai `-CorelSuite` dan hanya menolak berjalan bila CorelDRAW dari suite target masih terbuka.

5. Buka CorelDRAW 2026 → toolbar **Crucial Tools** harus muncul dengan tombol **Auto Power Clip**.

## Cara pakai Auto Power Clip

- Pilih **foto (bitmap) + wadah (shape) sekaligus** — urutan atas/bawah **tidak harus ditata**, foto juga **tidak harus berimpit/berada di atas wadah**.
- Klik **Crucial Tools → Auto Power Clip**, atau tekan **`[`** (shortcut terpasang di 2024 & 2026 bersama `-Restore2024Shortcuts`).
- Tiap foto dipasangkan 1-1 ke wadah berdasarkan urutan objek, auto-rotate 90° bila orientasi foto/wadah berbeda, lalu di-*cover* (fill proportionally) + rata tengah dan masuk PowerClip. Muncul pesan `Selesai! N gambar telah dimasukkan ke wadah`.
- Catatan: kalau semua objek terseleksi sejenis (bukan foto + wadah), fallback memakai aturan pusat objek di dalam wadah & wadah di belakang objek.

## Catatan pengembangan

- `.gms` adalah file VBA biner (OLE), jadi GitHub tidak bisa menampilkan diff-nya. Source teks yang bisa di-version-control ada di `src/AutoPowerClip.bas`; untuk memperbarui macro: import `.bas` ke project `CrucialToolsMacros` lewat VBE (`Alt+F11`), compile, lalu simpan, dan salin `.gms` hasilnya ke `bin/`.
- ID toolbar: `f29250ac-a62c-4b56-9a6d-f0307a4533a0`
- ID tombol Auto Power Clip: `ac1736e0-9fe8-4f77-8104-a578051a2c61`
- Entry point: `CrucialToolsMacros.CrucialTools.AutoPowerClipSelected`
