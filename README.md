# openOfficeTab

Add-in tab dokumen gratis dan open-source (Native C++) untuk **Microsoft Word, Excel, dan PowerPoint** di Windows, dengan tampilan tab bergaya **Office Tab modern**.

> **Unduh Paket Instalasi Siap Pakai (`.zip`):**
> Buka halaman **[Releases Terbaru](https://github.com/xenin3/openOfficeTab/releases/latest)** lalu unduh `openOfficeTab-v0.3.1.zip` (mendukung Office 64-bit & 32-bit, tanpa hak Admin).

---

## Fitur & Tampilan Utama

Dirancang agar ringkas, rapi, dan nyaman untuk penggunaan harian:

* **Bentuk tab trapesium miring** ala Office Tab modern dengan sudut atas membulat dan sambungan antar-tab yang rapat.
* **Kontras tab aktif yang jelas:** Tab aktif berwarna putih bersih (menyatu dengan area kerja/Formula Bar) dengan **garis aksen tipis di atas** (hijau di Excel, biru di Word, oranye-merah di PowerPoint) dan teks **Bold**, sementara tab tidak aktif berwarna abu-abu lembut.
* **Teks 2 baris otomatis dengan elipsis (`…`):** Judul file panjang otomatis terlipat hingga 2 baris rata tengah dengan pemotongan kata yang rapi, menggunakan font `Segoe UI` yang ringkas.
* **Bar lebih bersih:** Tombol dropdown daftar dokumen (`∨`) dan tombol menu (`…`) dihilangkan — menyisakan **tombol `+` berbentuk jajaran genjang miring** untuk membuat dokumen baru. Semua pengaturan tetap bisa diakses melalui **tab `openOfficeTab` di Ribbon** dan **klik kanan pada tab**.
* **Perbaikan detail interaksi:** Garis vertikal saat hover di tepi tab dihilangkan (kursor `↔` tetap aktif untuk resize), tooltip tombol `+` berbahasa Indonesia (`"Dokumen baru"`), dan area kosong bebas tooltip yang mengganggu.
* **Paket instalasi ringan & aman:** `openOfficeTab-v0.3.1.zip` berisi DLL transparan (`x64` & `x86`) beserta `Install.cmd` dan `Uninstall.cmd` (tanpa Management Center / auto-updater).

---

## Cara Instalasi

1. Unduh **`openOfficeTab-v0.3.1.zip`** dari halaman **[Releases](https://github.com/xenin3/openOfficeTab/releases/latest)** lalu **ekstrak seluruh isinya** ke sebuah folder.
2. Simpan semua pekerjaan Anda dan **tutup penuh Word, Excel, dan PowerPoint**.
3. Klik 2x **`Install.cmd`** (otomatis mendeteksi Office 64-bit/32-bit, tanpa hak Admin).
4. Buka kembali Word, Excel, atau PowerPoint — tab dokumen akan muncul tepat di bawah Ribbon.

### Hapus Instalasi (Uninstall)
Tutup semua aplikasi Office, lalu klik 2x **`Uninstall.cmd`** dari folder hasil ekstrak.

---

## Dukungan & Kompatibilitas Office

| Kategori | Status | Keterangan |
| :--- | :--- | :--- |
| **Sistem Operasi** | **Didukung** | Windows 10 (1607+) dan Windows 11 |
| **Microsoft 365 Apps (Desktop)** | **Sudah pasti didukung** | Teruji langsung pada versi **64-bit (x64)** dan **32-bit (x86)** |
| **Office 2024 (Desktop)** | **Sudah pasti didukung** | Teruji langsung pada versi **64-bit (x64)** dan **32-bit (x86)** |
| **Aplikasi Office** | **Sudah pasti didukung** | **Microsoft Word**, **Microsoft Excel**, dan **Microsoft PowerPoint** |
| **Office 2016 / 2019 / 2021** | *Kemungkinan besar jalan* | Sama-sama berbasis `Office 16.0` (x64/x86), namun belum diuji di seluruh build |
| **Office 2013 ke bawah** | **Tidak didukung** | Pembacaan tema dan optimasi layout ditujukan untuk `Office 16.0` |
| **macOS / Office for the Web / ARM64** | **Tidak didukung** | Add-in ini adalah COM DLL native Windows x64/x86 |

---

## Kredit & Lisensi

* Proyek ini dikembangkan berbasis **[xlennart/openOfficeTab](https://github.com/xlennart/openOfficeTab)** dengan lisensi **[MIT License](LICENSE)**.
* Tidak berafiliasi dengan Microsoft maupun ExtendOffice (Office Tab).
