# WorkTab

Add-in tab dokumen gratis dan open-source (Native C++) untuk **Microsoft Word, Excel, dan PowerPoint** di Windows, dengan tampilan tab bergaya modern yang ringkas dan nyaman untuk produktivitas kerja harian.

> **Unduh Paket Instalasi Siap Pakai (`.zip`):**
> Buka halaman **[Releases Terbaru](https://github.com/xenin3/WorkTab/releases/latest)** lalu unduh `WorkTab-v1.0.3.zip` (mendukung Office 64-bit & 32-bit, tanpa hak Admin).

---

## Fitur & Tampilan Utama

* **Bentuk tab trapesium miring** yang modern dengan sudut atas membulat dan sambungan antar-tab yang rapat.
* **Kontras tab aktif yang jelas:** Tab aktif berwarna putih bersih (menyatu dengan area kerja/Formula Bar) dengan **garis aksen tipis di atas** (hijau di Excel, biru di Word, oranye-merah di PowerPoint) dan teks **Bold**, sementara tab tidak aktif berwarna abu-abu lembut.
* **Teks 2 baris otomatis dengan elipsis (`…`):** Judul file panjang otomatis terlipat hingga 2 baris rata tengah dengan pemotongan kata yang rapi, menggunakan font `Segoe UI` yang ringkas.
* **Bar bersih & fokus:** Hanya menampilkan tab dokumen dan **tombol `+` berbentuk jajaran genjang miring** untuk membuat dokumen baru. Pengaturan tambahan tetap tersedia melalui **tab `WorkTab` di Ribbon** dan **klik kanan pada tab**.
* **Tooltip ramah & tidak mengganggu:** Tooltip tombol `+` berbahasa Indonesia (`"Dokumen baru"`), tooltip tab menampilkan lokasi file lengkap, dan area kosong bebas tooltip.
* **Pengaturan Lebar Tab langsung di Ribbon:** Dropdown scroll **Width (80–360)** serta toggle **Fixed width / Fit title / Shrink to fit** langsung di Ribbon **`WorkTab`** tanpa menu bertingkat, dengan tinggi tab otomatis terkunci ideal (`38 DIP`, anti-melar di semua skala layar).
* **Paket instalasi ringan & aman:** `WorkTab-v1.0.3.zip` berisi DLL transparan (`x64` & `x86`) beserta `Install.cmd` dan `Uninstall.cmd` tanpa aplikasi latar belakang tambahan.

---

## Cara Instalasi

1. Unduh **`WorkTab-v1.0.3.zip`** dari halaman **[Releases](https://github.com/xenin3/WorkTab/releases/latest)** lalu **ekstrak seluruh isinya** ke sebuah folder.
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

* Dikembangkan oleh **Firman**, berbasis proyek open-source **[xlennart/openOfficeTab](https://github.com/xlennart/openOfficeTab)** di bawah lisensi **[MIT License](LICENSE)**.
* Tidak berafiliasi dengan Microsoft maupun ExtendOffice.
