# Rekap Nilai Ujian Sekolah

Aplikasi web *client-side* yang dirancang untuk mempermudah guru dan staf tata usaha dalam mengolah dan menggabungkan data nilai ujian dari beberapa file Excel (leger nilai) menjadi satu file rekapitulasi master secara otomatis.

Aplikasi ini berjalan sepenuhnya di browser Anda, tanpa memerlukan backend atau server database. Semua data diproses secara lokal di komputer pengguna untuk menjamin privasi dan keamanan data siswa.

## ✨ Fitur Utama

*   **Pemisahan Ujian Tulis & Praktik**: Mendukung dua alur pemrosesan yang berbeda sesuai dengan format lembar nilai.
*   **Penggabungan Ujian Tulis**: Menggabungkan data berdasarkan _Primary Key_ ganda (`KODE` kelas dan `NO` urut).
*   **Penggabungan Ujian Praktik**: Menggabungkan data secara dinamis berdasarkan `NAMA SISWA`. Mendukung deteksi kolom secara otomatis atau manual jika format file bervariasi.
*   **Dukungan Multi-sheet**: Otomatis memindai dan menggabungkan nilai dari seluruh _sheet_ di dalam satu file Excel.
*   **Pengurutan Cerdas (Drag & Drop)**: Mendukung pengurutan *custom* untuk kode kelas secara visual menggunakan interaksi seret dan lepas (Drag & Drop).
*   **Ekspor Excel (.xlsx)**: Mengunduh hasil rekapitulasi ke dalam format _wide-table_ yang rapi dengan *header* berlapis (Nama Mapel sejajar dengan Nilai).
*   **Desain Modern & Responsif**: Antarmuka pengguna bernuansa gelap (Dark Mode) dengan gaya *Glassmorphism*.

## 🛠️ Teknologi yang Digunakan

*   **HTML5, CSS3, JavaScript (Vanilla)**: Core web technologies.
*   **[SheetJS (XLSX)](https://sheetjs.com/)**: Pustaka JavaScript untuk mem-parsing dan mengekspor file spreadsheet.
*   **[SortableJS](https://sortablejs.github.io/Sortable/)**: Pustaka ringan untuk fitur _drag and drop_ urutan kode.

## 🚀 Cara Menggunakan

1.  Buka file `index.html` di browser Anda (atau host di *local server*).
2.  Pilih jenis ujian dari navigasi atas (**Ujian Tulis** atau **Ujian Praktik**).
3.  *Drag & drop* (seret dan lepas) atau klik untuk memilih file-file Excel nilai yang ingin digabungkan.
4.  Jika diperlukan, atur urutan KODE (untuk Ujian Tulis) atau pilih kolom nama/nilai secara manual (untuk Ujian Praktik).
5.  Klik **Proses & Gabungkan**.
6.  Klik **Download Excel** untuk menyimpan hasilnya.

---

**Pengembang:** Tirtandro Meda
