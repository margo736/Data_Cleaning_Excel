# Data Cleaning CLI (Excel & CSV Automation)

Alat bantu pembersihan data (*data cleaning*) berbasis baris perintah (**CLI**) yang interaktif dan modular menggunakan Python dan **pandas**. Dirancang untuk menangani struktur data tabular yang bervariasi dengan aman melalui fitur pratinjau langsung (*live preview*), sistem *undo*, dan penyimpanan non-destruktif.

---

## Fitur Utama

* **Dukungan Multi-Format:** Mendukung berbagai ekstensi spreadsheet dan teks tabular: `.xlsx`, `.xls`, `.xlsm`, `.xlsb`, `.xltx`, `.xltm`, `.csv`, `.tsv`, `.ods`, dan `.fods`.
* **Pratinjau Langsung (*Live Preview*):** Menampilkan 5 baris teratas beserta jumlah total baris dan kolom setiap kali aksi pembersihan dijalankan.
* **Sistem Undo (`99`):** Menyimpan riwayat perubahan di setiap langkah sehingga Anda dapat membatalkan kesalahan kapan saja.
* **Penyimpanan Non-Destruktif:** Tidak menimpa file asli. Hasil akhir otomatis disimpan di folder yang sama dengan akhiran `_clean.xlsx`.
* **11 Fungsi Pembersihan Modular:** Bebas memilih urutan pembersihan per kolom sesuai kebutuhan data.

---

## Prasyarat & Instalasi

Pastikan **Python 3.8+** sudah terpasang di komputer Anda, lalu instal library yang dibutuhkan:

```bash
pip install pandas openpyxl odfpy
```

*(Catatan: `openpyxl` dibutuhkan untuk membaca/menulis file Excel `.xlsx`, sedangkan `odfpy` digunakan jika Anda memproses file `.ods` / `.fods`).*

---

## Cara Menggunakan

1. Jalankan skrip melalui terminal atau command prompt:
   ```bash
   python nama_skrip_anda.py
   ```
2. Masukkan nama file atau seret (*drag-and-drop*) file Excel/CSV ke dalam jendela terminal, lalu tekan **Enter**.
3. Pilih nomor menu aksi pembersihan yang diinginkan dan tentukan nomor kolom targetnya.
4. Setelah selesai, pilih menu **`0`** untuk menyimpan hasil akhir ke file `<nama_file>_clean.xlsx`.

---

## Daftar Menu Pembersihan

| Menu | Nama Fitur | Fungsi & Kegunaan |
| :--- | :--- | :--- |
| **`1`** | **Hapus Duplikat** | Menghapus baris ganda berdasarkan 1 kolom patokan (`keep='first'`). |
| **`2`** | **Gabung & Jumlahkan** | Mengelompokkan data berdasarkan 1 kolom (misal `Nama`) lalu menjumlahkan kolom angka (misal `Belanja`). |
| **`3`** | **Isi Kosong dengan 0** | Mengganti sel kosong (`NaN`) pada kolom pilihan menjadi angka `0`. |
| **`4`** | **Rapikan Teks** | Menghapus spasi berlebih di awal/akhir teks dan mengubah format huruf menjadi *Title Case* tanpa merusak sel kosong. |
| **`5`** | **Bersihkan Simbol Angka** | Menghapus karakter non-angka (seperti `"Rp"`, huruf, atau simbol) dan mengonversinya menjadi tipe numerik. |
| **`6`** | **Seragamkan Tanggal** | Mengubah berbagai format tanggal yang berantakan menjadi standar `YYYY-MM-DD`. |
| **`7`** | **Isi dari Baris Atas (`ffill`)** | Menyalin nilai dari sel di atasnya untuk mengisi sel kosong (berguna untuk file hasil *Merge Cells*). |
| **`8`** | **Hapus Baris Kosong** | Menghapus seluruh baris apabila sel pada kolom wajib yang dipilih bernilai kosong. |
| **`9`** | **Hapus Kolom** | Membuang kolom yang tidak diperlukan dari tabel. |
| **`10`** | **Filter Nilai Positif (`> 0`)** | Menyisakan hanya baris dengan nilai angka lebih besar dari `0`. |
| **`11`** | **Pisah Kolom** | Memecah 1 kolom teks menjadi 2 kolom baru (`<kolom>_1` dan `<kolom>_2`) berdasarkan karakter pemisah tertentu (default `-`). |
| **`99`** | **Undo** | Mengembalikan data ke kondisi 1 langkah sebelumnya. |
| **`0`** | **Selesai & Simpan** | Menyimpan tabel hasil pembersihan ke file `<nama_file>_clean.xlsx` dan keluar dari program. |
