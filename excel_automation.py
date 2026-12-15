import pandas as pd
from pathlib import Path

class Data_Cleaning:
    def __init__(self, user_input):
        self.path_file = Path(user_input.strip().strip('"').strip("'"))
        self.extention = self.path_file.suffix.lstrip(".").lower()
        self.category = ["xlsx", "xls", "xlsm", "xlsb", "xltx",
                         "xltm", "csv", "tsv", "ods", "fods"]
        
    def file(self):
        if not self.path_file.exists():
            print(f"Error: File '{self.path_file}' tidak ditemukan di folder!")
            return None

        if self.extention not in self.category:
            print(f"Error: Format file '.{self.extention}' tidak didukung!")
            return None

        if self.extention == "csv":
            return pd.read_csv(self.path_file)
        elif self.extention == "tsv":
            return pd.read_csv(self.path_file, sep="\t")
        else:
            return pd.read_excel(self.path_file)

    def hapus_duplikat(self, df, kolom):
        return df.drop_duplicates(subset=[kolom], keep='first')

    def gabung_jumlahkan(self, df, kolom_grup, kolom_angka):
        return df.groupby(kolom_grup, as_index=False)[kolom_angka].sum()

    def isi_kosong_nol(self, df, kolom):
        df[kolom] = df[kolom].fillna(0)
        return df

    def rapikan_teks(self, df, kolom):
        df[kolom] = df[kolom].astype(str).str.strip().str.title()
        return df

    def bersihkan_angka(self, df, kolom):
        df[kolom] = df[kolom].astype(str).str.replace(r'[^0-9.-]', '', regex=True)
        df[kolom] = pd.to_numeric(df[kolom], errors='coerce').fillna(0)
        return df

    def rapikan_tanggal(self, df, kolom):
        df[kolom] = pd.to_datetime(df[kolom], errors='coerce').dt.strftime('%Y-%m-%d')
        return df

    def isi_dari_atas(self, df, kolom):
        df[kolom] = df[kolom].ffill()
        return df
    
    def hapus_baris_kosong(self, df, kolom):
        return df.dropna(subset=[kolom])

    def hapus_kolom(self, df, kolom):
        return df.drop(columns=[kolom])

    def filter_positif(self, df, kolom):
        return df[df[kolom] > 0]
    
    def pisah_kolom(self, df, kolom, pemisah="-"):
        hasil = df[kolom].astype(str).str.split(pemisah, n=1, expand=True)
        df[f"{kolom}_1"] = hasil[0].str.strip()
        df[f"{kolom}_2"] = hasil[1].str.strip() if hasil.shape[1] > 1 else ""
        return df

    def pilih_kolom(self, df, pesan="Pilih nomor kolom: "):
        print("\nDaftar Kolom:")
        for idx, col in enumerate(df.columns, start=1):
            print(f"  [{idx}] {col}")
        
        while True:
            try:
                pilihan = int(input(pesan))
                if 1 <= pilihan <= len(df.columns):
                    return df.columns[pilihan - 1]
                print("Nomor tidak valid, coba lagi.")
            except ValueError:
                print("Masukkan angka yang valid.")

    def jalankan_cli(self):
        df = self.file()
        if df is None:
            return

        riwayat_undo = [] 

        while True:
            print("\n" + "="*45)
            print(f"PRATINJAU DATA (Total: {len(df)} baris)")
            print("="*45)
            print(df.head(5))
            print("-"*45)

            print("Pilih Aksi Pembersihan:")
            print("  [1] Hapus duplikat berdasarkan 1 kolom")
            print("  [2] Gabung nama sama & jumlahkan angkanya")
            print("  [3] Isi data kosong dengan 0")
            print("  [4] Rapikan spasi & huruf kapital teks")
            print("  [9] Undo (Batalkan langkah terakhir)")
            print("  [0] Selesai & Simpan ke Excel baru")

            aksi = input("\nMasukkan pilihan [0-9]: ").strip()

            if aksi == "1":
                col = self.pilih_kolom(df, "Hapus duplikat berdasarkan kolom nomor: ")
                riwayat_undo.append(df.copy())
                df = self.hapus_duplikat(df, col)
                print(f"-> Duplikat pada '{col}' berhasil dihapus.")

            elif aksi == "2":
                col_grup = self.pilih_kolom(df, "Pilih kolom patokan (misal Nama): ")
                col_angka = self.pilih_kolom(df, "Pilih kolom yang dijumlahkan (misal Belanja): ")
                riwayat_undo.append(df.copy())
                df = self.gabung_jumlahkan(df, col_grup, col_angka)
                print(f"-> Data digabung berdasarkan '{col_grup}'.")

            elif aksi == "3":
                col = self.pilih_kolom(df, "Isi nilai kosong dengan 0 pada kolom nomor: ")
                riwayat_undo.append(df.copy())
                df = self.isi_kosong_nol(df, col)
                print(f"-> Sel kosong pada '{col}' diubah menjadi 0.")

            elif aksi == "4":
                col = self.pilih_kolom(df, "Rapikan teks pada kolom nomor: ")
                riwayat_undo.append(df.copy())
                df = self.rapikan_teks(df, col)
                print(f"-> Teks pada '{col}' telah dirapikan.")

            elif aksi == "9":
                if riwayat_undo:
                    df = riwayat_undo.pop()
                    print("-> Berhasil kembali ke kondisi sebelumnya!")
                else:
                    print("-> Tidak ada langkah yang bisa dibatalkan.")

            elif aksi == "0":
                nama_file_baru = self.path_file.parent / f"{self.path_file.stem}_clean.xlsx"
                df.to_excel(nama_file_baru, index=False)
                print(f"\nSelesai! Data bersih disimpan ke: {nama_file_baru}")
                break

            else:
                print("Pilihan tidak dikenali, silakan pilih angka di menu.")

if __name__ == "__main__":
    lokasi_file = input("Masukkan nama atau path file Excel/CSV: ")
    app = Data_Cleaning(lokasi_file)
    app.jalankan_cli()
