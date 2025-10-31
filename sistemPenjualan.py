from ast import Break
from datetime import date
import os
from openpyxl import Workbook, load_workbook
from tabulate import tabulate

# Lokasi file Excel eksternal
FILE_PATH = r'database.xlsx'
SHEET_NAME = 'dataProduk'

# Fungsi ambil data
def ambil_data():
    wb = load_workbook(FILE_PATH)
    ws = wb[SHEET_NAME]
    headers = [cell.value for cell in ws[1]]
    data = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        data.append(row)
    wb.close()
    print(tabulate(data, headers=headers, tablefmt='fancy_grid'))



#Sistem
print("=============== Sistem Pemesanan ===============")
ambil_data()

produk_ditemukan = False
pesanan = []

while True:
    wb = load_workbook(FILE_PATH)
    ws = wb[SHEET_NAME]
    perintah = input("Masukkan perintah (tambah/lihat/hapus/ubah/selesai): ")
    if perintah.lower() == "tambah":
        while True:
            kode_produk = input("Masukkan Kode Produk yang ingin dipesan: ")
            for row in ws.iter_rows(min_row=2, values_only=True):
                if str(row[0]) == kode_produk.upper():
                    produk_ditemukan = True
                    break
            else:
                print(f"⚠️ Kode Produk {kode_produk} tidak ditemukan. Silakan coba lagi.")
                break
            break
        if produk_ditemukan:
            while True:
                try:
                    jumlah = int(input("Masukkan Jumlah Produk yang ingin dipesan: "))
                    if jumlah <= 0:
                        print("Jumlah harus lebih dari 0. Silakan coba lagi.")
                    elif jumlah > row[3]:
                        print(f"⚠️ Stok tidak mencukupi. Stok tersedia: {row[3]}. Silakan coba lagi.")
                    else:
                        pesanan.append((row[0], row[1], row[2], jumlah, row[2] * jumlah))
                        print(f"✅ Produk {row[1]} sebanyak {jumlah} berhasil ditambahkan ke pesanan.")
                        break
                except ValueError:
                    print("Jumlah harus berupa angka. Silakan coba lagi.")

    elif perintah.lower() == "lihat":
        if not pesanan:
            print("⚠️ Tidak ada produk dalam pesanan.")
        else:
            headers = ["Kode Produk", "Nama Produk", "Harga Satuan", "Jumlah", "Total Harga"]
            print(tabulate(pesanan, headers=headers, tablefmt='fancy_grid'))
    elif perintah.lower() == "hapus":
        if not pesanan:
            print("⚠️ Tidak ada produk dalam pesanan.")
        else:
            kode_hapus = input("Masukkan Kode Produk yang ingin dihapus dari pesanan: ")
            for item in pesanan:
                if item[0] == kode_hapus.upper():
                    pesanan.remove(item)
                    print(f"✅ Produk {item[1]} berhasil dihapus dari pesanan.")
                    break
            else:
                print(f"⚠️ Kode Produk {kode_hapus} tidak ditemukan dalam pesanan.")
    elif perintah.lower() == "ubah":
        if not pesanan:
            print("⚠️ Tidak ada produk dalam pesanan.")
        else:
            kode_ubah = input("Masukkan kode Produk yang ingin diubah jumlahnya: ")
            for item in pesanan:
                if item[0] == kode_ubah.upper():
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if str(row[0]) == kode_ubah.upper():
                            produk_stok = row[3]
                            break
                    while True:
                        try:
                            jumlah_baru = int(input("Masukkan jumlah baru: "))
                            if jumlah_baru <= 0:
                                print("Jumlah harus lebih dari 0. Silakan coba lagi.")
                            elif jumlah_baru > produk_stok:
                                print(f"⚠️ Stok tidak mencukupi. Stok tersedia: {produk_stok}. Silakan coba lagi.")
                            else:
                                pesanan.remove(item)
                                pesanan.append((item[0], item[1], item[2], jumlah_baru, item[2] * jumlah_baru))
                                print(f"✅ Jumlah produk {item[1]} berhasil diubah menjadi {jumlah_baru}.")
                                break
                        except ValueError:
                            print("Jumlah harus berupa angka. Silakan coba lagi.")
                    break
            else:
                print(f"⚠️ Kode Produk {kode_ubah} tidak ditemukan dalam pesanan.")
    elif perintah.lower() == "selesai":
        if not pesanan:
            print("⚠️ Tidak ada produk dalam pesanan.")
        else:
            print("======= Ringkasan Pesanan =======")
            headers = ["Kode Produk", "Nama Produk", "Harga Satuan", "Jumlah", "Total Harga"]
            print(tabulate(pesanan, headers=headers, tablefmt='fancy_grid'))
            total_bayar = sum(item[4] for item in pesanan)
            print(f"Total Bayar: Rp {total_bayar:,}")
            print("Terima kasih telah berbelanja!")

            Produks = []
            jumlah_pesanan = 0
            total_bayar = 0
            code = ""
            # Simpan data penjualan
            wb = load_workbook('database.xlsx')
            ws = wb['dataPenjualan']
            for item in pesanan:
                code += str(item[0])
                Produks.append(item[1])
                jumlah_pesanan += item[3]
                total_bayar += item[4]
            produk = ", ".join(Produks)
            RandomKey = "K" + "_" + code + "_" + date.today().strftime("%Y%m%d")
            ws.append([RandomKey, produk, jumlah_pesanan, total_bayar, date.today().strftime("%Y-%m-%d")])
            wb.save('database.xlsx')
            wb.close()

            ws_produk = wb["dataProduk"]
            i = len(pesanan[0])
            for item in pesanan:
                for row in ws_produk.iter_rows(min_row=2):
                    if str(row[0].value) == item[0] and i > 0:
                        row[3].value -= item[3]
                        i -= 1
                    elif i < 0:
                        break
                    
            wb.save('database.xlsx')
            wb.close()
        break
    else:
        print("Perintah tidak dikenali. Silakan coba lagi.")
