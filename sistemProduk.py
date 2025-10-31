from ast import Break
import os
from openpyxl import Workbook, load_workbook
from tabulate import tabulate

# Lokasi file Excel eksternal
FILE_PATH = r'database.xlsx'
SHEET_NAME = 'dataProduk'

if not os.path.exists(FILE_PATH):
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append(["Kode", "Jenis Produk", "Harga", "Stock"])
    wb.save(FILE_PATH)
    wb.close()
else:
    wb = load_workbook(FILE_PATH)
    if "dataPenjualan" not in wb.sheetnames:
        wb.create_sheet("dataPenjualan")
        ws = wb["dataPenjualan"]
        ws.append(["Kode Pesanan", "Nama Pesanan", "Jumlah Pesanan", "Total Harga"])
        wb.save(FILE_PATH)
    elif SHEET_NAME not in wb.sheetnames:
        wb.create_sheet(SHEET_NAME)
        ws = wb[SHEET_NAME]
        ws.append(["Kode", "Jenis Produk", "Harga", "Stock"])
        wb.save(FILE_PATH)
    wb.close()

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

# Fungsi tambah data
def tambah_data(Kode, JenisPotong, Harga, Stok):
    wb = load_workbook('database.xlsx')
    ws = wb['dataProduk']

    # Cek apakah ID sudah ada
    id_sudah_ada = False
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] == Kode:
            id_sudah_ada = True
            break

    if id_sudah_ada:
        print(f"⚠️ Kode {Kode} sudah ada, data tidak ditambahkan.")
    else:
        ws.append([Kode.upper(), JenisPotong,Harga, Stok])
        wb.save('database.xlsx')
        print(f"✅ Data dengan Kode {Kode} berhasil ditambahkan.")

    wb.close()


# Fungsi hapus data berdasarkan Kode
def hapus_data(Kode_target):
    wb = load_workbook(FILE_PATH)
    ws = wb[SHEET_NAME]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    ws.delete_rows(2, ws.max_row)
    for row in rows:
        if row[0] != Kode_target:
            ws.append(row)
    wb.save(FILE_PATH)
    wb.close()
    print(f"🗑️ Data dengan Kode {Kode_target} berhasil dihapus.")

def update_data_kode(Kode_target, jenis_potong_baru=None, harga_baru=None, stok_baru=None):
    wb = load_workbook('database.xlsx')
    ws = wb['dataProduk']  

    updated = False
    for row in ws.iter_rows(min_row=2):  # Lewati header
        kode = row[0].value  # Kolom ke-1 adalah Kode
        print(row[0].value, row[1].value, row[2].value, row[3].value)
        if kode == Kode_target:
            if jenis_potong_baru is not None:
                row[1].value = jenis_potong_baru  # Kolom JenisPotong
            if harga_baru is not None:
                row[2].value = harga_baru  # Kolom Harga
            if stok_baru is not None:
                row[3].value = stok_baru  # Kolom Stok
            updated = True
            break

    if updated:
        wb.save('database.xlsx')
        print(f"✅ Data dengan Kode {Kode_target} berhasil diupdate.")
    else:
        print(f"⚠️ Data dengan Kode {Kode_target} tidak ditemukan.")
    wb.close()

def tambah_stok(Kode_target, tambahan_stok):
    wb = load_workbook('database.xlsx')
    ws = wb['dataProduk']  

    updated = False
    for row in ws.iter_rows(min_row=2):  # Lewati header
        kode = row[0].value  # Kolom ke-1 adalah Kode
        if kode == Kode_target:
            row[3].value += tambahan_stok  # Kolom Stok
            updated = True
            break

    if updated:
        wb.save('database.xlsx')
        print(f"✅ Stok dengan Kode {Kode_target} berhasil ditambahkan.")
    else:
        print(f"⚠️ Data dengan Kode {Kode_target} tidak ditemukan.")
    wb.close()

#Sistem

while True:
    command = input("Masukkan Perintah (create(Tambah)/read(Tampilkan)/update(Ubah)/delete(Hapus)/tambah_stok) atau 'exit' untuk keluar: ")
    if command.lower() == 'create':
        JenisPotong = input("Masukkan Jenis Potong: ")
        while True:
            wb = load_workbook(FILE_PATH)
            ws = wb[SHEET_NAME]
            try:
                Kode = str(input("Masukkan Kode: "))
                if len(str(Kode)) == 1 or len(str(Kode)) == 2:
                    while True:
                        id_sudah_ada = False
                        for row in ws.iter_rows(min_row=2, values_only=True):
                            if row[0] == Kode.upper():
                                id_sudah_ada = True
                                break

                        if id_sudah_ada:
                            print(f"⚠️ Kode {Kode} sudah ada, silakan masukkan Kode lain.")
                            Kode = input("Masukkan Kode: ")
                        else:
                            Break = True
                            break

                    if Break:
                        break
                else:
                    print("Kode harus 1 atau 2 angka. Silakan coba lagi.")
                    continue
            except ValueError:
                print("Kode harus berupa 1 atau 2 angka. Silakan coba lagi.")
                continue
        while True:
            try:
                Harga = int(input("Masukkan Harga: "))
                if len(str(Harga)) <= 3:
                    print("Harga harus lebih dari 3 digit. Silakan coba lagi.")
                else:
                    break
            except ValueError:
                print("Harga harus berupa angka. Silakan coba lagi.")
        while True:
            try:
                Stok = float(input("Masukkan Stok: "))
                if Stok <= 0:
                    print("Stok harus lebih dari 0. Silakan coba lagi.")
                    continue    
                else:
                    break
            except ValueError:
                print("Stok harus berupa angka. Silakan coba lagi.")

        tambah_data(Kode, JenisPotong, Harga, Stok)

    elif command.lower() == 'read':

        ambil_data()

    elif command.lower() == 'update':
        wb = load_workbook(FILE_PATH)
        ws = wb[SHEET_NAME]
        while True:
            try:
                Kode_target = input("Masukkan Kode yang ingin diupdate: ")
                if len(str(Kode_target)) == 2 or len(str(Kode_target)) == 1:
                    id_sudah_ada = False
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if row[0] == Kode_target:
                            id_sudah_ada = True
                            break

                    if not id_sudah_ada:
                        print(f"⚠️ Kode {Kode_target} tidak ditemukan.")
                if id_sudah_ada:
                    break
                else:
                    print("Kode harus 1 atau 2 angka. Silakan coba lagi.")
                    continue
            except ValueError:
                print("Kode harus berupa nomor. Silakan coba lagi.")
                continue
        wb.close()
        JenisPotong = input("Masukkan Nama Jenis Potong baru (Kosongkan jika tidak ingin mengubah): ")
        print("Kode tidak dapat diubah.")
        while True:
            try:
                Harga_baru = int(input("Masukkan Nominal Harga baru: "))
                if len(str(Harga_baru)) <= 3:
                    print("Nominal Harga harus lebih dari 3 digit. Silakan coba lagi.")
                else:
                    break
            except ValueError:
                print("Nominal Harga harus berupa angka. Silakan coba lagi.")
        while True:
            try:
                Stok_baru = int(input("Masukkan Stok baru: "))
                if Stok_baru < 0:
                    print("Stok harus lebih dari 0. Silakan coba lagi.")
                else:
                    break
            except ValueError:
                print("Stok harus berupa angka. Silakan coba lagi.")
        update_data_kode(Kode_target, JenisPotong if JenisPotong != "" else None, Harga_baru if Harga_baru != "" else None, Stok_baru if Stok_baru != "" else None)

    elif command.lower() == 'delete':
        wb = load_workbook(FILE_PATH)
        ws = wb[SHEET_NAME]
        while True:
            try:
                Kode_target = input("Masukkan Kode yang ingin didelete: ")
                if len(str(Kode_target)) == 2 or len(str(Kode_target)) == 1:
                    id_sudah_ada = False
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if row[0] == Kode_target:
                            id_sudah_ada = True
                            break

                    if not id_sudah_ada:
                        print(f"⚠️ Kode {Kode_target} tidak ditemukan.")
                if id_sudah_ada:
                    break
                else:
                    print("Kode harus 1 atau 2 angka. Silakan coba lagi.")
                    continue
            except ValueError:
                print("Kode harus berupa nomor. Silakan coba lagi.")
                continue
        while True:
            confirm = input(f"Apakah Anda yakin ingin menghapus data dengan Kode {Kode_target}? (y/n): ")
            if confirm.lower() == 'y':
                hapus_data(Kode_target)
                break
            elif confirm.lower() == 'n':
                print("Penghapusan dibatalkan.")
                break
            else:
                print("Input tidak valid. Silakan masukkan 'y' atau 'n'.")
        
        wb.close()
    elif command.lower() == 'exit':
        print("Keluar dari program.")
        break
    elif command.lower() == 'tambah_stok':
        wb = load_workbook(FILE_PATH)
        ws = wb[SHEET_NAME]
        while True:
            try:
                Kode_target = input("Masukkan Kode yang ingin ditambah stoknya: ")
                if len(str(Kode_target)) == 2 or len(str(Kode_target)) == 1:
                    id_sudah_ada = False
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if row[0] == Kode_target:
                            id_sudah_ada = True
                            break

                    if not id_sudah_ada:
                        print(f"⚠️ Kode {Kode_target} tidak ditemukan.")
                if id_sudah_ada:
                    break
                else:
                    print("Kode harus 1 atau 2 angka. Silakan coba lagi.")
                    continue
            except ValueError:
                print("Kode harus berupa nomor. Silakan coba lagi.")
                continue
        while True:
            try:
                tambahan_stok = int(input("Masukkan jumlah stok yang ingin ditambahkan: "))
                if tambahan_stok <= 0:
                    print("Jumlah stok harus lebih dari 0. Silakan coba lagi.")
                    continue    
                else:
                    break
            except ValueError:
                print("Jumlah stok harus berupa angka. Silakan coba lagi.")
        tambah_stok(Kode_target, tambahan_stok)
        wb.close()
    else:
        print("Perintah tidak dikenali. Silakan coba lagi.")
