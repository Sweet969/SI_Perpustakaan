from openpyxl import load_workbook
from jadwal_lapangan import tampilkan_jadwal_lapangan

FILE_NAME = "pengelola_lapangan.xlsx"


def load_excel():
    wb = load_workbook(FILE_NAME)
    sheet = wb["Lapangan"]
    return wb, sheet


def pilih_jenis_lapangan():
    print("\nPilih Jenis Lapangan:")
    print("1. Badminton")
    print("2. Futsal")
    print("3. Basket")
    print("4. Voli")

    while True:
        pilih = input("Pilih (1-4): ")

        if pilih == "0":
            return "0"
        elif pilih == "1":
            return "Badminton"
        elif pilih == "2":
            return "Futsal"
        elif pilih == "3":
            return "Basket"
        elif pilih == "4":
            return "Voli"
        else:
            print("Pilihan tidak valid! Silakan ulangi.")


def tambah_data_lapangan():
    wb, sheet    = load_excel()

    print("\n=== Tambah Data Lapangan ===")
    print("Ketik 0 kapan saja untuk membatalkan.\n")

    while True:
        id_lap = input("Masukan ID : ")
        if id_lap == "0":
            print("Dibatalkan.\n")
            return
        elif id_lap == "":
            print("Tidak bisa dikosongkan!")
            continue
        elif not id_lap.isdigit():
            print("Tidak boleh huruf! gunakan angka")
            continue
            
        
        id_sudah_ada = False
        for row in sheet.iter_rows(min_row=2, values_only=True):
            if str(row[0]) == id_lap:
                id_sudah_ada = True
                break
        
        if id_sudah_ada:
            print("ID sudah digunakan! Masukkan ID lain.")
            continue
        else:
            break


    nama = input("Nama Lapangan : ")
    if nama == "0":
        print("Dibatalkan.\n")
        return

    jenis = pilih_jenis_lapangan()
    if jenis == "0":  
        print("Dibatalkan.\n")
        return

    harga = input("Harga per Jam : ")
    if harga == "0":
        print("Dibatalkan.\n")
        return

    sheet.append([id_lap, nama, jenis, harga])
    wb.save(FILE_NAME)

    print("Data berhasil ditambahkan!\n")


def tampil_lapangan():
    while True:
        wb = load_workbook(FILE_NAME)
        sheet = wb["Lapangan"]

        data = list(sheet.iter_rows(min_row=2, values_only=True))

        print("\n=================== DATA LAPANGAN ===================")
        print(f"{'ID':<5} {'Nama Lapangan':<20} {'Jenis':<12} {'Harga per Jam':<15}")
        print("-" * 53)

        if not data:
            print("                  DATA MASIH KOSONG\n")
            return

        for row in data:
            id_lap, nama, jenis, harga = row
            print(f"{id_lap:<5} {nama:<20} {jenis:<12} Rp {int(harga):,}")

        print("-" * 53)
        print("0. Kembali\n")

        pilih = input("Masukkan ID lapangan untuk lihat detail: ")

        
        if pilih == "0":
            print("Kembali...\n")
            return

    
        detail = None
        for row in data:
            if str(row[0]) == str(pilih):
                detail = row
                break

        if detail is None:
            print("ID tidak ditemukan!\n")
            continue
            

        id_lap, nama, jenis, harga = detail

        while True:
    
            print("\n===== DETAIL LAPANGAN =====")
            print(f"ID       : {id_lap}")
            print(f"Nama     : {nama}")
            print(f"Jenis    : {jenis}")
            print(f"Harga    : Rp {int(harga):,} / jam")

            print("\n1. Lihat Jadwal Hari ini")
            print("2. Kembali")
            opsi = input("Pilih (1/2): ")

            if opsi == "1":
                tampilkan_jadwal_lapangan(id_lap) 
            elif opsi == "2":
                return
            else:
                print("Pilihan tidak valid!\n")
                continue


def edit_data_lapangan():
    wb, sheet = load_excel()

    print("\n=== Edit Data Lapangan ===")
    print("Daftar ID Lapangan:")

    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(f"- ID {row[0]} | {row[1]} ({row[2]})")

    print("\nKetik 0 untuk membatalkan.")

    edit_id = input("Masukkan ID yang ingin diedit: ")
    if edit_id == "0":
        print("Dibatalkan.\n")
        return

    row_found = None
    for row in sheet.iter_rows(min_row=2):
        if str(row[0].value) == str(edit_id):
            row_found = row
            break

    if row_found is None:
        print("ID tidak ditemukan!\n")
        return

    print("\nTekan Enter untuk tidak mengubah nilai.")

    nama = input("Nama Baru              : ")
    if nama == "0":
        print("Dibatalkan.\n")
        return

    jenis = pilih_jenis_lapangan()
    if jenis == "0":   
        print("Dibatalkan.\n")
        return

    harga = input("Harga per Jam Baru     : ")
    if harga == "0":
        print("Dibatalkan.\n")
        return

    if nama.strip() != "":
        row_found[1].value = nama
    if jenis.strip() != "":
        row_found[2].value = jenis
    if harga.strip() != "":
        row_found[3].value = harga

    wb.save(FILE_NAME)
    print("Data berhasil diperbarui!\n")

def hapus_data_lapangan():
    wb, sheet = load_excel()

    print("\n=== Hapus Data Lapangan ===")
    print("Daftar ID Lapangan:")

    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(f"- ID {row[0]} | {row[1]} ({row[2]})")

    print("\nKetik 0 untuk membatalkan.")

    hapus_id = input("Masukkan ID yang ingin dihapus: ")
    if hapus_id == "0":
        print("Dibatalkan.\n")
        return

    for i in range(2, sheet.max_row + 1):
        if str(sheet.cell(row=i, column=1).value) == str(hapus_id):
            sheet.delete_rows(i)
            wb.save(FILE_NAME)
            print("Data berhasil dihapus!\n")
            return

    print("ID tidak ditemukan!\n")

def menu_kelola_lapangan():
    while True:
        print("\n===== KELOLA DATA LAPANGAN =====")
        print("1. Tambah Data")
        print("2. Tampil Data")
        print("3. Edit Data")
        print("4. Hapus Data")
        print("5. Kembali ke Menu Utama")
        print("=================================")

        pilih = input("Pilih menu (1-5): ")

        if pilih == "1":
            tambah_data_lapangan()
        elif pilih == "2":
            tampil_lapangan()
        elif pilih == "3":
            edit_data_lapangan()
        elif pilih == "4":
            hapus_data_lapangan()
        elif pilih == "5":
            break
        else:
            print("Pilihan tidak valid!\n")