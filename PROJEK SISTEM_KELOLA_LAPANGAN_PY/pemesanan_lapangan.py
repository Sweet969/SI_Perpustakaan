from openpyxl import load_workbook
from datetime import datetime
from jadwal_lapangan import tampilkan_jadwal_lapangan

FILE_NAME = "pengelola_lapangan.xlsx"


def menu_kelola_pemesanan():
    while True:
        print("\n===== MENU PEMESANAN LAPANGAN =====")
        print("1. Tambah Pemesanan")
        print("2. Tampilkan Pemesanan")
        print("3. Edit Pemesanan")
        print("4. Hapus Pemesanan")
        print("5. Kembali")
        pilih = input("Pilih menu (1-5): ")

        if pilih == "1":
            tambah_pemesanan()
        elif pilih == "2":
            tampilkan_pemesanan()
        elif pilih == "3":
            edit_pemesanan()
        elif pilih == "4":
            hapus_pemesanan()
        elif pilih == "5":
            break
        else:
            print("Pilihan salah, coba lagi!\n")


def tambah_pemesanan():
    while True:
        wb = load_workbook(FILE_NAME)
        sheet_lap = wb["Lapangan"]
        sheet_jadwal = wb["Jadwal"]
        sheet_pemesanan = wb["Pemesanan"]
        sheet_pembayaran = wb["Pembayaran"]

        data = list(sheet_lap.iter_rows(min_row=2, values_only=True))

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

        id = input("Masukan ID Pemesanan : ").strip()
        if id == "0":
            return
        elif not id.isdigit() or id == "":
            print("Harus angka!")
            continue

        nama = input("Nama Pemesan : ").strip()
        if nama == "0":
            return
        elif nama == "" or not nama.isalpha():
            print("Nama harus huruf!")
            continue
        
        while True:
            id_lap = input("Masukkan ID lapangan yang ingin dipesan : ")
            if id_lap == "0":
                return
            elif not id.isdigit() or id == "":
                print("Harus angka!")
                continue

            nama_lap = None
            harga = 0
            for row in sheet_lap.iter_rows(min_row=2, values_only=True):
                if str(row[0]) == id_lap:
                    nama_lap = row[1]
                    harga = int(row[3])
                    break

            if nama_lap is None:
                print("ID Lapangan tidak ditemukan!\n")
                continue 
            break


        tampilkan_jadwal_lapangan(id_lap)

        while True:
            jam_mulai = int(input("Jam mulai : "))
            if jam_mulai == 0:
                return
            durasi = int(input("Durasi (jam) : "))
            if durasi == 0:
                return
            jam_selesai = jam_mulai + durasi

        
            if jam_mulai < 10 or jam_selesai > 22:
                print("\nJadwal melewati jam operasional (10:00–22:00)\n")
                continue

            tanggal = datetime.today().strftime("%Y-%m-%d")

    
            bentrok = False
            for row in sheet_jadwal.iter_rows(min_row=2, values_only=True):
                id_db, tgl_db, mulai, selesai, *_ = row
                if str(id_db) == str(id_lap) and tgl_db == tanggal:
                    if jam_mulai < selesai and jam_selesai > mulai:
                        bentrok = True
                        break

            if bentrok:
                print("\nJadwal bertabrakan dengan pemesanan lain!\n")
                tampilkan_jadwal_lapangan(id_lap)
                continue
            break  
        total = harga * durasi
        nos = [c.value for c in sheet_pembayaran['A'][1:] if c.value is not None]
        no = int(max(nos)) + 1 if nos else 1
        mulai_dari = sheet_pembayaran.max_row + 1
            
        sheet_pembayaran.cell(row=mulai_dari, column=1).value = no   
        sheet_pembayaran.cell(row=mulai_dari, column=2).value = id
        sheet_pembayaran.cell(row=mulai_dari, column=3).value = total
        sheet_pembayaran.cell(row=mulai_dari, column=4).value = tanggal
        sheet_pembayaran.cell(row=mulai_dari, column=5).value = 'Belum Bayar'
        sheet_pembayaran.cell(row=mulai_dari, column=6).value = 'Belum Lunas'

        sheet_jadwal.append([id_lap, tanggal, jam_mulai, jam_selesai, nama, total])
        sheet_pemesanan.append([id, nama, nama_lap, tanggal, durasi, total])
        
        wb.save(FILE_NAME)

        print("\nPemesanan berhasil ditambahkan!\n")
        
        tampilkan_jadwal_lapangan(id_lap)
        tampilkan_pemesanan()


def tampilkan_pemesanan():
    wb = load_workbook(FILE_NAME)
    sh = wb["Pemesanan"]

    print("\n========== DAFTAR PEMESANAN ==========")
    no = 1
    for row in sh.iter_rows(min_row=2, values_only=True):
        print(f"{no}. {row[1]} — {row[2]} ({row[3]} — {row[4]} jam) Total: Rp{row[5]:,}")
        no += 1
    if no == 1:
        print("Belum ada pemesanan.")
    print("======================================\n")


def edit_pemesanan():
    while True:
        wb = load_workbook(FILE_NAME)
        sh = wb["Pemesanan"]
        sj = wb["Jadwal"]
        sl = wb["Lapangan"]
        sp = wb["Pembayaran"]

        tampilkan_pemesanan()
        print('"0" Kembali')
        nomor = input("Masukkan nomor pemesanan yang ingin diedit: ")
        
        if nomor == "0":
            return
        elif not nomor.isdigit():
            print("Nomor tidak valid!\n")
            continue

        nomor = int(nomor)
        target_row = nomor + 1
        if target_row > sh.max_row:
            print("Nomor tidak ditemukan!\n")
            continue

        print("\nTekan Enter jika tidak ingin mengubah nilai.")

        lapangan = sh.cell(row=target_row, column=2).value
        for row in sj.iter_rows(min_row=2, values_only=True):
            if row[4] == lapangan:
                id_lap =row[0]
                break


        nama = input("Nama penyewa baru: ")
        if nama == "0":
            return
        tampilkan_jadwal_lapangan(id_lap)
        jam_mulai = int(input("Masukan jam mulai baru: "))
        if jam_mulai == "0":
            return
        durasi = int(input("Durasi baru (jam): "))
        if durasi =="0":
            return

        if nama != "":
            sh.cell(row=target_row, column=2).value = nama
            sj.cell(row=target_row, column=5).value = nama
        if jam_mulai != "":
            jam_selesai = jam_mulai + durasi
            if jam_mulai < 10 or jam_selesai > 22:
                print("\nJadwal melewati jam operasional (10:00–22:00)\n")
                continue

            tanggal = datetime.today().strftime("%Y-%m-%d")
            bentrok = False
            for row in sj.iter_rows(min_row=2, values_only=True):
                id_db, tgl_db, mulai, selesai, *_ = row
                if str(id_db) == str(id_lap) and tgl_db == tanggal:
                    if jam_mulai < selesai and jam_selesai > mulai:
                        bentrok = True
                        break

            if bentrok:
                print("\nJadwal bertabrakan dengan pemesanan lain!\n")
                tampilkan_jadwal_lapangan(id_lap)
                continue
            sj.cell(row=target_row, column=3).value = jam_mulai
            sj.cell(row=target_row, column=4).value = jam_mulai + durasi
        if durasi != "":
            baris_nama = sh.cell(row=target_row, column=3).value
            for row in sl.iter_rows(min_row=2, values_only=True):
                if row[1] == baris_nama:
                    harga = row[3]
                    harga = int(harga)
                    break
            sh.cell(row=target_row, column=5).value = durasi
            sh.cell(row=target_row, column=6).value = durasi * harga
            sj.cell(row=target_row, column=6).value = durasi * harga

            baris_id = sh.cell(row=target_row, column=1).value
            for i, row in enumerate(sp.iter_rows(min_row=2, values_only=True), start=2):
                if row[1] == baris_id:
                    rowl = list(row)
                    rowl[2] = durasi * harga
                    sp.cell(row=i, column=3, value=rowl[2])
                    break

            


        wb.save(FILE_NAME)
        print("Data pemesanan berhasil diperbarui!\n")


def hapus_pemesanan():
    while True:
        wb = load_workbook(FILE_NAME)
        sh = wb["Pemesanan"]
        sj = wb["Jadwal"]
        sp = wb["Pembayaran"]

        tampilkan_pemesanan()
        print('"0" Kembali')
        nomor = input("Masukkan nomor pemesanan yang ingin dihapus: ")
        
        if nomor == "0":
            return
        elif not nomor.isdigit():
            print("Nomor tidak valid!\n")
            continue

        nomor = int(nomor)
        target_row = nomor + 1
        if target_row > sh.max_row:
            print("Nomor tidak ditemukan!\n")
            continue
        
        hapus = None
        nama = sh.cell(row=target_row, column=2).value
        for no, row in enumerate(sj.iter_rows(min_row=2, values_only=True), start=2):
            if row[4] == nama:
                hapus = no
                break

        baris_id = sh.cell(row=target_row, column=1).value
        for no, row in enumerate(sp.iter_rows(min_row=2, values_only=True), start=2):
            if row[1] == baris_id:
                status = row[5]
                hapus = no
                if status == "Belum Lunas":
                    sp.delete_rows(hapus)
                    break
                else:
                    break
                

        sj.delete_rows(hapus)
        sh.delete_rows(target_row)
        wb.save(FILE_NAME)
        print("Pemesanan berhasil dihapus!\n")