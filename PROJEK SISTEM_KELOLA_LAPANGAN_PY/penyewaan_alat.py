from openpyxl import load_workbook
from datetime import datetime

FILE_NAME = "pengelola_lapangan.xlsx"

def load_excel():
    wb = load_workbook(FILE_NAME)
    sheet = wb["Penyewaan"]
    sheet_pembayaran = wb["Pembayaran"]
    sheet_laporan = wb["Laporan"]
    return wb, sheet, sheet_pembayaran, sheet_laporan

def penyewaan():
    while True:
        print("\n========== ALAT ==========")
        print("1. Tambah Alat Penyewaan")
        print("2. Hapus ALat Penyewaan")
        print("3. Kembali")
        print("=================================")
        pilih = input("Masukan pilihan(1-2) : ")
        if pilih == "1":
            alat_penyewaan()
        elif pilih == "2":
            hape()  
        elif pilih == "3":
            return
        else:
            print("Pilihan tidak valid!")
            continue

def hape():
    while True:
        wb = load_workbook(FILE_NAME)
        sa = wb["Alat"]
        a = list(sa.iter_rows(min_row=2, values_only=True))

        print("\n===================== DATA ALAT =====================")
        print(f"{'No':<12}{'Nama Alat':<20} {'Harga per Jam':<15}")
        print("-" * 53)

        if not a:
            print("                  DATA MASIH KOSONG\n")
            return
        n = 1
        for row in a:
            al, hargaal = row
            print(f"{n}.          {al:<20} Rp {int(hargaal):,}")
            n += 1

        print("-" * 53)
        print("0. Kembali\n")
        target = sa.max_row 
    

        id_al = input("Masukan no alat yang dipilih : ")

        if id_al == "0":
            return

        if id_al == "" or not id_al.isdigit():
            print("Pilihan Tidak Valid!")
            continue

        id_al = int(id_al)

       
        if id_al < 1 or id_al > (target - 1): 
            print("Pilihan ID tidak valid!")
            continue

    
        row_excel = id_al + 1  

        sa.delete_rows(row_excel)
        wb.save(FILE_NAME)

        print("Data berhasil dihapus!")



def alat_penyewaan():
        while True:
            wb = load_workbook(FILE_NAME)
            sa = wb["Alat"]
            print("\n=== Tambah Alat Penyewaan ===")
            print("Ketik 0 kapan saja untuk membatalkan.\n")
            alat = input("Masukan alat baru : ").strip()
            if alat == "0":
                print("Kembali!")
                return
            elif not alat.isalpha() or alat == "":
                print("Pilihan tidak valid!")
                continue

            harga = input ("Masukan harga barang per jam : ").strip()
            if harga == "0":
                print("Kembali!")
                return
            elif not harga.isdigit() or harga == "":
                print("Pilihan tidak valid!")
                continue

            sa.append([alat, harga])
            wb.save(FILE_NAME)


            

def tambah_penyewaan():
    while True:
        wb, sheet, sheet_pembayaran, _ = load_excel()
        sa = wb["Alat"]
        sp = wb["Pemesanan"]
        print("\n=== Tambah Penyewaan ===")
        print("Ketik 0 kapan saja untuk membatalkan.\n")

        tanggal = datetime.now().strftime("%d-%m-%Y")
        data = list(sp.iter_rows(min_row=2, values_only=True))

        print("\n================================= DATA Pemesan =================================")
        print(f"{'ID':<5} {'Nama Pemesan':<20} {'Lapangan':<12} {"tanggal":<12} {"Durasi":<12} {'Total':<15}")
        print("-" * 80)

        if not data:
            print("                  DATA MASIH KOSONG\n")
            return

        for row in data:
            id_pe, nama, nama_lap, tanggal, durasi, harga = row
            print(f"{id_pe:<5} {nama:<20} {nama_lap:<12} {tanggal:<12} {str(durasi) + '/jam':<9} Rp {int(harga):,}")

        print("-" * 80)
        print("0. Kembali\n")

        idlp = input("Masukan ID Pemesan : ").strip()
        if idlp == "0":
            return
        elif not idlp.isdigit() or idlp == "0":
            print("Pilihan tidak valid!")
            continue

        lap = None
        for row in sp.iter_rows(min_row=2, values_only=True):
            if idlp == row[0]:
                lap = row[2]
                break

        if lap is None:
            print("Masukan ID yang sesuai!")
            continue

        a = list(sa.iter_rows(min_row=2, values_only=True))

        print("\n===================== DATA ALAT =====================")
        print(f"{'Nama Alat':<20} {'Harga per Jam':<15}")
        print("-" * 53)

        if not a:
            print("                  DATA MASIH KOSONG\n")
            return

        n = 1
        for row in a:
            al, hargaal = row
            print(f"{n}. {al:<20} Rp {int(hargaal):,}")
            n += 1

        print("-" * 53)
        print("0. Kembali\n")
        id_al = input("Masukan no alat yang dipilih : ")
        nm = None
        for i, row in enumerate(sa.iter_rows(min_row=2, values_only=True), start=1):
            if i == int(id_al):
                har = row[1]
                nm = row[0]
                break
        if nm is None:
            print("Pilihan ID tidak valid!")
            continue
        
        id_sewa = input("Masukan ID sewa : ")
        if id_sewa == "0":
            return
        if id_sewa == "":
            continue

        nos = [c.value for c in sheet_pembayaran['A'][1:] if c.value is not None]
        no = int(max(nos)) + 1 if nos else 1
        mulai_dari = sheet_pembayaran.max_row + 1
            
        sheet_pembayaran.cell(row=mulai_dari, column=1).value = no 
        sheet_pembayaran.cell(row=mulai_dari, column=2).value = id_sewa  
        sheet_pembayaran.cell(row=mulai_dari, column=3).value = har
        sheet_pembayaran.cell(row=mulai_dari, column=4).value = tanggal
        sheet_pembayaran.cell(row=mulai_dari, column=5).value = 'Belum Bayar'
        sheet_pembayaran.cell(row=mulai_dari, column=6).value = 'Belum Lunas'
        har = int(har)
        sheet.append([id_sewa, nama, nm, durasi, har, tanggal])
        wb.save(FILE_NAME)
        print(f"Penyewaan berhasil! Total bayar: Rp {int(har):,}\n")

def tampil_penyewaan():
    _, sheet, *_ = load_excel()
    data = list(sheet.iter_rows(min_row=2, values_only=True))

    print("\n=============================== DATA PENYEWAAN ===============================")
    print(f"{'ID':<5} {'Nama':<15} {'Alat':<15} {'Durasi':<10} {'Total':<18} {'Tanggal'}")
    print("-"*78)

    if not data:
        print("                        DATA MASIH KOSONG\n")
        return

    for row in data:
        print(f"{row[0]:<5} {row[1]:<15} {row[2]:<15} {row[3]:} {"jam":<8} Rp {int(row[4]):<15,} {row[5]}")

    print("-"*78)
    return


def edit_penyewaan():
    while True:
        wb, sheet, sheet_pembayaran, _ = load_excel()

        tampil_penyewaan()

        print("Ketik 0 untuk membatalkan.")
        edit_id = input("Masukkan ID penyewaan yang ingin diedit: ")

        if edit_id == "0":
            print("Dibatalkan.\n")
            return

        try:
            edit_id = int(edit_id)
        except:
            print("ID tidak valid!\n")
            continue

        row_found = None
        for row in sheet.iter_rows(min_row=2):
            if row[0].value == edit_id:
                row_found = row
                break

        if row_found is None:
            print("ID tidak ditemukan!\n")
            continue

        print("\nTekan Enter untuk tidak mengubah nilai.")

        nama = input(f"Nama ({row_found[1].value}): ").strip()
        if nama == "":
            nama = row_found[1].value


        sa = wb["Alat"]
        alat_data = list(sa.iter_rows(min_row=2, values_only=True))  

        print("\nDaftar alat tersedia:")
        print(f"{'No':<5} {'Nama Alat':<20} {'Harga/Jam'}")
        print("-" * 40)

        for i, alat in enumerate(alat_data, start=1):
            print(f"{i:<5} {alat[0]:<20} Rp {int(alat[1]):,}")

        pilih = input(f"Pilih alat ({row_found[2].value}): ").strip()

        if pilih == "":
            alat_dipilih = row_found[2].value
            harga_baru = row_found[4].value / row_found[3].value  
        else:
            try:
                pilih = int(pilih)
                alat_dipilih, harga_baru = alat_data[pilih - 1]
            except:
                print("Pilihan alat tidak valid!")
                continue

        durasi = input(f"Durasi ({row_found[3].value}): ").strip()
        if durasi == "":
            durasi = row_found[3].value
        else:
            durasi = float(durasi)

        total = int(harga_baru * durasi)

        
        row_found[1].value = nama
        row_found[2].value = alat_dipilih
        row_found[3].value = durasi
        row_found[4].value = total
        row_found[5].value = datetime.now().strftime("%d-%m-%Y")

    
        for row in sheet_pembayaran.iter_rows(min_row=2):
            if row[1].value == edit_id:
                row[2].value = total   
                row[4].value = datetime.now().strftime("%d-%m-%Y")
                break

        wb.save(FILE_NAME)
        print("\nData berhasil diperbarui!\n")



def hapus_penyewaan():
    while True:
        wb, sheet, sheet_pembayaran, _ = load_excel()  
        tampil_penyewaan()
        print("Ketik 0 untuk membatalkan.")

        id = input("Masukkan ID penyewaan yang ingin dihapus: ")
        if id == "0":
            print("Dibatalkan.\n")
            return

        try:
            id = int(id)
        except:
            print("ID harus angka!\n")
            return
        
        hapus = None
        for no, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            if int(row[0]) == int(id):
                hapus = no
                sheet.delete_rows(hapus)
                break

        if hapus is None:
            print("ID tidak ditemukan!\n")
            continue

        for no, row in enumerate(sheet_pembayaran.iter_rows(min_row=2, values_only=True), start=2):
            if row[1] == id:
                status = row[5]
                hapus = no
                if status == "Belum Lunas":
                    sheet_pembayaran.delete_rows(hapus)
                    break
                else:
                    break
        wb.save(FILE_NAME)
        print("Data berhasil dihapus!\n")
                
def menu_kelola_penyewaan():
    while True:
        print("\n===== KELOLA PENYEWAAN ALAT =====")
        print("1. Tambah Alat Penyewaan")
        print("2. Tambah Pesanan Penyewaan")
        print("3. Tampilkan Penyewaan")
        print("4. Edit Penyewaan")
        print("5. Hapus Penyewaan")
        print("6. Kembali ke Menu Utama")
        print("=================================")

        pilih = input("Pilih menu (1-5): ")

        if pilih == "1":
            penyewaan()
        elif pilih == "2":
            tambah_penyewaan()
        elif pilih == "3":
            tampil_penyewaan()
        elif pilih == "4":
            edit_penyewaan()
        elif pilih == "5":
            hapus_penyewaan()
        elif pilih == "6":
            break
        else:
            print("Pilihan tidak valid!\n")