from openpyxl import load_workbook


FILE_NAME = "pengelola_lapangan.xlsx"

def baca_exel():
    wb = load_workbook(FILE_NAME)
    sheet_pembayaran = wb["Pembayaran"]
    sheet_pemesanan = wb["Pemesanan"]
    sheet_sewa = wb["Penyewaan"]
    sheet_laporan = wb["Laporan"]
    return wb, sheet_pembayaran, sheet_pemesanan, sheet_sewa, sheet_laporan


def get_status_pembayaran(sheet_pembayaran, id_transaksi):
    for row in sheet_pembayaran.iter_rows(min_row=2, values_only=True):
        if str(row[1]) == str(id_transaksi) and row[5] == "Lunas":
            return "Lunas"
    return "Belum Bayar"


def proses_pembayaran():
    while True:
        wb, sheet_pembayaran, sheet_pemesanan, sheet_sewa, sheet_laporan = baca_exel()
        print("1. Bayar Pemesanan Lapangan")
        print("2. Bayar Penyewaan Alat")
        pilihan = input("Pilih jenis pembayaran (1/2): ")
        if pilihan == "0":
            print("Dibatalkan.\n")
            return

        
        if pilihan == "1":
            data = list(sheet_pemesanan.iter_rows(min_row=2, values_only=True))
            print("\n========== DAFTAR PEMESANAN ==========")
            no = 1
            for row in data:
                status = get_status_pembayaran(sheet_pembayaran, row[0])
                if status == "Belum Bayar":
                    print(f"{row[0]}. {row[1]} — {row[2]} ({row[3]} — {row[4]} jam) Total: Rp{row[5]:,}")
                    no += 1
            if not data:
                print("Belum ada yang harus dibayarkan.")
                print("======================================\n")
                continue      
            
        elif pilihan == "2":
            data = list(sheet_sewa.iter_rows(min_row=2, values_only=True))
            print("\n=============================== DATA PENYEWAAN ===============================")
            print(f"{'ID':<5} {'Nama':<15} {'Alat':<15} {'Durasi':<10} {'Total':<18} {'Tanggal'}")
            print("-"*78)

            for row in data:
                status = get_status_pembayaran(sheet_pembayaran, row[0])
                if status == "Belum Bayar":
                    print(f"{row[0]:<5} {row[1]:<15} {row[2]:<15} {row[3]:} {"jam":<8} Rp {int(row[4]):<15,} {row[5]}")
            if not data:
                print("                              DATA MASIH KOSONG\n")
                continue
            
            


            print("-"*78)
        else:
            print("Pilihan tidak valid!\n")
            continue

        print("\n=== PROSES PEMBAYARAN ===")
        print("Ketik 0 kapan saja untuk membatalkan.\n")
        id_bayar = (input("\nMasukkan ID transaksi yang akan dibayar: "))
        if id_bayar == "0":
            print("Dibatalkan.\n")
            return
        elif id_bayar == "":
            print("Tidak boleh kosong!")
            continue

        data = list(sheet_pembayaran.iter_rows(min_row=2, values_only=True))
        total = None    
        for row in data:    
            if str(row[1]) == id_bayar:     
                total = row[2]             
                break

        if total is None:
            print("ID tidak ditemukan!\n")
            continue


        
        print("\nPilih metode pembayaran:")
        print("1. Tunai")
        print("2. Non Tunai")
        metode = input("Pilih (1/2): ")
        if metode == "0":
            print("Dibatalkan.\n")
            return
        elif metode == "1":
            metode_str = "Tunai"
        elif metode == "2":
            metode_str = "Non Tunai"
        else:
            print("Pilihan tidak valid!\n")
            continue

    
        target_row = None
        for r in range(2, sheet_pembayaran.max_row + 1):
            if str(sheet_pembayaran.cell(row=r, column=2).value) == id_bayar:
                target_row = r
                break

        if target_row is None:
            print("ID tidak ditemukan!\n")
            return

        sheet_pembayaran.cell(row=target_row, column=5).value = metode_str
        sheet_pembayaran.cell(row=target_row, column=6).value = "Lunas"

        pilih = pilihan

        if pilih == "1":
            ba = None
            for row in range(2, sheet_pemesanan.max_row + 1):
                id = sheet_pemesanan[f"A{row}"].value

                if int(id) == int(id_bayar):
                    ba = row
                    ttpem = int(sheet_pemesanan[f"F{ba}"].value)
                    nilai_lama = sheet_laporan.cell(row=2, column=2).value
                    if nilai_lama is None:
                        sheet_laporan.cell(row=2, column=1).value = ttpem
                    else:
                        sheet_laporan.cell(row=2, column=1).value = nilai_lama + ttpem
                    break


        elif pilih == "2":
            ba = None
            for row in range(2, sheet_sewa.max_row + 1):
                id = sheet_sewa[f"A{row}"].value

                if int(id) == int(id_bayar):
                    ba = row
                    ttse = int(sheet_sewa[f"E{ba}"].value)
                    nilai_lama = sheet_laporan.cell(row=2, column=2).value
                    if nilai_lama is None:
                        sheet_laporan.cell(row=2, column=2).value = ttse
                    else:
                        sheet_laporan.cell(row=2, column=2).value = nilai_lama + ttse
                    break

            

        wb.save(FILE_NAME)
        print(f"Pembayaran berhasil! Jumlah yang dibayar: Rp {int(total):,} ({metode_str})\n")



def tampil_pembayaran():
    _, sheet_pembayaran, _, _, _ = baca_exel()
    data = list(sheet_pembayaran.iter_rows(min_row=2, values_only=True))

    print("\n======================================== DATA PEMBAYARAN =======================================")
    print(f"{'ID Bayar':<15} {'ID Transaksi':<18} {'Jumlah':<15} {'Tanggal':<16} {'Metode':<16} {'Status'}")
    print("-"*96)
    if not data:
        print("                         BELUM ADA YANG HARUS DIBAYARKAN\n")
        return

    for row in data:
        print(f"{row[0]:<15} {row[1]:<18} Rp {int(row[2]):<12,} {row[3]:<16} {row[4]:<16} {row[5]}")
    print("-"*96)
    input("Tekan Enter untuk kembali...")


def menu_kelola_pembayaran():
    while True:
        print("\n===== KELOLA PEMBAYARAN =====")
        print("1. Proses Pembayaran")
        print("2. Tampilkan Pembayaran")
        print("3. Kembali ke Menu Utama")
        print("=================================")

        pilih = input("Pilih menu (1-3): ")

        if pilih == "1":
            proses_pembayaran()
        elif pilih == "2":
            tampil_pembayaran()
        elif pilih == "3":
            break
        else:
            print("Pilihan tidak valid!\n")