import os
from openpyxl import Workbook
from kelola_data_lapangan import menu_kelola_lapangan
from pemesanan_lapangan import menu_kelola_pemesanan
from penyewaan_alat import menu_kelola_penyewaan
from pembayaran_lapangan import menu_kelola_pembayaran
from data_pendapatan import menu_kelola_pendapatan

FILE_NAME = "pengelola_lapangan.xlsx"


def buat_file_excel():
    if not os.path.exists(FILE_NAME):
        wb = Workbook()

  
        sheet = wb.active
        sheet.title = "Lapangan"
        sheet.append(["ID", "Nama Lapangan", "Jenis", "Harga per Jam"])


        ws_jadwal = wb.create_sheet("Jadwal")
        ws_jadwal.append(["ID_Lapangan", "Tanggal", "Jam Mulai", "Jam Selesai", "Nama Pemesan", "Total"])
    
       
        ws_pemesanan = wb.create_sheet("Pemesanan")
        ws_pemesanan.append(["ID Pemesanan", "Nama Pemesan", "Lapangan", "Tanggal", "Durasi (Jam)", "Total"])

       
        ws_bayar = wb.create_sheet("Pembayaran")
        ws_bayar.append(["ID Pembayaran", "ID Transaksi", "Jumlah", "Tanggal", "Metode", "Status"])


        ws_alat = wb.create_sheet("Alat")
        ws_alat.append(["Nama", "Harga"])


        ws_sewa = wb.create_sheet("Penyewaan")
        ws_sewa.append(["ID Sewa", "Nama Penyewa", "Nama Alat", "Durasi (Jam)", "Total", "Tanggal"])

        
        ws_laporan = wb.create_sheet("Laporan")
        ws_laporan.append(["Pendapatan Pemesanan", "Pendapatan Penyewaan", "Total Pendapatan"])
        
        
        wb.save(FILE_NAME)


def main():
    buat_file_excel()  

    while True:
        print("========== SISTEM PENGELOLA LAPANGAN ==========")
        print("1. Kelola Data Lapangan")
        print("2. Kelola Pemesanan")
        print("3. Kelola penyewaan alat")
        print("4. Kelola Pembayaran")       
        print("5. Laporan Pendapatan")
        print("6. Keluar")
        print("===============================================")
        pilihan = input("Pilih menu (1-6): ")

        if pilihan == "1":
            menu_kelola_lapangan()

        elif pilihan == "2":
            menu_kelola_pemesanan()

        elif pilihan == "3":
            menu_kelola_penyewaan()

        elif pilihan == "4":
            menu_kelola_pembayaran()

        elif pilihan == "5":
            menu_kelola_pendapatan()

        elif pilihan == "6":
            print("Program selesai. Terima kasih!")
            break

        else:
            print(" Pilihan tidak valid, coba lagi!\n")
            continue

if __name__ == "__main__":
    main()