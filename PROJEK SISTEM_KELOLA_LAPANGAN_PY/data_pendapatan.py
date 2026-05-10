from openpyxl import load_workbook

FILE_NAME = "pengelola_lapangan.xlsx"

def menu_kelola_pendapatan():
    while True:
        print("\n========== MENU PENDAPATAN ==========")
        print("1. Pendapatan Pemesanan")
        print("2. Pendapatan Penyewaan Alat")
        print("3. Total Pendapatan")
        print("4. Kembali")

        pilih = input("Pilih menu (1-4): ")

        if pilih == "1":
            pendapatan_pemesanan()
        elif pilih == "2":
            pendapatan_penyewaan()
        elif pilih == "3":
            total_pendapatan()
        elif pilih == "4":
            break
        else:
            print("Pilihan tidak sesuai!")

def pendapatan_pemesanan():
    wb = load_workbook(FILE_NAME)
    sheet = wb["Laporan"]

    totalp = 0
    print("\n--- Pendapatan Pemesanan ---")
    pesan = sheet.cell(row=2, column=1).value

    if pesan is not None:
        totalp = pesan

    print(f"Total Pendapatan Pemesanan: {totalp:,}\n")

def pendapatan_penyewaan():
    wb = load_workbook(FILE_NAME)
    sheet = wb["Laporan"]  

    totals = 0
    print("\n--- Pendapatan Penyewaan Alat ---")
    sewa = sheet.cell(row=2, column=2).value

    if sewa is not None:
        totals = sewa
        
    print(f"Total Pendapatan Penyewaan Alat: {totals:,}\n")

def total_pendapatan():
    wb = load_workbook(FILE_NAME)
    sheet = wb["Laporan"]

    total = 0
    totalp = sheet.cell(row=2, column=1).value or 0
    totals = sheet.cell(row=2, column=2).value or 0

    total = totalp + totals

    sheet.cell(row=2, column=3).value = total

    print("\n========== TOTAL PENDAPATAN ==========")
    print(f"Pemesanan: {totalp:,}")
    print(f"Penyewaan Alat: {totals:,}")
    print(f"TOTAL: {total:,}\n")

    wb.save(FILE_NAME)
