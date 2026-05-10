from openpyxl import load_workbook
from datetime import datetime

FILE_NAME = "pengelola_lapangan.xlsx"


def tampilkan_jadwal_lapangan(id_lap):
    wb = load_workbook(FILE_NAME)
    sheet_jadwal = wb["Jadwal"]
    sheet_lapangan = wb["Lapangan"]

    nama_lapangan = None
    for row in sheet_lapangan.iter_rows(min_row=2, values_only=True):
        id_db, nama_db, *_ = row
        if str(id_db) == str(id_lap):
            nama_lapangan = nama_db
            break

    tanggal_hari_ini = datetime.today().strftime("%Y-%m-%d")

    print("\n-----------------------------------------")
    print(f"        JADWAL — Lapangan {nama_lapangan} (HARI INI)")
    print("-----------------------------------------")

    for jam in range(10, 22):
        status = "Tersedia"

        for row in sheet_jadwal.iter_rows(min_row=2, values_only=True):
            
            id_db, tgl_db, mulai, selesai, nama, _ = row

            if str(id_db) == str(id_lap) and tgl_db == tanggal_hari_ini:
                if mulai <= jam < selesai:
                    status = f"Tidak Tersedia ({nama})"
                    break
        print(f"{jam:02d}:00 - {jam+1:02d}:00   {status}")


    print("-----------------------------------------\n")