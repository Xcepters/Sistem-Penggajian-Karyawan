
import openpyxl
import os
from datetime import datetime

FILE_NAME = 'data_penggajian.xlsx'

def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    """Buat sheet baru jika tidak ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
        if 'Sheet' in workbook.sheetnames and len(workbook.sheetnames) > 1:
            del workbook['Sheet']
    return workbook[sheet_name]

def hitung_gaji():
    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    id_karyawan = input("Masukkan ID karyawan: ").strip()
    if not id_karyawan:
        print("ID karyawan tidak boleh kosong.")
        return

    hari_kerja = input("Masukkan jumlah hari kerja: ")
    if not hari_kerja.isdigit() or int(hari_kerja) <= 0:
        print("Jumlah hari kerja harus berupa angka lebih dari nol.")
        return
    hari_kerja = int(hari_kerja)

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Karyawan' not in workbook.sheetnames or 'Jabatan' not in workbook.sheetnames:
        print("Sheet Karyawan atau Jabatan belum tersedia.")
        workbook.close()
        return

    sheet_karyawan = workbook['Karyawan']
    karyawan = None

    for row in sheet_karyawan.iter_rows(min_row=2, values_only=True):
        if row[0] is not None and str(row[0]).strip() == id_karyawan:
            karyawan = row
            break

    if karyawan is None:
        print("Karyawan tidak ditemukan.")
        workbook.close()
        return

    id_jabatan = str(karyawan[3]).strip()
    sheet_jabatan = workbook['Jabatan']
    jabatan = None

    for row in sheet_jabatan.iter_rows(min_row=2, values_only=True):
        if row[0] is not None and str(row[0]).strip() == id_jabatan:
            jabatan = row
            break

    if jabatan is None:
        print("Jabatan karyawan tidak ditemukan.")
        workbook.close()
        return

    gaji_per_jam = float(jabatan[2])
    jam_per_hari = float(jabatan[3])

    if gaji_per_jam <= 0 or jam_per_hari <= 0:
        print("Gaji per jam dan jam kerja harus lebih dari nol.")
        workbook.close()
        return

    total_jam = hari_kerja * jam_per_hari
    total_gaji = total_jam * gaji_per_jam

    sheet = create_sheet_if_not_exists(workbook, 'Penggajian', ['Tanggal', 'ID Karyawan', 'Nama Karyawan', 'ID Jabatan', 'Nama Jabatan', 'Gaji per Jam', 'Hari Kerja', 'Jam Kerja per Hari', 'Total Jam Kerja', 'Total Gaji'])
    sheet.append([datetime.today().strftime('%d-%m-%Y'), int(id_karyawan), karyawan[1], int(id_jabatan), jabatan[1], int(gaji_per_jam), hari_kerja, int(jam_per_hari), int(total_jam), int(total_gaji)])
    workbook.save(FILE_NAME)
    workbook.close()
    print("Data Penggajian Berhasil Disimpan!")


def tampil_penggajian():
    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME, read_only=True, data_only=True)

    if 'Penggajian' not in workbook.sheetnames:
        print("Belum ada data penggajian.")
        workbook.close()
        return

    sheet = workbook['Penggajian']
    if sheet.max_row <= 1:
        print("Belum ada data penggajian.")
        workbook.close()
        return

    print("\nDaftar Penggajian:")
    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(row)
    workbook.close()


def menu_penggajian():
    while True:
        print("\nMenu Penggajian:")
        print("1. Proses Penggajian")
        print("2. Tampil Penggajian")
        print("3. Kembali ke menu utama")
        pilihan = input("Pilih menu: ")

        if pilihan == '1':
            hitung_gaji()
        elif pilihan == '2':
            tampil_penggajian()
        elif pilihan == '3':
            break
        else:
            print("Pilihan tidak valid.")

