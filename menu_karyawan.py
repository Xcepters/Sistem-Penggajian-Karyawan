import openpyxl
import os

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

def tambah_karyawan():
    id_karyawan = int(input("Masukkan id karyawan: "))
    nama_karyawan = input("Masukkan nama karyawan: ")
    no_rekening = int(input("Masukkan nomor rekening karyawan: "))
    id_jabatan = int(input("Masukkan id jabatan karyawan: "))

    if not os.path.exists(FILE_NAME):
        workbook = openpyxl.Workbook()
    else:
        workbook = openpyxl.load_workbook(FILE_NAME)

    sheet = create_sheet_if_not_exists (workbook, 'Karyawan', ['ID Karyawan','Nama Karyawan', 'No Rekening', "ID Jabatan"])
    sheet.append([id_karyawan, nama_karyawan, no_rekening, id_jabatan])
    workbook.save(FILE_NAME)
    print("Karyawan berhasil ditambahkan.")

def tampil_karyawan():
    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Karyawan' not in workbook.sheetnames:
        print("Sheet Karyawan belum ada.")
        return

    sheet = workbook['Karyawan']
    if sheet.max_row == 1:
        print("Belum ada data Karyawan.")
        return

    print("\nDaftar Karyawan:")
    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(row)
    workbook.close()

def edit_karyawan():
    id_karyawan = input("Masukkan id Karyawan yang ingin diedit: ")

    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Karyawan' not in workbook.sheetnames:
        print("Sheet Karyawan belum ada.")
        return

    sheet = workbook['Karyawan']
    for row in sheet.iter_rows(min_row=2):
        if str(row[0].value) == id_karyawan:
            nama_karyawan = input("Masukkan nama karyawan baru: ")
            no_rekening = int(input("Masukkan nomor rekening karyawan baru: "))
            id_jabatan = int(input("Masukkan id jabatan karyawan baru: "))
            row[1].value = nama_karyawan
            row[2].value = no_rekening
            row[3].value = id_jabatan
            workbook.save(FILE_NAME)
            print("Karyawan berhasil diedit.")
            return

    print("Karyawan tidak ditemukan.")
    workbook.close()

def hapus_karyawan():
    id_karyawan = input("Masukkan id karyawan yang ingin dihapus: ")

    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Karyawan' not in workbook.sheetnames:
        print("Sheet Karyawan belum ada.")
        return

    sheet = workbook['Karyawan']
    rows_to_delete = []
    for row_index, row in enumerate(sheet.iter_rows(min_row=2), start=2):
        if str(row[0].value) == id_karyawan:
            rows_to_delete.append(row_index)

    if rows_to_delete:
        for row_index in sorted(rows_to_delete, reverse=True):
            sheet.delete_rows(row_index)
        workbook.save(FILE_NAME)
        print("Karyawan berhasil dihapus.")
    else:
        print("Karyawan tidak ditemukan.")
        workbook.close()

def menu_karyawan():
    while True:
        print("\nMenu Karyawan:")
        print("1. Tambah Karyawan")
        print("2. Tampil Karyawan")
        print("3. Edit Karyawan")
        print("4. Hapus Karyawan")
        print("5. Kembali ke Menu Utama")
        sub_pilihan = input("Pilih menu: ")

        if sub_pilihan == '1':
            tambah_karyawan()
        elif sub_pilihan == '2':
            tampil_karyawan()
        elif sub_pilihan == '3':
            edit_karyawan()
        elif sub_pilihan == '4':
            hapus_karyawan()
        elif sub_pilihan == '5':
            break
        else:
            print("Pilihan tidak valid.")

