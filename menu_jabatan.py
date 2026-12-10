
import openpyxl
import os

FILE_NAME = 'data_penggajian.xlsx'

def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
        if 'Sheet' in workbook.sheetnames and len(workbook.sheetnames) > 1:
            del workbook['Sheet']
    return workbook[sheet_name]

def tambah_jabatan():
    id_jabatan = int(input("Masukkan ID jabatan: "))
    nama_jabatan = input("Masukkan nama jabatan: ")
    gaji = int(input("Masukkan gaji per jam: "))
    jam_kerja = int(input("Jumlah jam kerja per hari: "))

    if not os.path.exists(FILE_NAME):
        workbook = openpyxl.Workbook()
    else:
        workbook = openpyxl.load_workbook(FILE_NAME)

    sheet = create_sheet_if_not_exists(workbook, 'Jabatan', ['ID Jabatan', 'Nama Jabatan', 'Gaji per Jam', 'Jam Kerja'])
    sheet.append([id_jabatan, nama_jabatan, gaji, jam_kerja])
    workbook.save(FILE_NAME)
    workbook.close()
    print("Jabatan berhasil ditambahkan.")

def tampil_jabatan():
    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Jabatan' not in workbook.sheetnames:
        print("Sheet Jabatan belum ada.")
        workbook.close()
        return

    sheet = workbook['Jabatan']
    if sheet.max_row <= 1:
        print("Belum ada data jabatan.")
        workbook.close()
        return

    print("\nDaftar Jabatan:")
    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(row)
    workbook.close()

def edit_jabatan():
    id_jabatan = input("Masukkan ID jabatan yang ingin diedit: ")

    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Jabatan' not in workbook.sheetnames:
        print("Sheet Jabatan belum ada.")
        workbook.close()
        return

    sheet = workbook['Jabatan']
    for row in sheet.iter_rows(min_row=2):
        if str(row[0].value) == id_jabatan:
            row[1].value = input("Masukkan nama jabatan baru: ")
            row[2].value = int(input("Masukkan gaji per jam baru: "))
            row[3].value = int(input("Masukkan jumlah jam kerja per hari: "))
            workbook.save(FILE_NAME)
            workbook.close()
            print("Jabatan berhasil diedit.")
            return

    print("Jabatan tidak ditemukan.")
    workbook.close()

def hapus_jabatan():
    id_jabatan = input("Masukkan ID jabatan yang ingin dihapus: ")

    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    if 'Jabatan' not in workbook.sheetnames:
        print("Sheet Jabatan belum ada.")
        workbook.close()
        return

    sheet = workbook['Jabatan']
    rows_to_delete = [i for i, row in enumerate(sheet.iter_rows(min_row=2), start=2) if str(row[0].value) == id_jabatan]

    if rows_to_delete:
        for index in reversed(rows_to_delete):
            sheet.delete_rows(index)
        workbook.save(FILE_NAME)
        print("Jabatan berhasil dihapus.")
    else:
        print("Jabatan tidak ditemukan.")

    workbook.close()

def menu_jabatan():
    while True:
        print("\nMenu Jabatan:")
        print("1. Tambah Jabatan")
        print("2. Tampil Jabatan")
        print("3. Edit Jabatan")
        print("4. Hapus Jabatan")
        print("5. Kembali ke Menu Utama")
        sub_pilihan = input("Pilih menu: ")

        if sub_pilihan == '1':
            tambah_jabatan()
        elif sub_pilihan == '2':
            tampil_jabatan()
        elif sub_pilihan == '3':
            edit_jabatan()
        elif sub_pilihan == '4':
            hapus_jabatan()
        elif sub_pilihan == '5':
            break
        else:
            print("Pilihan tidak valid.")
