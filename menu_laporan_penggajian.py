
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


def laporan_gaji_karyawan():
    if not os.path.exists(FILE_NAME):
        print("File data penggajian tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Penggajian' not in workbook.sheetnames:
        print("Sheet Penggajian belum ada.")
        workbook.close()
        return

    sheet_data = workbook['Penggajian']

    if sheet_data.max_row <= 1:
        print("Belum ada data gaji karyawan.")
        workbook.close()
        return

    bulan = input("Masukkan bulan (1-12): ")
    tahun = input("Masukkan tahun: ")

    if not bulan.isdigit() or not tahun.isdigit() or int(bulan) < 1 or int(bulan) > 12:
        print("Bulan atau tahun tidak valid.")
        workbook.close()
        return

    bulan = int(bulan)
    tahun = int(tahun)

    sheet_laporan = create_sheet_if_not_exists(workbook, 'Laporan Penggajian', ['No', 'Tanggal', 'Nama Karyawan', 'Jabatan', 'Jam Kerja per Hari', 'Jumlah Hari Kerja', 'Total Gaji', 'Periode'])

    if sheet_laporan.max_row > 1:
        sheet_laporan.delete_rows(2, sheet_laporan.max_row - 1)

    print(f"\nLaporan Penggajian Bulan {bulan}/{tahun}:")
    nomor = 1

    for row in sheet_data.iter_rows(min_row=2, values_only=True):
        if row[2] is None or row[0] is None:
            continue

        tanggal = str(row[0])
        tanggal_data = tanggal.split('-')

        if len(tanggal_data) != 3 or int(tanggal_data[1]) != bulan or int(tanggal_data[2]) != tahun:
            continue

        data = [nomor, tanggal, row[2], row[4], row[7], row[6], row[9], f"{bulan}/{tahun}"]
        sheet_laporan.append(data)
        print(tuple(data))
        nomor += 1

    if nomor == 1:
        print("Tidak ada data penggajian pada periode tersebut.")

    workbook.save(FILE_NAME)
    workbook.close()
    print("Laporan berhasil disimpan.")


def menu_laporan_penggajian():
    while True:
        print("\nMenu Laporan Penggajian:")
        print("1. Laporan Gaji Karyawan")
        print("2. Kembali ke Menu Utama")

        sub_pilihan = input("Pilih menu: ")

        if sub_pilihan == '1':
            laporan_gaji_karyawan()
        elif sub_pilihan == '2':
            break
        else:
            print("Pilihan tidak valid.")
