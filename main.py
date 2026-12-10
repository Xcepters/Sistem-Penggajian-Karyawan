from menu_jabatan import menu_jabatan
from menu_karyawan import menu_karyawan
from menu_laporan_penggajian import menu_laporan_penggajian
from menu_penggajian import menu_penggajian

def menu_utama():
    while True:
        print("\nMenu Utama Penggajian:")
        print("1. Jabatan")
        print("2. Karyawan")
        print("3. Penggajian")
        print("4. Laporan Penggajian")
        print("5. Keluar")
        pilihan = input("Pilih menu: ")

        if pilihan == '1':
            menu_jabatan()
        elif pilihan == '2':
            menu_karyawan()
        elif pilihan == '3':
            menu_penggajian()
        elif pilihan == '4':
            menu_laporan_penggajian()
        elif pilihan == '5':
            print("Terima kasih telah menggunakan sistem penggajian.")
            break
        else:
            print("Pilihan tidak valid.")

if __name__ == "__main__":
    menu_utama()