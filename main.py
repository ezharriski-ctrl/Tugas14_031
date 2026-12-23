import crud


def main():
    while True:
        print("\n=== MENU PERPUSTAKAAN ===")
        print("1. Tambah Peminjaman")
        print("2. Tampilkan Data")
        print("3. Ubah Data")
        print("4. Hapus Data")
        print("5. Keluar")

        menu = input("Pilih menu (1-5): ")

        if menu == "1":
            crud.tambah_peminjaman()
        elif menu == "2":
            crud.tampilkan_data()
        elif menu == "3":
            crud.ubah_data()
        elif menu == "4":
            crud.hapus_data()
        elif menu == "5":
            print("Program selesai.")
            break
        else:
            print("Pilihan tidak ada, coba lagi.")


if __name__ == "__main__":
    main()