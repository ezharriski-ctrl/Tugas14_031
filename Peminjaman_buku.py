import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

nama_file = "peminjaman_buku.xlsx"


# Fungsi buat baca data dari excel ke list biasa
def baca_excel():
    data = []
    if not os.path.exists(nama_file):
        return data

    wb = openpyxl.load_workbook(nama_file)
    ws = wb.active

    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None:
            break
        data.append([row[0], row[1], row[2], row[3], row[4], row[5], row[6]])

    return data


def simpan_excel(data):
    wb = openpyxl.Workbook()
    ws = wb.active

    header = ["No", "Kode Buku", "Judul Buku", "Peminjam", "Lama Pinjam", "Total Biaya", "Status"]
    ws.append(header)

    for col in range(1, 8):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

    total_semua_biaya = 0
    total_lama = 0
    jumlah_terlambat = 0

    for i in range(len(data)):
        data[i][0] = i + 1 
        ws.append(data[i])

        total_lama = total_lama + data[i][4]
        total_semua_biaya = total_semua_biaya + data[i][5]
        if data[i][6] == "TERLAMBAT":
            jumlah_terlambat = jumlah_terlambat + 1

    if len(data) > 0:
        rata_lama = round(total_lama / len(data), 2)
    else:
        rata_lama = 0

    ws.append([])

    ws.append(["Total Biaya Peminjaman", "", total_semua_biaya])
    ws.append(["Rata-rata Lama Pinjam", "", rata_lama])
    ws.append(["Jumlah Peminjaman Terlambat", "", jumlah_terlambat])

    wb.save(nama_file)


def tambah_peminjaman():
    print("\n--- TAMBAH DATA PEMINJAMAN ---")
    print("Ketik 'selesai' di Kode Buku kalau sudah beres input.\n")

    data = baca_excel()

    while True:
        kode = input("Kode Buku (contoh BK-001): ")
        if kode.lower() == "selesai":
            break

        judul = input("Judul Buku: ")
        peminjam = input("Nama Peminjam: ")

        while True:
            lama_input = input("Lama Pinjam (hari): ")
            if lama_input.isdigit() and int(lama_input) >= 1:
                lama = int(lama_input)
                break
            else:
                print("Error: Lama pinjam harus angka bulat minimal 1!")

        biaya = lama * 2000
        if lama > 7:
            status = "TERLAMBAT"
        else:
            status = "TEPAT WAKTU"

        no = len(data) + 1
        data.append([no, kode, judul, peminjam, lama, biaya, status])
        print("Data berhasil ditambahkan!\n")

    if len(data) > 0:
        simpan_excel(data)
        print("Semua data sudah disimpan ke", nama_file)


def tampilkan_data():
    print("\n--- DATA PEMINJAMAN BUKU ---")
    data = baca_excel()

    if len(data) == 0:
        print("Belum ada data peminjaman (file masih kosong atau belum dibuat).")
        return

    garis = "+----+-----------+----------------------+-----------------+-------------+--------------+--------------+"
    print(garis)
    print("| No | Kode Buku | Judul Buku           | Peminjam        | Lama Pinjam | Total Biaya  | Status       |")
    print(garis)

    total_biaya = 0
    total_lama = 0
    terlambat = 0

    for row in data:
        print(f"| {row[0]:<2} | {row[1]:<9} | {row[2][:20]:<20} | {row[3][:15]:<15} | {row[4]:<11} | Rp {row[5]:<9} | {row[6]:<12} |")
        total_biaya = total_biaya + row[5]
        total_lama = total_lama + row[4]
        if row[6] == "TERLAMBAT":
            terlambat = terlambat + 1

    print(garis)

    rata_lama = total_lama / len(data)
    print("\nRingkasan:")
    print(f"- Total Biaya Peminjaman      : Rp {total_biaya}")
    print(f"- Rata-rata Lama Pinjam       : {rata_lama:.2f} hari")
    print(f"- Jumlah Peminjaman Terlambat : {terlambat}")


def ubah_data():
    print("\n--- UBAH DATA PEMINJAMAN ---")
    data = baca_excel()

    if len(data) == 0:
        print("Data masih kosong, tidak ada yang bisa diubah.")
        return

    print("+----+-----------+")
    print("| No | Kode Buku |")
    print("+----+-----------+")
    for row in data:
        print(f"| {row[0]:<2} | {row[1]:<9} |")
    print("+----+-----------+")

    pilih = input("Pilih No data yang mau diubah: ")
    if not pilih.isdigit():
        print("Input harus angka!")
        return

    no_cari = int(pilih)
    index = -1
    for i in range(len(data)):
        if data[i][0] == no_cari:
            index = i
            break

    if index == -1:
        print("Nomor tidak ditemukan.")
        return

    print("Tekan ENTER langsung kalau tidak mau mengubah datanya.")
    kode_baru = input(f"Kode Buku ({data[index][1]}): ")
    judul_baru = input(f"Judul Buku ({data[index][2]}): ")
    peminjam_baru = input(f"Peminjam ({data[index][3]}): ")

    while True:
        lama_baru = input(f"Lama Pinjam ({data[index][4]}): ")
        if lama_baru == "":
            lama_fix = data[index][4]
            break
        elif lama_baru.isdigit() and int(lama_baru) >= 1:
            lama_fix = int(lama_baru)
            break
        else:
            print("Error: Lama pinjam harus angka >= 1!")

    if kode_baru != "":
        kode_fix = kode_baru
    else:
        kode_fix = data[index][1]

    if judul_baru != "":
        judul_fix = judul_baru
    else:
        judul_fix = data[index][2]

    if peminjam_baru != "":
        peminjam_fix = peminjam_baru
    else:
        peminjam_fix = data[index][3]

    biaya_fix = lama_fix * 2000
    if lama_fix > 7:
        status_fix = "TERLAMBAT"
    else:
        status_fix = "TEPAT WAKTU"

    tanya = input("Yakin simpan perubahan? (y/n): ")
    if tanya.lower() == "y":
        data[index] = [data[index][0], kode_fix, judul_fix, peminjam_fix, lama_fix, biaya_fix, status_fix]
        simpan_excel(data)
        print("Data berhasil diupdate!")
    else:
        print("Perubahan dibatalkan.")


def hapus_data():
    print("\n--- HAPUS DATA PEMINJAMAN ---")
    data = baca_excel()

    if len(data) == 0:
        print("Data masih kosong.")
        return

    print("+----+-----------+")
    print("| No | Kode Buku |")
    print("+----+-----------+")
    for row in data:
        print(f"| {row[0]:<2} | {row[1]:<9} |")
    print("+----+-----------+")

    pilih = input("Pilih No data yang mau dihapus: ")
    if not pilih.isdigit():
        print("Input harus angka!")
        return

    no_cari = int(pilih)
    index = -1
    for i in range(len(data)):
        if data[i][0] == no_cari:
            index = i
            break

    if index == -1:
        print("Nomor tidak ditemukan.")
        return

    tanya = input(f"Yakin mau hapus data No {no_cari} ({data[index][1]})? (y/n): ")
    if tanya.lower() == "y":
        data.pop(index)
        simpan_excel(data) 
        print("Data berhasil dihapus!")
    else:
        print("Penghapusan dibatalkan.")


while True:
    print("\n=== MENU PERPUSTAKAAN ===")
    print("1. Tambah Peminjaman")
    print("2. Tampilkan Data")
    print("3. Ubah Data")
    print("4. Hapus Data")
    print("5. Keluar")

    menu = input("Pilih menu (1-5): ")

    if menu == "1":
        tambah_peminjaman()
    elif menu == "2":
        tampilkan_data()
    elif menu == "3":
        ubah_data()
    elif menu == "4":
        hapus_data()
    elif menu == "5":
        print("Program selesai.")
        break
    else:
        print("Pilihan tidak ada, coba lagi.")
