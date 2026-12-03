import openpyxl
import os

FILE_NAME = 'data_pengiriman.xlsx'

if not os.path.exists(FILE_NAME):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Pelanggan"
    sheet.append(["No Pelanggan", "Nama Pelanggan", "No HP", "Alamat"])
    workbook.save(FILE_NAME)


def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    """Buat sheet baru jika tidak ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]


def memisahkan_kode_pelanggan(kode):
    if len(kode) != 6:
        print("kode Identitas Pelanggan harus terpenuhi (6 karakter)!")
        return None, None

    kodeawal_pelanggan = kode[0:3]
    kodeakhir_pelanggan = kode[3:6]

    if kodeawal_pelanggan != "PEL":
        print("Kode Identitas Pelanggan diawali dengan PEL")
        return None, None

    return kodeawal_pelanggan, kodeakhir_pelanggan


# Menambahkan pelanggan
def tambah_pelanggan():

    kode_pelanggan = input("Masukkan identitas pelanggan: ").strip().upper()

    kodeawal_pelanggan = memisahkan_kode_pelanggan(kode_pelanggan)

    if kodeawal_pelanggan is None:
        return

    nama_pelanggan = input("Masukkan nama pelanggan: ")
    no_hp = input("Masukkan nomor HP pelanggan: ")
    alamat = input("Masukkan alamat pelanggan: ")

    workbook = openpyxl.load_workbook(FILE_NAME)
    sheet = create_sheet_if_not_exists(
        workbook, 'Pelanggan',
        ["No Pelanggan", "Nama Pelanggan", "No HP", "Alamat"]
    )

    # Memeriksa kode pelanggan
    for row in sheet.iter_rows(min_row=2):
        if str(row[0].value) == kode_pelanggan:
            print("Kode pelanggan sudah terdaftar!")
            workbook.close()
            return

    sheet.append([
        str(kode_pelanggan),
        nama_pelanggan,
        str(no_hp),
        alamat
    ])

    workbook.save(FILE_NAME)
    workbook.close()

    print("Pelanggan berhasil ditambahkan.")


# Menampilkan pelanggan
def tampil_pelanggan():

    if not os.path.exists(FILE_NAME):
        print("File data pelanggan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Pelanggan' not in workbook.sheetnames:
        print("Sheet Pelanggan belum ada.")
        workbook.close()
        return

    sheet = workbook['Pelanggan']

    if sheet.max_row <= 1:
        print("Belum ada data pelanggan.")
        workbook.close()
        return

    print("\nDaftar Pelanggan:")

    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(row)

    workbook.close()


# Mengedit data pelanggan
def edit_pelanggan():

    no_pelanggan = input("Masukkan nomor pelanggan yang ingin diedit: ").strip().upper()

    if not os.path.exists(FILE_NAME):
        print("File data pelanggan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    sheet = workbook['Pelanggan']

    for row in sheet.iter_rows(min_row=2):

        if str(row[0].value) == no_pelanggan:

            nama_pelanggan = input("Masukkan nama pelanggan baru: ")
            no_hp = input("Masukkan nomor HP pelanggan baru: ")
            alamat = input("Masukkan alamat pelanggan baru: ")

            row[1].value = nama_pelanggan
            row[2].value = str(no_hp)
            row[3].value = alamat

            workbook.save(FILE_NAME)
            workbook.close()

            print("Pelanggan berhasil diedit.")
            return

    print("Pelanggan tidak ditemukan.")
    workbook.close()


# Menghapus pelanggan
def hapus_pelanggan():

    no_pelanggan = input("Masukkan nomor pelanggan yang ingin dihapus: ").strip().upper()

    if not os.path.exists(FILE_NAME):
        print("File data pelanggan tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)
    sheet = workbook['Pelanggan']

    rows_to_delete = []

    for row_index, row in enumerate(sheet.iter_rows(min_row=2), start=2):

        if str(row[0].value) == no_pelanggan:
            rows_to_delete.append(row_index)

    if rows_to_delete:

        for row_index in sorted(rows_to_delete, reverse=True):
            sheet.delete_rows(row_index)

        workbook.save(FILE_NAME)
        print("Pelanggan berhasil dihapus.")

    else:
        print("Pelanggan tidak ditemukan.")

    workbook.close()


def menu_pelanggan():
    while True:
        print("\nMenu Pelanggan:")
        print("1. Tambah Pelanggan")
        print("2. Tampil Pelanggan")
        print("3. Edit Pelanggan")
        print("4. Hapus Pelanggan")
        print("5. Kembali ke Menu Utama")

        sub_pilihan = input("Pilih menu: ")

        if sub_pilihan == '1':
            tambah_pelanggan()
        elif sub_pilihan == '2':
            tampil_pelanggan()
        elif sub_pilihan == '3':
            edit_pelanggan()
        elif sub_pilihan == '4':
            hapus_pelanggan()
        elif sub_pilihan == '5':
            break


if __name__ == "__main__":
    menu_pelanggan()