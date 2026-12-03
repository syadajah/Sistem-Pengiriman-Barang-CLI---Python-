import openpyxl
import os

FILE_NAME = 'data_pengiriman.xlsx'

def create_sheet_if_not_exists (workbook, sheet_name, header=None):
    """Buat sheet baru jika tidak ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]


def memisahkan_string (kode):
    if len(kode) != 6:
        print ("Input harus terdiri dari 6 karakter.")
        exit ()
    jenis_barang = kode [0:3]
    nomor_barang = kode [3:6]
    return jenis_barang, nomor_barang


def tentukan_jenis_barang(jenis_barang):
    if jenis_barang == "B01":
        return "Elektronik"
    elif jenis_barang == "B02":
        return "Furniture"
    elif jenis_barang == "B03":
        return "Pakaian"
    else:
        return "Jenis barang tidak dikenal"


# Mengubah kolom Status menjadi Stok jika menggunakan data lama
def periksa_kolom_stok(sheet):
    if sheet.cell(row=1, column=6).value == "Status":
        sheet.cell(row=1, column=6).value = "Stok"

        for row in range(2, sheet.max_row + 1):
            sheet.cell(row=row, column=6).value = 0


# Fungsi untuk menambah barang
def tambah_barang ():
    kode = input("Masukkan kode barang (3 karakter jenis barang, 3 karakter nomor barang, contoh: B01001): ")
    jenis_kode, nomor_barang = memisahkan_string(kode)

    if not jenis_kode:
        return

    nama_barang = input("Masukkan nama barang: ")
    berat = input("Masukkan berat barang (dalam kg): ")

    try:
        stok = int(input("Masukkan jumlah stok awal: "))

        if stok < 0:
            print("Stok tidak boleh kurang dari 0.")
            return

    except ValueError:
        print("Stok harus berupa angka.")
        return

    jenis_nama = tentukan_jenis_barang(jenis_kode)

    if not os.path.exists(FILE_NAME):
        workbook = openpyxl.Workbook()

        if 'Sheet' in workbook.sheetnames:
            del workbook['Sheet']
    else:
        workbook = openpyxl.load_workbook(FILE_NAME)

    sheet = create_sheet_if_not_exists(
        workbook, 'Barang',
        ['Kode Barang', 'Nama Barang', 'Berat (kg)', 'Jenis Barang', 'Nomor Barang', 'Stok'])

    periksa_kolom_stok(sheet)

    # Memeriksa kode barang agar tidak duplikat
    for row in sheet.iter_rows(min_row=2):
        if str(row[0].value) == kode:
            print("Kode barang sudah terdaftar.")
            workbook.close()
            return

    sheet.append([kode, nama_barang, berat, jenis_nama, nomor_barang, stok])

    workbook.save(FILE_NAME)
    workbook.close()

    print("Barang berhasil ditambahkan.")


# Fungsi untuk menampilkan barang
def tampil_barang():
    if not os.path.exists(FILE_NAME):
        print("File data barang tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Barang' not in workbook.sheetnames or workbook['Barang'].max_row == 1:
        print("Belum ada data barang.")
        workbook.close()
        return

    sheet = workbook['Barang']
    periksa_kolom_stok(sheet)

    workbook.save(FILE_NAME)

    print("\nDaftar Barang:")

    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(row)

    workbook.close()


# Fungsi untuk mengedit barang
def edit_barang():
    kode = input("Masukkan kode barang yang ingin diedit: ")

    if not os.path.exists(FILE_NAME):
        print("File data barang tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Barang' not in workbook.sheetnames:
        print("Sheet Barang tidak ditemukan.")
        workbook.close()
        return

    sheet = workbook['Barang']
    periksa_kolom_stok(sheet)

    for row in sheet.iter_rows(min_row=2):
        if row[0].value == kode:
            row[1].value = input("Masukkan nama barang baru: ")
            row[2].value = input("Masukkan berat barang baru (dalam kg): ")

            workbook.save(FILE_NAME)
            print("Barang berhasil diedit.")
            workbook.close()
            return

    print("Kode barang tidak ditemukan.")
    workbook.close()


# Fungsi untuk menambah stok barang
def tambah_stok():
    kode = input("Masukkan kode barang: ")

    if not os.path.exists(FILE_NAME):
        print("File data barang tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Barang' not in workbook.sheetnames:
        print("Sheet Barang tidak ditemukan.")
        workbook.close()
        return

    sheet = workbook['Barang']
    periksa_kolom_stok(sheet)

    for row in sheet.iter_rows(min_row=2):
        if str(row[0].value) == kode:

            print("Nama Barang:", row[1].value)
            print("Stok Saat Ini:", row[5].value)

            try:
                jumlah = int(input("Masukkan jumlah stok yang ditambahkan: "))

                if jumlah <= 0:
                    print("Jumlah stok harus lebih dari 0.")
                    workbook.close()
                    return

            except ValueError:
                print("Jumlah stok harus berupa angka.")
                workbook.close()
                return

            stok_sekarang = int(row[5].value or 0)
            row[5].value = stok_sekarang + jumlah

            workbook.save(FILE_NAME)
            workbook.close()

            print("Stok berhasil ditambahkan.")
            print("Stok sekarang:", stok_sekarang + jumlah)
            return

    print("Kode barang tidak ditemukan.")
    workbook.close()


# Fungsi untuk menghapus barang
def hapus_barang():
    kode = input ("Masukkan kode barang yang ingin dihapus: ")

    if not os.path.exists (FILE_NAME):
        print ("File data barang tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Barang' not in workbook.sheetnames:
        print("Sheet Barang belum ada.")
        workbook.close()
        return

    sheet = workbook['Barang']
    periksa_kolom_stok(sheet)

    rows_to_delete = [
        idx for idx, row in enumerate(sheet.iter_rows(min_row=2), start=2) if row[0].value == kode
    ]

    if rows_to_delete:
        for idx in sorted(rows_to_delete, reverse=True):
            sheet.delete_rows(idx)

        workbook.save(FILE_NAME)
        print("Barang berhasil dihapus.")
    else:
        print("Kode barang tidak ditemukan.")

    workbook.close()


def menu_barang() :
    while True:
        print ("\n--- Menu Barang ---")
        print ("1. Tambah Barang")
        print ("2. Tampil Barang")
        print ("3. Edit Barang")
        print ("4. Hapus Barang")
        print ("5. Tambah Stok")
        print ("6. Kembali ke Menu Utama")

        pilih = input ("Pilih menu: ")

        if pilih == '1':
            tambah_barang()
        elif pilih == '2':
            tampil_barang()
        elif pilih == '3':
            edit_barang ()
        elif pilih == '4':
            hapus_barang()
        elif pilih == '5':
            tambah_stok()
        elif pilih == '6':
            break
        else:
            print ("Pilihan tidak valid. Silakan coba lagi.")


if __name__ == "__main__":
    menu_barang()