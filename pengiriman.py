import openpyxl
import os
from datetime import datetime

FILE_NAME = 'data_pengiriman.xlsx'

def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    """Buat sheet baru jika tidak ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]


# Memproses pengiriman barang
def proses_pengiriman():

    kode_barang = input("Masukkan kode barang: ")
    kode_pelanggan = input("Masukkan kode pelanggan: ")

    try:
        jumlah_barang = int(input("Masukkan jumlah barang yang dikirim: "))

        if jumlah_barang <= 0:
            print("Jumlah barang harus lebih dari 0.")
            return

    except ValueError:
        print("Jumlah barang harus berupa angka.")
        return

    if not os.path.exists(FILE_NAME):
        print("File data pengiriman tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Barang' not in workbook.sheetnames:
        print("Sheet Barang belum ada.")
        workbook.close()
        return

    if 'Pelanggan' not in workbook.sheetnames:
        print("Sheet Pelanggan belum ada.")
        workbook.close()
        return

    sheet_barang = workbook['Barang']
    sheet_pelanggan = workbook['Pelanggan']

    # Memastikan kolom barang menggunakan Stok
    if sheet_barang.cell(row=1, column=6).value == "Status":
        sheet_barang.cell(row=1, column=6).value = "Stok"

        for row in range(2, sheet_barang.max_row + 1):
            sheet_barang.cell(row=row, column=6).value = 0

    # Mencari data barang
    data_barang = None

    for row in sheet_barang.iter_rows(min_row=2):
        if str(row[0].value) == kode_barang:
            data_barang = row
            break

    if data_barang is None:
        print("Kode barang tidak ditemukan.")
        workbook.close()
        return

    # Memeriksa ketersediaan stok
    stok_sekarang = int(data_barang[5].value or 0)

    if stok_sekarang < jumlah_barang:
        print("Stok barang tidak mencukupi.")
        print("Stok tersedia:", stok_sekarang)
        workbook.close()
        return

    # Mencari data pelanggan
    data_pelanggan = None

    for row in sheet_pelanggan.iter_rows(min_row=2):
        if str(row[0].value) == kode_pelanggan:
            data_pelanggan = row
            break

    if data_pelanggan is None:
        print("Kode pelanggan tidak ditemukan.")
        workbook.close()
        return

    # Membuat sheet pengiriman jika belum ada
    sheet_pengiriman = create_sheet_if_not_exists(
        workbook, 'Pengiriman',
        ['ID Pengiriman', 'Kode Barang', 'Nama Barang',
        'Kode Pelanggan', 'Nama Pelanggan',
        'Tanggal Pengiriman', 'Status Pengiriman', 'Jumlah Barang']
    )

    # Menambahkan kolom jumlah barang jika sheet lama belum memilikinya
    if sheet_pengiriman.cell(row=1, column=8).value is None:
        sheet_pengiriman.cell(row=1, column=8).value = "Jumlah Barang"

    # Membuat ID pengiriman otomatis
    nomor_pengiriman = sheet_pengiriman.max_row
    id_pengiriman = "KRM" + str(nomor_pengiriman).zfill(3)

    # Mengambil data barang dan pelanggan
    nama_barang = data_barang[1].value
    nama_pelanggan = data_pelanggan[1].value

    tanggal_pengiriman = datetime.now().strftime("%d-%m-%Y")

    status = "Dalam perjalanan"

    # Menyimpan data pengiriman
    sheet_pengiriman.append([
        id_pengiriman,
        kode_barang,
        nama_barang,
        kode_pelanggan,
        nama_pelanggan,
        tanggal_pengiriman,
        status,
        jumlah_barang
    ])

    # Mengurangi stok barang
    data_barang[5].value = stok_sekarang - jumlah_barang

    workbook.save(FILE_NAME)
    workbook.close()

    print("\nPengiriman berhasil dicatat!")
    print("ID Pengiriman:", id_pengiriman)
    print("Nama Barang:", nama_barang)
    print("Nama Pelanggan:", nama_pelanggan)
    print("Jumlah Barang:", jumlah_barang)
    print("Tanggal Pengiriman:", tanggal_pengiriman)
    print("Status Pengiriman:", status)
    print("Sisa Stok:", stok_sekarang - jumlah_barang)


# Menampilkan data pengiriman
def tampil_pengiriman():

    if not os.path.exists(FILE_NAME):
        print("File data pengiriman tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Pengiriman' not in workbook.sheetnames:
        print("Sheet Pengiriman belum ada.")
        workbook.close()
        return

    sheet = workbook['Pengiriman']

    if sheet.max_row <= 1:
        print("Belum ada data pengiriman.")
        workbook.close()
        return

    print("\nDaftar Pengiriman:")
    print("-" * 80)

    for row in sheet.iter_rows(min_row=2, values_only=True):
        print(row)

    print("-" * 80)

    workbook.close()


# Menu pengiriman
def menu_pengiriman():

    while True:
        print("\n--- Menu Pengiriman ---")
        print("1. Proses Pengiriman")
        print("2. Tampil Pengiriman")
        print("3. Kembali ke Menu Utama")

        pilih = input("Pilih menu: ")

        if pilih == '1':
            proses_pengiriman()

        elif pilih == '2':
            tampil_pengiriman()

        elif pilih == '3':
            break

        else:
            print("Pilihan tidak valid. Silakan coba lagi.")


if __name__ == "__main__":
    menu_pengiriman()