import openpyxl
import os

FILE_NAME = 'data_pengiriman.xlsx'


def create_sheet_if_not_exists(workbook, sheet_name, header=None):
    """Buat sheet baru jika tidak ada dan tambahkan header jika diperlukan."""
    if sheet_name not in workbook.sheetnames:
        sheet = workbook.create_sheet(sheet_name)
        if header:
            sheet.append(header)
    return workbook[sheet_name]


# Mengecek status pengiriman
def cek_status_pengiriman():

    id_pengiriman = input("Masukkan ID Pengiriman (KRM001): ").strip().upper()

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

    # Mencari ID pengiriman
    for row in sheet.iter_rows(min_row=2):

        if str(row[0].value) == id_pengiriman:

            print("\n--- Informasi Status Pengiriman ---")
            print("ID Pengiriman       :", row[0].value)
            print("Kode Barang         :", row[1].value)
            print("Nama Barang         :", row[2].value)
            print("Kode Pelanggan      :", row[3].value)
            print("Nama Pelanggan      :", row[4].value)
            print("Tanggal Pengiriman  :", row[5].value)
            print("Status Pengiriman   :", row[6].value)

            if row[7].value is not None:
                print("Jumlah Barang       :", row[7].value)

            workbook.close()
            return

    print("ID Pengiriman tidak ditemukan.")
    workbook.close()


# Memperbarui status pengiriman
def update_status_pengiriman():

    id_pengiriman = input("Masukkan ID Pengiriman yang ingin diperbarui: ").strip().upper()

    if not os.path.exists(FILE_NAME):
        print("File data pengiriman tidak ditemukan.")
        return

    workbook = openpyxl.load_workbook(FILE_NAME)

    if 'Pengiriman' not in workbook.sheetnames:
        print("Sheet Pengiriman belum ada.")
        workbook.close()
        return

    sheet_pengiriman = workbook['Pengiriman']

    # Mencari data pengiriman
    data_pengiriman = None

    for row in sheet_pengiriman.iter_rows(min_row=2):

        if str(row[0].value) == id_pengiriman:
            data_pengiriman = row
            break

    if data_pengiriman is None:
        print("ID Pengiriman tidak ditemukan.")
        workbook.close()
        return

    # Memeriksa status pengiriman
    if data_pengiriman[6].value == "Terkirim":
        print("Barang sudah berstatus Terkirim.")
        workbook.close()
        return

    if data_pengiriman[6].value != "Dalam perjalanan":
        print("Status pengiriman tidak dapat diperbarui.")
        workbook.close()
        return

    print("\n--- Update Status Pengiriman ---")
    print("ID Pengiriman :", data_pengiriman[0].value)
    print("Nama Barang   :", data_pengiriman[2].value)
    print("Nama Pelanggan:", data_pengiriman[4].value)
    print("Status Lama   :", data_pengiriman[6].value)

    konfirmasi = input("Apakah barang sudah diterima pelanggan? (y/n): ").lower()

    if konfirmasi == 'y':

        # Mengubah status pengiriman saja
        data_pengiriman[6].value = "Terkirim"

        workbook.save(FILE_NAME)
        print("Status pengiriman berhasil diperbarui menjadi Terkirim.")

    else:
        print("Status pengiriman tidak berubah.")

    workbook.close()


# Menu status pengiriman
def menu_status_pengiriman():

    while True:
        print("\n--- Menu Status Pengiriman ---")
        print("1. Cek Status Pengiriman")
        print("2. Update Status Pengiriman")
        print("3. Kembali ke Menu Utama")

        pilih = input("Pilih menu: ")

        if pilih == '1':
            cek_status_pengiriman()

        elif pilih == '2':
            update_status_pengiriman()

        elif pilih == '3':
            break

        else:
            print("Pilihan tidak valid. Silakan coba lagi.")


if __name__ == "__main__":
    menu_status_pengiriman()