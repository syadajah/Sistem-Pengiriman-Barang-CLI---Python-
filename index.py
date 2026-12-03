from barang import menu_barang
from pelanggan import menu_pelanggan
from pengiriman import menu_pengiriman
from status_pengiriman import menu_status_pengiriman

# Menu utama
def menu_utama():
    while True:
        print("\n===== SISTEM PENGIRIMAN BARANG =====")
        print("1. Menu Barang")
        print("2. Menu Pelanggan")
        print("3. Menu Pengiriman")
        print("4. Menu Status Pengiriman")
        print("5. Keluar")

        pilihan = input("Pilih menu: ")

        if pilihan == '1':
            menu_barang()
        elif pilihan == '2':
            menu_pelanggan()
        elif pilihan == '3':
            menu_pengiriman()
        elif pilihan == '4':
            menu_status_pengiriman()

        elif pilihan == '5':
            print("Terima kasih telah menggunakan jasa pengiriman kami.")
            break

        else:
            print("Pilihan tidak valid. Silakan coba lagi.")


if __name__ == "__main__":
    menu_utama()