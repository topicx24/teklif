import tkinter as tk

from main_window import TeklifUygulamasi
from teklif_io import ekle_teklif_araclari


if __name__ == "__main__":
    pencere = tk.Tk()
    uygulama = TeklifUygulamasi(pencere)
    ekle_teklif_araclari(uygulama)
    pencere.mainloop()
