# Outlook Mail Arama - Baslat
#
# Exe'nin giris noktasi. Tek exe iki is yapar:
#   Outlook Mail Arama.exe               -> arama penceresi
#   Outlook Mail Arama.exe --dinleyici   -> arka planda Outlook'u okuyan dinleyici (pencere kendisi baslatir)
# Exe yapmak: pyinstaller ile (bkz. "Outlook Mail Arama - Exe Yap.bat")

import os, sys, runpy

base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
if "--dinleyici" in sys.argv:
    sys.argv.remove("--dinleyici")
    runpy.run_path(os.path.join(base, "Outlook Mail Arama - Dinleyici.pyw"), run_name="__main__")
else:
    runpy.run_path(os.path.join(base, "Outlook Mail Arama - Arama Penceresi.pyw"), run_name="__main__")
