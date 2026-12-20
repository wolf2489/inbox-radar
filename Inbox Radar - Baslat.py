# Inbox Radar - Baslat
#
# Exe'nin giris noktasi. Tek exe iki is yapar:
#   Inbox Radar.exe               -> arama penceresi
#   Inbox Radar.exe --dinleyici   -> arka planda Outlook'u okuyan dinleyici (pencere kendisi baslatir)
# Exe yapmak: pyinstaller ile (bkz. "Inbox Radar - Exe Yap.bat")

import os, sys, runpy

base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
if "--dinleyici" in sys.argv:
    sys.argv.remove("--dinleyici")
    runpy.run_path(os.path.join(base, "Inbox Radar - Dinleyici.pyw"), run_name="__main__")
else:
    runpy.run_path(os.path.join(base, "Inbox Radar - Arama Penceresi.pyw"), run_name="__main__")
