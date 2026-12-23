# -*- coding: utf-8 -*-
"""Exe'nin Ozellikler > Ayrintilar bilgisini hazirlar (surum ve sahip Ortak.py'den okunur). Exe Yap.bat calistirir."""
import os, re, sys

src = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "Inbox Radar - Ortak.py"), encoding="utf-8").read()
ver, own = (re.search(rf'^{k} = "([^"]+)"', src, re.M).group(1) for k in ("VERSION", "COPYRIGHT"))
n = (tuple(int(x) for x in re.findall(r"\d+", ver)) + (0, 0, 0, 0))[:4]
info = {"FileDescription": "Inbox Radar", "ProductName": "Inbox Radar", "FileVersion": ver, "ProductVersion": ver,
        "LegalCopyright": own, "OriginalFilename": "Inbox Radar.exe"}
rows = ", ".join(f"StringStruct({k!r}, {v!r})" for k, v in info.items())
open(sys.argv[1], "w", encoding="utf-8").write(
    f"VSVersionInfo(ffi=FixedFileInfo(filevers={n}, prodvers={n}, mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)), "
    f"kids=[StringFileInfo([StringTable('040904B0', [{rows}])]), VarFileInfo([VarStruct('Translation', [1033, 1200])])])\n")
