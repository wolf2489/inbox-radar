@echo off
rem Outlook Mail Arama - Exe Yap
rem Kod dosyalarindan tek bir "Outlook Mail Arama.exe" olusturur (Cikti klasorune).
rem Gerekli: Python. Gerekli paketleri %TEMP% altinda temiz bir ortama kendisi kurar (exe kucuk kalsin diye).
rem Exe'ye SADECE kod girer: veritabani, ayarlar, kayit dosyasi girmez.

cd /d "%~dp0"
set WORK=%TEMP%\OutlookMailAramaBuild
set VENV=%WORK%\venv
if not exist "%VENV%\Scripts\python.exe" (
  python -m venv "%VENV%"
  "%VENV%\Scripts\python.exe" -m pip install --use-feature=truststore -q pyinstaller pywin32 python-docx openpyxl python-pptx pypdf
)
"%VENV%\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "Outlook Mail Arama" ^
  --distpath "Cikti" --workpath "%WORK%" --specpath "%WORK%" ^
  --add-data "%~dp0Outlook Mail Arama - Ortak.py;." ^
  --add-data "%~dp0Outlook Mail Arama - AI.py;." ^
  --add-data "%~dp0Outlook Mail Arama - Ajanda.py;." ^
  --add-data "%~dp0Outlook Mail Arama - Dinleyici.pyw;." ^
  --add-data "%~dp0Outlook Mail Arama - Arama Penceresi.pyw;." ^
  --hidden-import win32com --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes ^
  --hidden-import win32event --hidden-import win32api --hidden-import winerror ^
  --hidden-import sqlite3 --hidden-import tkinter --hidden-import tkinter.ttk --hidden-import tkinter.messagebox --hidden-import tkinter.simpledialog --hidden-import tkinter.filedialog ^
  --hidden-import docx --hidden-import openpyxl --hidden-import openpyxl.styles --hidden-import pptx --hidden-import pypdf ^
  --collect-data docx --collect-data pptx ^
  "Outlook Mail Arama - Baslat.py"
echo.
echo Bitti: Cikti\Outlook Mail Arama.exe
