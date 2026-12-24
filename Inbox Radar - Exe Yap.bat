@echo off
rem Inbox Radar - Exe Yap
rem Kod dosyalarindan tek bir "Inbox Radar.exe" olusturur (Cikti klasorune).
rem Gerekli: Python. Gerekli paketleri %TEMP% altinda temiz bir ortama kendisi kurar (exe kucuk kalsin diye).
rem Exe'ye SADECE kod girer: veritabani, ayarlar, kayit dosyasi girmez.

cd /d "%~dp0"
set WORK=%TEMP%\InboxRadarBuild
set VENV=%WORK%\venv
if not exist "%VENV%\Scripts\python.exe" (
  python -m venv "%VENV%"
  "%VENV%\Scripts\python.exe" -m pip install --use-feature=truststore -q pyinstaller pywin32 python-docx openpyxl python-pptx pypdf
)
"%VENV%\Scripts\python.exe" "%~dp0Inbox Radar - Surum Bilgisi.py" "%WORK%\surum.txt"
"%VENV%\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed ^
  --name "Inbox Radar" --icon "%~dp0Inbox Radar - Simge.ico" --version-file "%WORK%\surum.txt" ^
  --distpath "Cikti" --workpath "%WORK%" --specpath "%WORK%" ^
  --add-data "%~dp0Inbox Radar - Ortak.py;." ^
  --add-data "%~dp0Inbox Radar - AI.py;." ^
  --add-data "%~dp0Inbox Radar - Ajanda.py;." ^
  --add-data "%~dp0Inbox Radar - Dinleyici.pyw;." ^
  --add-data "%~dp0Inbox Radar - Arama Penceresi.pyw;." ^
  --hidden-import win32com --hidden-import win32com.client --hidden-import pythoncom --hidden-import pywintypes ^
  --hidden-import win32timezone --hidden-import win32event --hidden-import win32api --hidden-import win32clipboard --hidden-import ctypes.wintypes --hidden-import webbrowser --hidden-import html --hidden-import html.parser --hidden-import textwrap --hidden-import tempfile --hidden-import shutil --hidden-import struct --hidden-import hashlib --hidden-import logging --hidden-import traceback --hidden-import threading --hidden-import subprocess --hidden-import winerror --hidden-import winreg --hidden-import queue --hidden-import functools --hidden-import collections --hidden-import json --hidden-import datetime ^
  --hidden-import sqlite3 --hidden-import tkinter --hidden-import tkinter.ttk --hidden-import tkinter.messagebox --hidden-import tkinter.simpledialog --hidden-import tkinter.filedialog ^
  --hidden-import docx --hidden-import openpyxl --hidden-import openpyxl.styles --hidden-import openpyxl.utils --hidden-import pptx --hidden-import pypdf ^
  --collect-data docx --collect-data pptx ^
  "Inbox Radar - Baslat.py"
echo.
echo Bitti: Cikti\Inbox Radar.exe
