@echo off
rem Situs materi versi lokal + Upload ke Markaz. Tutup jendela ini untuk berhenti.
cd /d "%~dp0"
start "" http://127.0.0.1:5070
python markaz\web.py
