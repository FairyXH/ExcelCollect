@echo off
cd /d "%~dp0"
python -m PyInstaller --onefile --windowed main.py
move /Y dist\main.exe .
rd /s /q dist
rd /s /q build
del /f /q *.spec
pause
