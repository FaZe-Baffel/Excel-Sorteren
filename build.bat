@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\pyinstaller.exe" (
    echo Fout: .venv ontbreekt. Maak eerst de omgeving aan met Python en installeer requirements.txt.
    exit /b 1
)

call ".venv\Scripts\pyinstaller.exe" --noconsole --onefile --collect-all customtkinter main.py
if errorlevel 1 (
    echo Bouwen is mislukt.
    exit /b 1
)

echo Klaar: dist\main.exe
endlocal
