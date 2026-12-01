@echo off
chcp 65001 >nul
cd /d "%~dp0"

if not exist "venv\Scripts\python.exe" (
    echo Pierwsze uruchomienie: tworzenie srodowiska i instalacja bibliotek...
    echo Moze to potrwac kilka minut. Wymagany jest dostep do internetu.
    python -m venv venv
    if errorlevel 1 (
        echo.
        echo BLAD: Nie wykryto Pythona.
        echo Zainstaluj Python 3.10-3.12 ze strony python.org i zaznacz opcje "Add python.exe to PATH".
        pause
        exit /b 1
    )
    call venv\Scripts\activate
    python -m pip install --upgrade pip
    pip install -r requirements.txt
) else (
    call venv\Scripts\activate
)

echo Uruchamianie aplikacji...
python speciesnet_video_app.py
if errorlevel 1 pause