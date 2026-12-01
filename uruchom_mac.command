#!/bin/bash
cd "$(dirname "$0")"

PYTHON_BIN=""
for cmd in python3.12 python3.11 python3.10 python3; do
    if command -v "$cmd" >/dev/null 2>&1; then
        PYTHON_BIN="$cmd"
        break
    fi
done

if [ -z "$PYTHON_BIN" ]; then
    echo "BLAD: Nie wykryto Pythona 3."
    echo "Zainstaluj Python 3.11 lub 3.12 ze strony https://www.python.org/downloads/"
    read -p "Nacisnij Enter, aby zamknac..."
    exit 1
fi

if [ ! -f "venv/bin/python" ]; then
    echo "Pierwsze uruchomienie: tworzenie srodowiska ($PYTHON_BIN) i instalacja bibliotek..."
    echo "Moze to potrwac kilka minut. Wymagany jest dostep do internetu."
    "$PYTHON_BIN" -m venv venv
    source venv/bin/activate
    python -m pip install --upgrade pip
    pip install -r requirements.txt
    if [ $? -ne 0 ]; then
        echo "Probuje alternatywnej instalacji (--use-pep517)..."
        pip install -r requirements.txt --use-pep517
    fi
else
    source venv/bin/activate
fi

echo "Uruchamianie aplikacji..."
python speciesnet_video_app.py
if [ $? -ne 0 ]; then
    echo ""
    read -p "Wystapil blad. Nacisnij Enter, aby zamknac..."
fi