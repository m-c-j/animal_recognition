# Analizator Filmów – SpeciesNet (Polska)

Prosta aplikacja okienkowa do automatycznej analizy filmów (np. z fotopułapek) za pomocą modelu **Google SpeciesNet** z filtrem geograficznym dla **Polski (`POL`)**. Wyniki zapisywane są do pliku Excel (`.xlsx`) z informacją, czy wykryto małe zwierzę (`vole`, `mouse`, `rodent`, `squirrel`), oraz z nazwą rozpoznanego gatunku (również w przypadku innych zwierząt).

---

## Zawartość folderu

Przed uruchomieniem upewnij się, że cały folder został **rozpakowany** (nie uruchamiaj plików bezpośrednio z archiwum `.zip`) i zawiera:

- `speciesnet_video_app.py` – główny program
- `requirements.txt` – lista wymaganych bibliotek
- `uruchom_windows.bat` – plik uruchamiający dla Windows
- `uruchom_mac.command` – plik uruchamiający dla macOS
- `README.md` – ta instrukcja

---

## Wymagania wstępne

1. **Python w wersji 3.10, 3.11 lub 3.12** (zalecany **3.11** lub **3.12** ze strony [python.org](https://www.python.org/downloads/)).
   - *Uwaga:* Nowsze wersje (np. 3.13+) mogą nie mieć jeszcze gotowych pakietów dla wszystkich bibliotek AI.
2. **Dostęp do internetu podczas pierwszego uruchomienia** – program jednorazowo pobierze biblioteki (ok. 1–2 GB) oraz wagi modelu SpeciesNet (ok. 300 MB). Każde kolejne uruchomienie działa już **offline**.
3. Ok. **4 GB wolnego miejsca na dysku**.

---

## Uruchomienie na Windows

1. Zainstaluj **Python 3.11 lub 3.12** ze strony [python.org/downloads/windows](https://www.python.org/downloads/windows/).
   - **WAŻNE:** Na pierwszym ekranie instalatora zaznacz na dole pole **„Add python.exe to PATH”**, a dopiero potem kliknij *Install Now*.
2. Rozpakuj folder z aplikacją (np. na Pulpit lub do Dokumentów).
3. Kliknij dwukrotnie plik **`uruchom_windows.bat`**.
   - Jeśli pojawi się niebieskie okno *Windows Defender SmartScreen* („System Windows ochronił ten komputer”), kliknij **Więcej informacji** → **Uruchom mimo to**.
4. Przy pierwszym uruchomieniu otworzy się czarne okno terminala i automatycznie zainstaluje biblioteki (może to potrwać 3–10 minut). Po zakończeniu uruchomi się okno aplikacji.
5. **Kolejne uruchomienia:** wystarczy ponownie kliknąć dwukrotnie `uruchom_windows.bat` – aplikacja otworzy się od razu.

### Alternatywnie (ręcznie z terminala na Windows)

Jeśli plik `.bat` jest blokowany przez politykę komputera, otwórz **Wiersz polecenia (cmd)** lub **PowerShell** w folderze aplikacji i wpisz kolejno:

```bat
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python speciesnet_video_app.py
```

---

## Uruchomienie na macOS (Mac)

1. Zainstaluj **Python 3.11 lub 3.12** za pomocą oficjalnego instalatora ze strony [python.org/downloads/macos](https://www.python.org/downloads/macos/) *(oficjalny instalator zawiera bibliotekę okienkową Tkinter potrzebną aplikacji)*.
2. Rozpakuj folder z aplikacją (np. na Biurko).
3. **Jednorazowe nadanie uprawnień (tylko przed pierwszym uruchomieniem):**
   - Otwórz aplikację **Terminal** (skrót `Cmd + Spacja`, wpisz `Terminal`).
   - Wpisz `chmod +x ` (ze spacją na końcu), przeciągnij plik `uruchom_mac.command` myszką do okna Terminala i naciśnij **Enter**.
4. Kliknij prawym przyciskiem myszy plik **`uruchom_mac.command`** i wybierz **Otwórz**.
   - Jeśli macOS zablokuje plik jako pochodzący od niezweryfikowanego twórcy, wejdź w **Ustawienia systemowe → Prywatność i ochrona**, zjedź na dół i kliknij **Mimo to otwórz**.
5. Poczekaj na jednorazową instalację bibliotek w oknie Terminala. Po zakończeniu otworzy się okno aplikacji.
6. **Kolejne uruchomienia:** wystarczy dwukrotnie kliknąć `uruchom_mac.command`.

### Alternatywnie (ręcznie z Terminala na macOS)

Wejdź w Terminalu do folderu aplikacji (`cd ` + przeciągnij folder do okna Terminala, potem Enter) i wykonaj:

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
python speciesnet_video_app.py
```

---

## Jak korzystać z aplikacji

1. **Folder z filmami:** kliknij *Wybierz folder...* i wskaż katalog zawierający pliki wideo (`.mp4`, `.avi`, `.mov`, `.mkv`, `.wmv`, `.m4v`).
2. **Plik wynikowy Excel:** ścieżka podpowie się automatycznie jako `wyniki_speciesnet.xlsx` w folderze z filmami (możesz ją zmienić).
3. **Ustawienia analizy:**
   - **Dla filmów ok. 10-sekundowych z małymi ssakami zalecane ustawienia to:**
     - `Klatka co [sek]`: **`0.5`** (ok. 20 klatek na film)
     - `Min. pewność`: **`0.40`**
   - Jeśli gryzonie przebiegają błyskawicznie lub nagrania są nocne, zmniejsz odstęp do `0.3` i próg do `0.30`.
4. Kliknij **▶ Rozpocznij analizę**. Przy pierwszej analizie w historii programu model pobierze wagi AI (~300 MB) – może to chwilowo zatrzymać pasek postępu na 0%.
5. Możesz przerwać pracę w dowolnym momencie przyciskiem **■ Przerwij i zapisz** – przeanalizowane dotąd filmy zostaną zapisane do Excela.

---

## Opis kolumn w pliku wynikowym Excel

| Kolumna | Znaczenie |
| :--- | :--- |
| `video_ID` | Nazwa pliku wideo (bez rozszerzenia) |
| `present` | `Tak`, jeśli wykryto małe zwierzę (`vole`, `mouse`, `rodent`, `squirrel`), w przeciwnym razie `Nie` |
| `species` | Nazwa wykrytego małego zwierzęcia; jeśli go brak, a pojawiło się inne zwierzę – jego nazwa (np. `red fox`), albo `brak` |
| `category` | Kategoria do szybkiego filtrowania: `małe zwierzę`, `inne zwierzę` lub `brak` |
| `confidence` | Najwyższa pewność modelu (0–1) dla głównej detekcji |
| `all_detected` | Wszystkie gatunki wykryte na klatkach danego filmu |

---

## Najczęstsze problemy

- **Błąd: „Nie wykryto Pythona” (Windows):** Odinstaluj lub uruchom ponownie instalator Pythona i upewnij się, że zaznaczono opcję **„Add python.exe to PATH”**.
- **Błąd: `ModuleNotFoundError: No module named '_tkinter'` (macOS):** Python został prawdopodobnie zainstalowany przez Homebrew zamiast z `python.org`. Zainstaluj oficjalną paczkę z `python.org` lub w Terminalu wykonaj `brew install python-tk@3.12` (dopasowując numer wersji), usuń folder `venv` i uruchom skrypt ponownie.
- **Analiza trwa długo:** Na laptopach bez dedykowanej karty NVIDIA obliczenia wykonuje procesor (CPU). Zwiększenie parametru *Klatka co [sek]* (np. z `0.5` na `1.0`) dwukrotnie przyspieszy analizę.
- **Ostrzeżenie `pkg_resources is deprecated` w czarnym oknie:** Jest całkowicie niegroźne i nie wpływa na działanie programu ani na wyniki w Excelu.