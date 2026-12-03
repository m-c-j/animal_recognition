# SpeciesNet – Analizator Filmów (Polska)

Aplikacja okienkowa do automatycznej analizy filmów (np. z fotopułapek) za pomocą modelu **Google SpeciesNet** z filtrem geograficznym dla **Polski (`POL`)**. Wyniki są sortowane rosnąco po numerze filmu (np. `1, 2, ..., 10, ..., 200`) i zapisywane do sformatowanego pliku Excel (`.xlsx`) z informacją, czy wykryto małe zwierzę (`vole`, `mouse`, `rodent`, `squirrel`)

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
   - *Uwaga:* Nowsze wersje (3.13+) mogą nie mieć jeszcze gotowych pakietów dla wszystkich bibliotek AI.
2. **Dostęp do internetu podczas pierwszego uruchomienia** – program jednorazowo pobierze biblioteki (ok. 1–2 GB) oraz wagi modelu SpeciesNet (ok. 300 MB). Kolejne uruchomienia działają już **offline**.
3. Ok. **4 GB wolnego miejsca na dysku**.

---

## Uruchomienie na Windows

1. Zainstaluj **Python 3.11 lub 3.12** ze strony [python.org/downloads/windows](https://www.python.org/downloads/windows/).
   - **WAŻNE:** Na pierwszym ekranie instalatora zaznacz na dole pole **„Add python.exe to PATH”**, a dopiero potem kliknij *Install Now*.
2. Rozpakuj folder z aplikacją (np. na Pulpit lub do Dokumentów).
3. Kliknij dwukrotnie plik **`uruchom_windows.bat`**.
   - Jeśli pojawi się okno *Windows Defender SmartScreen* („System Windows ochronił ten komputer”), kliknij **Więcej informacji** → **Uruchom mimo to**.
4. Przy pierwszym uruchomieniu otworzy się czarne okno terminala i automatycznie zainstaluje biblioteki (3–10 minut). Po zakończeniu pojawi się okno aplikacji.
5. **Kolejne uruchomienia:** wystarczy ponownie kliknąć dwukrotnie `uruchom_windows.bat`.

### Alternatywnie (ręcznie z terminala na Windows)

Jeśli plik `.bat` jest blokowany, otwórz **Wiersz polecenia (cmd)** lub **PowerShell** w folderze aplikacji i wpisz kolejno:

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
   - Wpisz `chmod +x ` (ze spacją na końcu), przeciągnij plik `uruchom_mac.command` do okna Terminala i naciśnij **Enter**.
4. Kliknij prawym przyciskiem myszy plik **`uruchom_mac.command`** i wybierz **Otwórz**.
   - Jeśli macOS zablokuje plik, wejdź w **Ustawienia systemowe → Prywatność i ochrona**, zjedź na dół i kliknij **Mimo to otwórz**.
5. Poczekaj na jednorazową instalację bibliotek w Terminalu, po której otworzy się okno programu.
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

1. **Folder z filmami:** kliknij *Wybierz folder* i wskaż katalog z nagraniami.
   - Obsługiwane formaty wideo: `.mp4`, `.avi`, `.mov`, `.mkv`, `.wmv`, `.m4v`.
   - Inne pliki znajdujące się w tym folderze (np. pliki Excel, zdjęcia, dokumenty, podfoldery) są **automatycznie pomijane**.
2. **Plik Excel (.xlsx):** ścieżka podpowiada się automatycznie jako `wyniki_speciesnet.xlsx` w folderze z filmami (możesz ją zmienić).
3. **Parametry analizy:**
   - Domyślne ustawienia (`Klatka co [sek]: 0.5`, `Min. pewność: 0.75`) są dobrane pod ok. 10-sekundowe filmy z małymi ssakami (~20 klatek na film).
   - Przy bardzo szybkich przebiegach lub ciemnych nagraniach nocnych można obniżyć odstęp do `0.3` i pewność do `0.30`.
   - Przy bardzo dużej liczbie filmów na słabszym laptopie zwiększenie odstępu do `1.0` skróci czas analizy o połowę.
4. Kliknij **▶ Rozpocznij analizę**. Podczas pierwszej analizy w historii programu model pobierze wagi AI (~300 MB), co chwilowo zatrzyma pasek postępu na 0%.
5. Przycisk **■ Przerwij i zapisz** zatrzymuje pracę po bieżącym filmie i zapisuje wszystkie uzyskane dotąd wyniki do Excela.

---

## Opis kolumn w pliku wynikowym Excel

Wiersze są zapisywane w kolejności rosnącej (naturalnej: `1, 2, 3, ..., 10, ..., 200`), z włączonym filtrem i kolorowym wyróżnieniem kolumny `present`.

| Kolumna | Znaczenie |
| :--- | :--- |
| `video_ID` | Nazwa pliku wideo (bez rozszerzenia), posortowana rosnąco |
| `present` | Jedna z trzech kategorii:<br>• **`tak`** – wykryto poszukiwane małe zwierzę (`vole`, `mouse`, `rodent`, `squirrel`)<br>• **`inne`** – wykryto inne zwierzę (niebędące na powyższej liście)<br>• **`nie`** – nie wykryto żadnego zwierzęcia |
| `species` | Nazwa wykrytego gatunku (dla `tak` lub `inne`) albo `brak` |
| `confidence` | Najwyższa pewność modelu (0–1) dla głównej detekcji |
| `all_detected` | Lista wszystkich gatunków wykrytych na klatkach danego filmu |

---

## Najczęstsze problemy

- **Błąd: „Nie wykryto Pythona” (Windows):** Uruchom ponownie instalator Pythona i upewnij się, że zaznaczono opcję **„Add python.exe to PATH”**.
- **Błąd: `ModuleNotFoundError: No module named '_tkinter'` (macOS):** Zainstaluj oficjalną wersję Pythona z `python.org` lub w Terminalu wykonaj `brew install python-tk@3.12` (dopasowując numer wersji), usuń folder `venv` i uruchom skrypt ponownie.
- **Analiza trwa długo:** Na laptopach bez karty graficznej NVIDIA obliczenia wykonuje procesor (CPU). Zwiększenie parametru *Klatka co [sek]* proporcjonalnie przyspiesza przetwarzanie.
