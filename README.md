# SpeciesNet – Analizator Filmów i Zdjęć z Fotopułapek (Polska)

Aplikacja okienkowa w ciemnym motywie do automatycznej analizy materiałów z fotopułapek za pomocą modelu **Google SpeciesNet** z filtrem geograficznym dla **Polski (`POL`)**. Obsługuje dwa tryby pracy:

1. **Tryb 1: Analiza filmów** – analizuje gotowe pliki wideo i zapisuje wyniki do Excela.
2. **Tryb 2: Zdjęcia z fotopułapki → Film + Analiza** – przechodzi po podfolderach ze zdjęciami, składa z każdego folderu film `.mp4` o zadanej długości i analizuje zdjęcia przez SpeciesNet.

Wszystkie pliki, foldery i wiersze w wynikowym pliku Excel (`.xlsx`) są sortowane **rosnąco po nazwie** (sortowanie naturalne, np. `F000001` → `F000023` → `F000041` oraz `1` → `2` → `10` → `200`).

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

<<<<<<< HEAD
### Tryb 1: Analiza filmów

1. W polu **Folder z filmami** wskaż katalog z nagraniami.
   - Obsługiwane formaty: `.mp4`, `.avi`, `.mov`, `.mkv`, `.wmv`, `.m4v`.
   - Pozostałe pliki (Excel, zdjęcia, dokumenty, pliki ukryte zaczynające się od `.` oraz podfoldery) są **automatycznie pomijane**.
2. W polu **Plik Excel (.xlsx)** sprawdź lub zmień ścieżkę zapisu (domyślnie `wyniki_speciesnet.xlsx` w folderze z filmami).
3. Ustaw parametry analizy:
   - **Klatka co [sek]** (domyślnie `0.5`) – co ile sekund aplikacja wycina klatkę z filmu do analizy (dla filmu 10 s daje to ok. 20 klatek). Mniejsza wartość zwiększa szansę wykrycia szybko przebiegających gryzoni, większa przyspiesza analizę.
   - **Min. pewność** (domyślnie `0.75`) – minimalny próg pewności modelu (0.10–0.99), powyżej którego wykrycie trafia do wyników. Przy ciemnych nagraniach nocnych lub małych ssakach można obniżyć ten próg (np. do `0.40`–`0.50`).
4. Kliknij **▶ Rozpocznij analizę**.

---

### Tryb 2: Zdjęcia z fotopułapki → Film + Analiza

Przeznaczony do folderów ze zdjęciami wykonywanymi seriami lub w różnych odstępach czasowych (np. `EV00001/`, `EV00002/`, ... gdzie każdy folder zawiera różną liczbę zdjęć, np. 30 albo 40).

1. W polu **Folder główny zdjęć** wskaż katalog zawierający podfoldery ze zdjęciami (lub pojedynczy folder bezpośrednio ze zdjęciami).
   - Obsługiwane formaty zdjęć: `.jpg`, `.jpeg`, `.png`, `.bmp`, `.tif`, `.tiff`.
   - Ukryte foldery/pliki (zaczynające się od `.`) oraz folder zapisu wygenerowanych filmów są automatycznie pomijane.
2. Sprawdź domyślne ścieżki wynikowe:
   - **Folder na filmy `.mp4`** – domyślnie podfolder `wygenerowane_filmy`.
   - **Plik Excel (`.xlsx`)** – domyślnie `wyniki_zdjecia_speciesnet.xlsx`.
3. Dobierz ustawienia:
   - **Czas filmiku [sek]** (domyślnie `10.0`) – każdy folder ze zdjęciami zamieni się w film o dokładnie tej długości (tempo zmian zdjęć dopasowuje się automatycznie, np. 30 zdjęć / 10 s = 3,0 zdj./s; 40 zdjęć / 10 s = 4,0 zdj./s). Filmy są skalowane do maks. Full HD (`1920×1080`) dla szybkości i kompatybilności odtwarzaczy.
   - **Min. pewność** (domyślnie `0.75`) – minimalny próg pewności dla detekcji SpeciesNet.
   - **Twórz film (.mp4) z każdego folderu** – zapisuje gotowe filmy `.mp4` z nazwą odpowiadającą nazwie folderu.
   - **Analizuj zdjęcia przez SpeciesNet (Excel)** – przepuszcza oryginalne, posortowane po nazwie zdjęcia przez model AI i zapisuje wyniki do Excela (możesz odznaczyć, jeśli chcesz szybko złożyć same filmy bez analizy AI).
4. Kliknij **▶ Przetwórz foldery**.

---

### Postęp i przerywanie pracy

- Podczas pierwszej analizy w historii programu SpeciesNet jednorazowo pobiera wagi AI (~300 MB), co chwilowo zatrzymuje pasek postępu na 0%.
- Analiza odbywa się w małych paczkach (po 4 obrazy), a pasek statusu na żywo pokazuje bieżący etap (wycinanie klatek / tworzenie filmu / postęp SpeciesNet) oraz liczniki wykryć `tak` / `inne` / `nie`.
- Przycisk **■ Przerwij i zapisz** zatrzymuje pracę w ciągu kilku sekund po bieżącej paczce, usuwa niedokończony plik `.mp4` i zapisuje wszystkie dotąd ukończone wyniki do Excela.
=======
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
>>>>>>> ef3e46dd290f0f2c418172b96d08c3c62677b8b5

---

## Opis kolumn w pliku wynikowym Excel

Arkusz zawiera zamrożony nagłówek, włączony autofiltr, naturalne sortowanie rosnące po `video_ID` oraz kolorowe wyróżnienie kolumny `present`. Wykrycia ludzi (`human`), pojazdów (`vehicle`) i pustych klatek (`blank`) są ignorowane.

### Wspólne kolumny (Tryb 1 i Tryb 2)

| Kolumna | Znaczenie |
| :--- | :--- |
| `video_ID` | Nazwa pliku wideo (Tryb 1) lub nazwa folderu ze zdjęciami (Tryb 2), posortowana rosnąco po nazwie |
| `present` | Jedna z kategorii:<br>• **`tak`** – wykryto poszukiwane małe zwierzę (`vole`, `mouse`, `mice`, `rodent`, `rodentia`, `squirrel`)<br>• **`inne`** – wykryto inne zwierzę (niebędące na powyższej liście)<br>• **`nie`** – nie wykryto żadnego zwierzęcia<br>• **`błąd`** – błąd odczytu pliku wideo lub zdjęć |
| `species` | Najbardziej wiarygodny wykryty gatunek (dla `tak` lub `inne`; gdy oprócz małego zwierzęcia pojawiło się inne, podane jest w nawiasie) albo `brak` |
| `confidence` | Najwyższa pewność modelu (0–1) dla głównej detekcji |
| `all_detected` | Lista wszystkich gatunków wykrytych powyżej progu pewności |

### Dodatkowe kolumny w Trybie 2 (zdjęcia z fotopułapki)

| Kolumna | Znaczenie |
| :--- | :--- |
| `photo_count` | Liczba poprawnie wczytanych zdjęć w folderze |
| `video_duration_s` | Docelowy czas trwania filmu w sekundach |
| `effective_fps` | Wyliczone tempo zmian zdjęć (`liczba zdjęć / czas filmiku`) |
| `video_file` | Nazwa utworzonego pliku `.mp4` (kolumna pojawia się, gdy włączono tworzenie filmów) |

---

## Najczęstsze problemy

- **Błąd: „Nie wykryto Pythona” (Windows):** Uruchom ponownie instalator Pythona i upewnij się, że zaznaczono opcję **„Add python.exe to PATH”**.
- **Błąd: `ModuleNotFoundError: No module named '_tkinter'` (macOS):** Zainstaluj oficjalną wersję Pythona z `python.org` lub w Terminalu wykonaj `brew install python-tk@3.12` (dopasowując numer wersji), usuń folder `venv` i uruchom skrypt ponownie.
<<<<<<< HEAD
- **Zbyt wiele wyników `nie` przy małych ssakach:** Domyślny próg **Min. pewność = `0.75`** jest restrykcyjny. Obniż go w oknie aplikacji do `0.40`–`0.50` (a w Trybie 1 zmniejsz *Klatka co [sek]* do `0.3`–`0.5`).
- **Analiza trwa długo:** Na laptopach bez dedykowanej karty graficznej NVIDIA (lub procesora Apple Silicon) obliczenia wykonuje procesor (CPU). W Trybie 1 zwiększenie parametru *Klatka co [sek]* proporcjonalnie skraca czas przetwarzania.
=======
- **Analiza trwa długo:** Na laptopach bez karty graficznej NVIDIA obliczenia wykonuje procesor (CPU). Zwiększenie parametru *Klatka co [sek]* proporcjonalnie przyspiesza przetwarzanie.
>>>>>>> ef3e46dd290f0f2c418172b96d08c3c62677b8b5
