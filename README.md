# Raport Transportowy i Harmonogram

Aplikacja do generowania raportów transportowych oraz harmonogramu z bazy danych Nawigator.

## Struktura projektu

```
Nowa rentowność/
├── venv/                          # Wirtualne środowisko Python (ignorowane przez Git)
├── excel/                         # Pliki wejściowe/wyjściowe Excel (ignorowane przez Git)
├── python/
│   ├── rentownosc.py              # Główny plik aplikacji
│   ├── calculations.py            # Obliczenia i transformacje danych
│   ├── config.py                  # Konfiguracja połączenia z bazą danych (ignorowany przez Git)
│   ├── excel_refresh.py           # Odświeżanie Power Query w Excel
│   └── powerbi_desktop.py         # Automatyzacja Power BI Desktop
├── sql/
│   ├── zlecenia.sql               # Zapytanie SQL zleceń transportowych
│   ├── harmonogram_N.sql          # Zapytanie SQL harmonogramu nieobecności
│   ├── harmonogram_pracy.sql      # Zapytanie SQL harmonogramu pracy
│   └── klienci.sql                # Zapytanie SQL danych klientów
├── .env                           # Zmienne środowiskowe (ignorowany przez Git)
├── .gitignore                     # Pliki do ignorowania przez Git
├── env.example                    # Przykładowy plik konfiguracji
├── requirements.txt               # Lista zależności Python
└── README.md                      # Ten plik
```

## Instalacja

### Szybki start (dla nowych użytkowników)

Jeśli dopiero klonujesz projekt z Git:

```bash
# 1. Sklonuj repozytorium
git clone <url_repozytorium>
cd "Nowa rentowność"

# 2. Utwórz wirtualne środowisko
py -m venv venv

# 3. Aktywuj środowisko
.\venv\Scripts\activate

# 4. Zainstaluj zależności
pip install -r requirements.txt

# 5. Skopiuj plik konfiguracyjny i uzupełnij dane
copy env.example .env
# Edytuj plik .env i uzupełnij dane połączenia z bazą danych

# 6. Uruchom aplikację
py python\rentownosc.py
```

---

### 1. Utwórz i aktywuj wirtualne środowisko

**Windows:**
```bash
# Utworzenie środowiska
py -m venv venv

# Aktywacja środowiska
.\venv\Scripts\activate
```

**Linux/macOS:**
```bash
# Utworzenie środowiska
python3 -m venv venv

# Aktywacja środowiska
source venv/bin/activate
```

### 2. Zainstaluj wymagane pakiety

```bash
pip install -r requirements.txt
```

Pakiety zawarte w `requirements.txt`:
- `pandas` - przetwarzanie danych
- `openpyxl` - obsługa plików Excel
- `pyodbc` - połączenie z SQL Server
- `pywin32` - automatyzacja Windows (Excel COM)
- `pywinauto` - automatyzacja Power BI Desktop
- `python-dotenv` - zarządzanie zmiennymi środowiskowymi

### 3. Skonfiguruj połączenie z bazą danych

Skopiuj plik przykładowy i uzupełnij własnymi danymi:
```bash
# Windows
copy env.example .env

# Linux/macOS
cp env.example .env
```

Następnie edytuj plik `.env` i uzupełnij dane połączenia:
```ini
DB_SERVER=twoj_serwer,port
DB_NAME=nazwa_bazy
DB_USER=uzytkownik
DB_PASS=haslo
```

**Alternatywnie:** Skonfiguruj bezpośrednio w `python/config.py` (nie zalecane - plik może być ignorowany przez Git).

## Uruchomienie

**WAŻNE:** Upewnij się, że wirtualne środowisko jest aktywowane (widzisz `(venv)` przed promptem).

```bash
# W katalogu głównym projektu
py python/rentownosc.py

# Lub przejdź do katalogu python i uruchom bezpośrednio
cd python
py rentownosc.py
```

### Integracja z Power BI Desktop (lokalnie)

Po wygenerowaniu plików Excel aplikacja może otworzyć lokalny plik PBIX i – opcjonalnie – spróbować kliknąć "Odśwież" w Power BI Desktop.

1) Dodatkowe pakiety (opcjonalnie do auto-odświeżania):
```bash
pip install pywinauto
```

2) Konfiguracja zmiennych środowiskowych (np. plik `.env`):
```ini
PBI_PBIX_PATH=C:\pelna\sciezka\do\raportu.pbix
# opcjonalnie, jeśli nie wykryje automatycznie:
PBI_DESKTOP_EXE=C:\Program Files\Microsoft Power BI Desktop\bin\PBIDesktop.exe
# ile czekać (minuty) na odświeżenie/załadowanie/kliknięcie
PBI_DESKTOP_TIMEOUT_MIN=15
# automatyczne kliknięcie „Odśwież” (przez pywinauto): 1=tak, 0=nie
PBI_DESKTOP_AUTO_REFRESH=1
```

3) Działanie:
- Po zapisie plików Excel skrypt otworzy PBIX.
- Jeśli `PBI_DESKTOP_AUTO_REFRESH=1`, spróbuje odnaleźć przycisk Odśwież/Refresh i kliknąć go.
- Następnie poczeka zadany czas (`PBI_DESKTOP_TIMEOUT_MIN`).

Uwaga: Układ i etykiety w Power BI Desktop mogą się różnić między wersjami/językami. Jeśli auto-klik nie zadziała, odśwież ręcznie lub dopasuj etykiety w `python/powerbi_desktop.py` (sekcja candidates).

## Funkcjonalności

- Pobieranie danych transportowych z bazy SQL Server
- Pobieranie danych harmonogramu z bazy SQL Server
- Przetwarzanie danych (usuwanie duplikatów, konwersja dat)
- Generowanie raportów Excel
- Obsługa błędów i komunikatów statusu

## Bezpieczeństwo

- Dane logowania są przechowywane w osobnym pliku `config.py`
- Plik `config.py` jest ignorowany przez Git (nie będzie commitowany)
- Zapytanie SQL jest w osobnym pliku dla lepszej czytelności

## Pliki wyjściowe

- `excel/zlecenia.xlsx` - wygenerowany raport zleceń transportowych
- `excel/harmonogram_nieobecnosci.xlsx` - harmonogram nieobecności pojazdów (N)
- `excel/harmonogram_pracy.xlsx` - harmonogram pracy pojazdów (PRACA)

Uwaga: pliki Excela oraz `python/config.py` są ignorowane przez Git zgodnie z `.gitignore`. `zlecenia.xlsx` jest nadpisywane przy kolejnych uruchomieniach.