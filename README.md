# Raport Transportowy i Harmonogram

Aplikacja do generowania raportów transportowych oraz harmonogramu z bazy danych Nawigator.

## Struktura projektu

```
Nowa rentowność/
├── excel/                         # Pliki wejściowe/wyjściowe Excel (ignorowane przez Git)
├── python/
│   ├── rentownosc.py              # Główny plik aplikacji
│   ├── calculations.py            # Obliczenia i transformacje danych
│   └── config.py                  # Konfiguracja połączenia z bazą danych (ignorowany przez Git)
├── sql/
│   ├── zlecenia.sql               # Zapytanie SQL zleceń transportowych
│   ├── harmonogram_N.sql          # Zapytanie SQL harmonogramu nieobecności
│   └── harmonogram_pracy.sql      # Zapytanie SQL harmonogramu pracy
├── .gitignore                     # Pliki do ignorowania przez Git
└── README.md                      # Ten plik
```

## Instalacja

1. Zainstaluj wymagane pakiety:
```bash
pip install pandas pyodbc openpyxl
```

2. Skonfiguruj połączenie z bazą danych w pliku `python/config.py`:
```python
DB_CONFIG = {
    'driver': 'SQL Server',
    'server': '10.150.200.96,49712',
    'database': 'Nawigator',
    'username': 'twoja_nazwa_uzytkownika',
    'password': 'twoje_haslo'
}
```

## Uruchomienie

W katalogu głównym repozytorium:

```bash
# Windows / macOS / Linux
python python/rentownosc.py

# Alternatywnie:
# python -m python.rentownosc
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