# Raport Transportowy i Harmonogram

Aplikacja do generowania raportów transportowych oraz harmonogramu z bazy danych Nawigator.

## Struktura projektu

```
Nowa rentowność/
├── rentownosc.py      # Główny plik aplikacji
├── config.py          # Konfiguracja połączenia z bazą danych
├── zlecenia.sql       # Zapytanie SQL zleceń transportowych
├── harmonogram_N.sql  # Zapytanie SQL harmonogramu nieobecności
├── harmonogram_pracy.sql  # Zapytanie SQL harmonogramu pracy
├── .gitignore         # Pliki do ignorowania przez Git
└── README.md          # Ten plik
```

## Instalacja

1. Zainstaluj wymagane pakiety:
```bash
pip install pandas pyodbc openpyxl
```

2. Skonfiguruj połączenie z bazą danych w pliku `config.py`:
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

```bash
python rentownosc.py
```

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

- `zlecenia.xlsx` - wygenerowany raport zleceń transportowych
- `harmonogram_nieobecnosci.xlsx` - harmonogram nieobecności pojazdów (N)
- `harmonogram_pracy.xlsx` - harmonogram pracy pojazdów (PRACA) 