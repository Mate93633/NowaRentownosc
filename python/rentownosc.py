import pyodbc
import pandas as pd
import os
from pathlib import Path
from calculations import calculate_all_formulas, set_correct_column_order
from powerbi_desktop import open_pbix_and_wait
from excel_refresh import refresh_excel_power_query
from config import DB_CONFIG, ZLECENIA_SQL_FILE, SQL_FILE, HARMONOGRAM_SQL_FILE, HARMONOGRAM_PRACY_SQL_FILE, KLIENCI_SQL_FILE

def detect_sql_odbc_driver():
    """Zwraca najlepszy dostępny sterownik ODBC dla SQL Server."""
    try:
        installed = pyodbc.drivers()
    except Exception:
        installed = []

    installed_sql = [d for d in installed if "SQL Server" in d]

    preferred = []
    if DB_CONFIG.get('driver'):
        preferred.append(DB_CONFIG.get('driver'))
    preferred.extend([
        'ODBC Driver 18 for SQL Server',
        'ODBC Driver 17 for SQL Server',
        'SQL Server'
    ])

    for name in preferred:
        if name in installed_sql:
            return name

    return preferred[0] if preferred else 'ODBC Driver 18 for SQL Server'

def build_connection_string():
    """Buduje string połączenia z bazą danych"""
    chosen_driver = detect_sql_odbc_driver()

    server_value = (DB_CONFIG.get('server') or '').strip()
    force_tcp_env = os.getenv('DB_FORCE_TCP', '1').lower()
    force_tcp = force_tcp_env in ('1', 'true', 'yes', 'y')
    if force_tcp and not server_value.lower().startswith(('tcp:', 'np:', 'lpc:')):
        server_value = f"tcp:{server_value}"

    encrypt_value = (DB_CONFIG.get('encrypt') or os.getenv('DB_ENCRYPT', 'yes')).strip()
    trust_value = (DB_CONFIG.get('trust_server_certificate') or os.getenv('DB_TRUST_CERT', 'yes')).strip()
    timeout_value = (DB_CONFIG.get('timeout') or os.getenv('DB_TIMEOUT', '')).strip()

    username = (DB_CONFIG.get('username') or '').strip()
    password = DB_CONFIG.get('password') or ''

    auth_part = (
        f"UID={username};PWD={password};" if username else "Trusted_Connection=yes;"
    )

    timeout_part = f"Connection Timeout={timeout_value};" if timeout_value else ""

    return (
        f"DRIVER={{{chosen_driver}}};"
        + f"SERVER={server_value};"
        + f"DATABASE={DB_CONFIG.get('database', '')};"
        + auth_part
        + f"Encrypt={encrypt_value};"
        + f"TrustServerCertificate={trust_value};"
        + timeout_part
    )

def load_sql_query():
    """Wczytuje zapytanie SQL z pliku"""
    try:
        with open(SQL_FILE, 'r', encoding='utf-8') as file:
            return file.read()
    except FileNotFoundError:
        print(f"Błąd: Nie znaleziono pliku {SQL_FILE}")
        return None

def load_harmonogram_N_query():
    """Wczytuje zapytanie harmonogramu SQL z pliku"""
    try:
        with open(HARMONOGRAM_SQL_FILE, 'r', encoding='utf-8') as file:
            return file.read()
    except FileNotFoundError:
        print(f"Błąd: Nie znaleziono pliku {HARMONOGRAM_SQL_FILE}")
        return None

def load_harmonogram_pracy_query():
    """Wczytuje zapytanie harmonogramu pracy SQL z pliku"""
    try:
        with open(HARMONOGRAM_PRACY_SQL_FILE, 'r', encoding='utf-8') as file:
            return file.read()
    except FileNotFoundError:
        print(f"Błąd: Nie znaleziono pliku {HARMONOGRAM_PRACY_SQL_FILE}")
        return None

def load_zlecenia_query():
    """Wczytuje zapytanie zlecenia SQL z pliku"""
    try:
        with open(ZLECENIA_SQL_FILE, 'r', encoding='utf-8') as file:
            return file.read()
    except FileNotFoundError:
        print(f"Błąd: Nie znaleziono pliku {ZLECENIA_SQL_FILE}")
        return None

def load_klienci_query():
    """Wczytuje zapytanie klientów SQL z pliku"""
    try:
        with open(KLIENCI_SQL_FILE, 'r', encoding='utf-8') as file:
            return file.read()
    except FileNotFoundError:
        print(f"Błąd: Nie znaleziono pliku {KLIENCI_SQL_FILE}")
        return None

def load_and_process_klienci(conn):
    """Wczytuje i przetwarza dane klientów"""
    query = load_klienci_query()
    if query is None:
        return None
    
    print("Pobieranie danych klientów...")
    df = pd.read_sql(query, conn)
    print(f"Pobrano {len(df)} rekordów klientów")
    
    return df

def load_and_process_harmonogram_N(conn):
    """Wczytuje i przetwarza dane harmonogramu nieobecności"""
    query = load_harmonogram_N_query()
    if query is None:
        return None
    
    print("Pobieranie danych harmonogramu nieobecności...")
    df = pd.read_sql(query, conn)
    print(f"Pobrano {len(df)} rekordów harmonogramu nieobecności")
    
    # Konwertuj daty
    df['Data'] = pd.to_datetime(df['Data'], errors="coerce")
    
    return df

def load_and_process_harmonogram_pracy(conn):
    """Wczytuje i przetwarza dane harmonogramu pracy"""
    query = load_harmonogram_pracy_query()
    if query is None:
        return None
    
    print("Pobieranie danych harmonogramu pracy...")
    df = pd.read_sql(query, conn)
    print(f"Pobrano {len(df)} rekordów harmonogramu pracy")
    
    # Konwertuj daty
    df['Data'] = pd.to_datetime(df['Data'], errors="coerce")
    
    return df

def load_and_process_zlecenia(conn):
    """Wczytuje i przetwarza dane zleceń (usuwa duplikaty, konwertuje daty, poprawia nazwiska)"""
    query = load_zlecenia_query()
    if query is None:
        return None

    print("Pobieranie danych zleceń...")
    df = pd.read_sql(query, conn)
    print(f"Pobrano {len(df)} rekordów zleceń")

    # Usuń duplikaty
    initial_count = len(df)
    df = df.drop_duplicates(subset=["Nr pełny"]).copy()
    final_count = len(df)
    removed_count = initial_count - final_count
    print(f"Usunięto {removed_count} duplikatów (z {initial_count} na {final_count} rekordów)")

    # Konwertuj kolumny dat na datetime
    date_columns = ["Podjęcie", "Podjęcie rzeczywiste", "Dostarczenie", "Dostarczenie rzeczywiste", "POCZATEK", "KONIEC"]
    for col in date_columns:
        df.loc[:, col] = pd.to_datetime(df[col], errors="coerce")

    # Upewnij się, że brak wartości tekstowych nie wyświetla się jako 0 w Excel (wstępne czyszczenie)
    def _clean_text_zeros(local_df, columns):
        for c in columns:
            if c in local_df.columns:
                local_df.loc[:, c] = local_df[c].astype(object)
                local_df.loc[:, c] = local_df[c].replace({0: "", 0.0: "", "0": "", "0.0": ""})
                local_df.loc[local_df[c].isna(), c] = ""
        return local_df

    df = _clean_text_zeros(df, [
        "Kierowca 1", "Kierowca 2", "Zleceniodawca", "Przewoźnik adres", "Trasa",
        "Ref. przewoźnika *", "Nr pom. naczepy", "Opiekun spedycyjny", "Opiekun operacyjny",
        "Przyjmujący zlecenie (opiekun)"
    ])

    # Popraw nazwiska
    df.loc[:, "Opiekun spedycyjny"] = df["Opiekun spedycyjny"].replace("Strzala Cezary", "Strzała Cezary")
    df.loc[:, "Przyjmujący zlecenie (opiekun)"] = df["Przyjmujący zlecenie (opiekun)"].replace("Strzala Cezary", "Strzała Cezary")
    df.loc[:, "Opiekun operacyjny"] = df["Opiekun operacyjny"].replace("Strzala Cezary", "Strzała Cezary")

    return df

def safe_save_excel(df, file_path, description):
    """Bezpiecznie zapisuje plik Excel z obsługą błędów"""
    try:
        import time, stat
        # 1) Spróbuj zapisać bez usuwania (3 próby na wypadek chwilowej blokady)
        for attempt in range(1, 4):
            try:
                df.to_excel(file_path, index=False)
                print(f"Zapisano: {file_path}")
                return True
            except PermissionError as e:
                print(f"UWAGA: Problem z zapisem (próba {attempt}/3): {e}")
                # Usuń atrybut tylko-do-odczytu jeśli ustawiony
                if os.path.exists(file_path):
                    try:
                        os.chmod(file_path, stat.S_IWRITE)
                    except Exception:
                        pass
                time.sleep(0.4)

        # 2) Próba nadpisania po usunięciu (jeśli się uda)
        if os.path.exists(file_path):
            try:
                os.remove(file_path)
                print(f"Usunięto stary plik: {file_path}")
                df.to_excel(file_path, index=False)
                print(f"Zapisano: {file_path}")
                return True
            except PermissionError:
                pass

        # 3) Ostatecznie zapisz kopię zapasową
        backup_path = file_path.replace('.xlsx', '_backup.xlsx')
        print(f"📝 Zapisuję jako: {backup_path}")
        df.to_excel(backup_path, index=False)
        return False

    except Exception as e:
        print(f"BLAD podczas zapisywania {file_path}: {e}")
        return False

def main():
    """Główna funkcja aplikacji - ZOPTYMALIZOWANA z connection pooling"""
    print("Rozpoczynam pobieranie danych...")
    # 1) Na starcie: odśwież Power Query w Excelu (dane_wsadowe.xlsx)
    try:
        print("\n[Excel] Odświeżam Power Query w 'excel/dane_wsadowe.xlsx' (start aplikacji)...")
        ok = refresh_excel_power_query()
        print(f"[Excel] Odświeżanie (start) zakończone: {'OK' if ok else 'NIEPOWODZENIE'}")
    except Exception as e:
        print(f"[Excel] Błąd odświeżania Power Query na starcie: {e}")
    
    # Połącz z bazą danych - JEDNA SESJA dla wszystkich operacji
    conn_str = build_connection_string()
    conn = None
    
    try:
        try:
            available_sql_drivers = [d for d in pyodbc.drivers() if "SQL Server" in d]
        except Exception:
            available_sql_drivers = []
        print(f"Dostępne sterowniki ODBC (SQL Server): {available_sql_drivers}")
        selected_driver = detect_sql_odbc_driver()
        print(f"Wybrany sterownik ODBC: {selected_driver}")
        server_value = (DB_CONFIG.get('server') or '').strip()
        force_tcp_env = os.getenv('DB_FORCE_TCP', '1').lower()
        force_tcp = force_tcp_env in ('1', 'true', 'yes', 'y')
        server_preview = (
            f"tcp:{server_value}" if force_tcp and not server_value.lower().startswith(('tcp:', 'np:', 'lpc:')) else server_value
        )
        print(f"Serwer docelowy: {server_preview}")

        print("🔗 Łączenie z bazą danych (optymalizowane - jedno połączenie)...")
        conn = pyodbc.connect(conn_str)
        
        # Pobierz i przetwórz dane harmonogramu nieobecności
        df_harmonogram = load_and_process_harmonogram_N(conn)
        if df_harmonogram is None:
            return
        
        # Pobierz i przetwórz dane harmonogramu pracy
        df_harmonogram_pracy = load_and_process_harmonogram_pracy(conn)
        if df_harmonogram_pracy is None:
            return
        
        # Pobierz i przetwórz dane klientów
        df_klienci = load_and_process_klienci(conn)
        if df_klienci is None:
            print("Ostrzeżenie: Nie udało się pobrać danych klientów")
        
        # Pobierz i przetwórz dane zleceń
        df_zlecenia = load_and_process_zlecenia(conn)
        if df_zlecenia is None:
            return
        
        print("Wszystkie dane pobrane z jednego połączenia z bazą danych")
        
        # Katalog wyjściowy niezależny od CWD
        EXCEL_DIR = Path(__file__).resolve().parent.parent / 'excel'
        EXCEL_DIR.mkdir(parents=True, exist_ok=True)

        # Zapisz harmonogram nieobecności do pliku Excel
        output_file_nieobecnosci = str(EXCEL_DIR / 'harmonogram_nieobecnosci.xlsx')
        print(f"Zapisywanie do pliku {output_file_nieobecnosci}...")
        if safe_save_excel(df_harmonogram, output_file_nieobecnosci, "harmonogram nieobecności"):
            print(f"Harmonogram nieobecności został pomyślnie wygenerowany: {output_file_nieobecnosci}")
            print(f"Rozmiar pliku: {len(df_harmonogram)} rekordów")
        
        # Zapisz harmonogram pracy do pliku Excel
        output_file_pracy = str(EXCEL_DIR / 'harmonogram_pracy.xlsx')
        print(f"Zapisywanie do pliku {output_file_pracy}...")
        if safe_save_excel(df_harmonogram_pracy, output_file_pracy, "harmonogram pracy"):
            print(f"Harmonogram pracy został pomyślnie wygenerowany: {output_file_pracy}")
            print(f"Rozmiar pliku: {len(df_harmonogram_pracy)} rekordów")
        
        # Zapisz klientów do pliku Excel (jeśli udało się pobrać)
        if df_klienci is not None:
            output_file_klienci = str(EXCEL_DIR / 'klienci.xlsx')
            print(f"Zapisywanie do pliku {output_file_klienci}...")
            if safe_save_excel(df_klienci, output_file_klienci, "klienci"):
                print(f"Klienci zostali pomyślnie wygenerowani: {output_file_klienci}")
                print(f"Rozmiar pliku: {len(df_klienci)} rekordów")

        # Aplikacja zaczyna od pustej karty - dane pobierane są bezpośrednio z bazy danych
        # Nie ma potrzeby usuwać kolumn, ponieważ DataFrame jest świeży
        
        # Oblicz wszystkie formuły Excel (przekaż DataFrame klientów i harmonogramy)
        df_zlecenia = calculate_all_formulas(
            df_zlecenia,
            df_klienci=df_klienci,
            df_harmonogram_pracy=df_harmonogram_pracy,
            df_harmonogram_N=df_harmonogram,
        )
        
        # DEBUG: sprawdź wartość Koszt dniówki znormalizowany dla konkretnego zlecenia przed/po reorder
        try:
            mask_dbg = df_zlecenia['Nr pełny'].astype(str).str.strip() == '17057/07/2025/L'
            if mask_dbg.any():
                r = df_zlecenia.loc[mask_dbg].iloc[0]
                print(f"[DBG przed reorder] KDZ={r.get('Koszt dniówki znormalizowany')}, DNI PROP. ILOŚĆ={r.get('DNI PROP. ILOŚĆ')}, RT={r.get('ROK-TYDZIEN')}")
        except Exception:
            pass

        # Ustaw prawidłową kolejność kolumn zgodnie z kolumn.xlsx
        df_zlecenia = set_correct_column_order(df_zlecenia)

        try:
            mask_dbg = df_zlecenia['Nr pełny'].astype(str).str.strip() == '17057/07/2025/L'
            if mask_dbg.any():
                r = df_zlecenia.loc[mask_dbg].iloc[0]
                print(f"[DBG po reorder] KDZ={r.get('Koszt dniówki znormalizowany')}")
        except Exception:
            pass

        # Usunięto dodatkowe przeliczanie KDZ – defragmentacja zachowuje nadpisane kolumny

        # Końcowe czyszczenie wszystkich kolumn tekstowych: zamień 0/"0"/NaN na pusty string
        text_like_columns = [
            "Kierowca 1", "Kierowca 2", "Zleceniodawca", "Przewoźnik adres", "Trasa",
            "Ref. przewoźnika *", "Nr pom. naczepy", "Opiekun spedycyjny", "Opiekun operacyjny",
            "Przyjmujący zlecenie (opiekun)", "miejsce zjazdu", "zjazdowe", "Spedytor", "Lider",
            "Zleceniodawca auto", "Relacja", "Stała relacja", "CZY_KLIENT", "Spedycja\nsprawdzenie",
            "Spedycja\nsprawdzenie 2", "Spedycja przypisanie", "Zleceniodawca przypisanie",
            "FRACHT\nsprawdzenie", "MARŻA sprawdzenie", "BEZ FRACHTU sprawdzenie", "DATY sprawdzenie",
            "UJEMNE KOSZTY sprawdzenie", "Kod załadunku", "KOD ZAŁ", "Kod rozładunku", "KOD ROZ",
            "Region pomocnicza załadunek", "Region załadunek", "Region poprzed. rozładunek pomocnicza",
            "Region poprzed. rozładunek", "Region rozładunek pomocnicza", "Region rozładunek",
            "Dzień rozładunku dzień tygodnia"
        ]
        for col in text_like_columns:
            if col in df_zlecenia.columns and df_zlecenia[col].dtype == object:
                df_zlecenia.loc[:, col] = df_zlecenia[col].replace({0: "", 0.0: "", "0": "", "0.0": ""})
                df_zlecenia.loc[df_zlecenia[col].isna(), col] = ""
        
        # Zapisz zlecenia do pliku Excel
        output_file_zlecenia = str(EXCEL_DIR / 'zlecenia.xlsx')
        print(f"Zapisywanie do pliku {output_file_zlecenia}...")
        if safe_save_excel(df_zlecenia, output_file_zlecenia, "zlecenia"):
            print(f"Zlecenia zostały pomyślnie wygenerowane: {output_file_zlecenia}")
            print(f"Rozmiar pliku: {len(df_zlecenia)} rekordów")

        print("\nPrzykładowe dane harmonogramu nieobecności:")
        print(df_harmonogram.head(5))
        
        print("\nPrzykładowe dane harmonogramu pracy:")
        print(df_harmonogram_pracy.head(5))

        print("\nPrzykładowe dane zlecenia:")
        print(df_zlecenia.head(5))
        
        # Otwórz PBIX lokalnie i odczekaj (opcjonalnie)
        try:
            print("\n[PowerBI Desktop] Próba otwarcia PBIX (opcjonalnie)...")
            open_pbix_and_wait()
        except Exception as e:
            print(f"[PowerBI Desktop] Błąd przy otwieraniu PBIX: {e}")

    except pyodbc.Error as e:
        print(f"BLAD połączenia z bazą danych: {e}")
    except Exception as e:
        import traceback
        print(f"BLAD: Wystąpił błąd: {e}")
        traceback.print_exc()
    finally:
        # WAŻNE: Zawsze zamknij połączenie
        if conn:
            conn.close()
            print("🔒 Połączenie z bazą danych zamknięte")


if __name__ == "__main__":
    main()

    


