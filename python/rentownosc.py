import pyodbc
import pandas as pd
import os
from pathlib import Path
import tkinter as tk
from tkinter import ttk, messagebox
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
        "Przyjmujący zlecenie (opiekun)", "DYSPOZYTOR"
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

class EtapyAppGUI:
    """GUI do wyboru etapów wykonania aplikacji"""
    
    def __init__(self):
        self.selected_steps = {}
        self.root = None
        self.result = None
        
    def create_gui(self):
        """Tworzy okno GUI z checkboxami"""
        self.root = tk.Tk()
        self.root.title("Wybór etapów - Aplikacja Rentowność")
        self.root.geometry("600x500")
        self.root.resizable(False, False)
        
        # Centruj okno na ekranie
        self.root.eval('tk::PlaceWindow . center')
        
        # Główny frame
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Tytuł
        title_label = ttk.Label(main_frame, text="Wybierz etapy do wykonania:", 
                               font=('Arial', 14, 'bold'))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20))
        
        # Definicja etapów - uproszczona wersja
        self.steps_definition = [
            ("refresh_data_input", "1. Odśwież dane wsadowe", True),
            ("refresh_orders", "2. Odśwież Zlecenia (w tym harmonogram, obliczenia, zapisanie do excel)", True),
            ("refresh_powerbi", "3. Odśwież PowerBI", False),
        ]
        
        # Tworzenie checkboxów
        self.checkboxes = {}
        for i, (step_id, step_name, default_checked) in enumerate(self.steps_definition):
            var = tk.BooleanVar(value=default_checked)
            self.checkboxes[step_id] = var
            
            checkbox = ttk.Checkbutton(main_frame, text=step_name, variable=var)
            checkbox.grid(row=i+1, column=0, columnspan=2, sticky=tk.W, pady=5)
        
        # Separator
        separator = ttk.Separator(main_frame, orient='horizontal')
        separator.grid(row=len(self.steps_definition)+1, column=0, columnspan=2, 
                      sticky=(tk.W, tk.E), pady=20)
        
        # Frame dla przycisków
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=len(self.steps_definition)+2, column=0, columnspan=2, pady=10)
        
        # Przyciski pomocnicze
        ttk.Button(button_frame, text="Zaznacz wszystkie", 
                  command=self.select_all).grid(row=0, column=0, padx=5)
        ttk.Button(button_frame, text="Odznacz wszystkie", 
                  command=self.deselect_all).grid(row=0, column=1, padx=5)
        ttk.Button(button_frame, text="Tylko dane wsadowe", 
                  command=self.preset_data_only).grid(row=0, column=2, padx=5)
        ttk.Button(button_frame, text="Bez PowerBI", 
                  command=self.preset_without_powerbi).grid(row=0, column=3, padx=5)
        
        # Główne przyciski
        button_main_frame = ttk.Frame(main_frame)
        button_main_frame.grid(row=len(self.steps_definition)+3, column=0, columnspan=2, pady=20)
        
        ttk.Button(button_main_frame, text="Uruchom wybrane etapy", 
                  command=self.run_selected, style='Accent.TButton').grid(row=0, column=0, padx=10)
        ttk.Button(button_main_frame, text="Anuluj", 
                  command=self.cancel).grid(row=0, column=1, padx=10)
        
        # Informacja na dole
        info_label = ttk.Label(main_frame, 
                              text="Uwaga: Niektóre etapy zależą od poprzednich (np. obliczenia wymagają pobrania danych)",
                              font=('Arial', 9), foreground='gray')
        info_label.grid(row=len(self.steps_definition)+4, column=0, columnspan=2, pady=10)
        
    def select_all(self):
        """Zaznacza wszystkie checkboxy"""
        for var in self.checkboxes.values():
            var.set(True)
            
    def deselect_all(self):
        """Odznacza wszystkie checkboxy"""
        for var in self.checkboxes.values():
            var.set(False)
            
    def preset_data_only(self):
        """Preset: tylko dane wsadowe"""
        preset = {
            "refresh_data_input": True,
            "refresh_orders": False,
            "refresh_powerbi": False
        }
        for step_id, value in preset.items():
            if step_id in self.checkboxes:
                self.checkboxes[step_id].set(value)
                
    def preset_without_powerbi(self):
        """Preset: wszystko bez PowerBI"""
        preset = {
            "refresh_data_input": True,
            "refresh_orders": True,
            "refresh_powerbi": False
        }
        for step_id, value in preset.items():
            if step_id in self.checkboxes:
                self.checkboxes[step_id].set(value)
            
    def run_selected(self):
        """Uruchamia wybrane etapy"""
        # Sprawdź czy wybrano przynajmniej jeden etap
        selected = {step_id: var.get() for step_id, var in self.checkboxes.items()}
        if not any(selected.values()):
            messagebox.showwarning("Uwaga", "Proszę wybrać przynajmniej jeden etap do wykonania.")
            return
        
        # Sprawdź zależności między etapami i pokaż ostrzeżenia
        warnings = self._check_dependencies(selected)
        if warnings:
            warning_msg = "Uwagi dotyczące wybranych etapów:\n\n" + "\n".join(warnings)
            warning_msg += "\n\nCzy chcesz kontynuować?"
            if not messagebox.askyesno("Ostrzeżenie", warning_msg):
                return
            
        self.selected_steps = selected
        self.result = 'run'
        self.root.destroy()
        
    def _check_dependencies(self, selected):
        """Sprawdza zależności między etapami i zwraca ostrzeżenia"""
        warnings = []
        
        # PowerBI bez odświeżenia danych może być bezcelowe
        if selected.get("refresh_powerbi", False):
            has_data_refresh = any([
                selected.get("refresh_data_input", False),
                selected.get("refresh_orders", False)
            ])
            if not has_data_refresh:
                warnings.append("ℹ️ Otwieranie PowerBI bez odświeżenia danych może pokazywać stare dane")
        
        return warnings
        
    def cancel(self):
        """Anuluje operację"""
        self.result = 'cancel'
        self.root.destroy()
        
    def show_and_get_selection(self):
        """Pokazuje GUI i zwraca wybrane etapy"""
        self.create_gui()
        self.root.mainloop()
        
        if self.result == 'cancel':
            return None
        return self.selected_steps

def show_steps_selection_gui():
    """Funkcja pomocnicza do pokazania GUI wyboru etapów"""
    gui = EtapyAppGUI()
    return gui.show_and_get_selection()

def main():
    """Główna funkcja aplikacji - z GUI wyboru etapów"""
    print("Aplikacja Rentowność - wybór etapów wykonania")
    
    # Pokaż GUI wyboru etapów
    try:
        selected_steps = show_steps_selection_gui()
        if selected_steps is None:
            print("Operacja anulowana przez użytkownika.")
            return
    except Exception as e:
        print(f"Błąd przy wyświetlaniu GUI: {e}")
        print("Uruchamiam wszystkie etapy...")
        # Fallback - uruchom wszystkie etapy
        selected_steps = {
            "refresh_data_input": True,
            "refresh_orders": True,
            "refresh_powerbi": True
        }
    
    print(f"Wybrane etapy: {[k for k, v in selected_steps.items() if v]}")
    print("Rozpoczynam wykonywanie wybranych etapów...")
    
    # ETAP 1: Odśwież dane wsadowe
    if selected_steps.get("refresh_data_input", False):
        try:
            print("\n[ETAP 1] Odświeżam dane wsadowe (Power Query w Excel)...")
            ok = refresh_excel_power_query()
            print(f"[ETAP 1] Odświeżanie danych wsadowych: {'✅ OK' if ok else '❌ NIEPOWODZENIE'}")
        except Exception as e:
            print(f"[ETAP 1] Błąd odświeżania danych wsadowych: {e}")
    
    # ETAP 2: Odśwież Zlecenia (kompleksowy etap)
    if not selected_steps.get("refresh_orders", False):
        print("\n[ETAP 2] Pominięto odświeżanie zleceń")
        # Przejdź do PowerBI jeśli wybrany
        if selected_steps.get("refresh_powerbi", False):
            try:
                print("\n[ETAP 3] Otwieranie PowerBI Desktop...")
                open_pbix_and_wait()
                print("[ETAP 3] PowerBI Desktop zakończone")
            except Exception as e:
                print(f"[ETAP 3] Błąd przy otwieraniu PBIX: {e}")
        print("\n✅ Wszystkie wybrane etapy zostały wykonane!")
        return
    
    # ETAP 2: Odśwież Zlecenia (kompleksowy etap - wszystko w jednym)
    print("\n[ETAP 2] Rozpoczynam odświeżanie zleceń...")
    print("[ETAP 2] Obejmuje: harmonogramy, klientów, zlecenia, obliczenia, zapis do Excel")
    
    # Połącz z bazą danych - JEDNA SESJA dla wszystkich operacji
    conn_str = build_connection_string()
    conn = None
    
    # Zmienne do przechowywania danych
    df_harmonogram = None
    df_harmonogram_pracy = None
    df_klienci = None
    df_zlecenia = None
    
    try:
        try:
            available_sql_drivers = [d for d in pyodbc.drivers() if "SQL Server" in d]
        except Exception:
            available_sql_drivers = []
        print(f"[ETAP 2] Dostępne sterowniki ODBC (SQL Server): {available_sql_drivers}")
        selected_driver = detect_sql_odbc_driver()
        print(f"[ETAP 2] Wybrany sterownik ODBC: {selected_driver}")
        server_value = (DB_CONFIG.get('server') or '').strip()
        force_tcp_env = os.getenv('DB_FORCE_TCP', '1').lower()
        force_tcp = force_tcp_env in ('1', 'true', 'yes', 'y')
        server_preview = (
            f"tcp:{server_value}" if force_tcp and not server_value.lower().startswith(('tcp:', 'np:', 'lpc:')) else server_value
        )
        print(f"[ETAP 2] Serwer docelowy: {server_preview}")

        print("[ETAP 2] 🔗 Łączenie z bazą danych...")
        conn = pyodbc.connect(conn_str)
        
        # Pobierz i przetwórz dane harmonogramu nieobecności
        print("[ETAP 2] Pobieranie danych harmonogramu nieobecności...")
        df_harmonogram = load_and_process_harmonogram_N(conn)
        if df_harmonogram is None:
            print("[ETAP 2] ⚠️ Błąd: Nie udało się pobrać danych harmonogramu nieobecności")
        else:
            print(f"[ETAP 2] ✅ Harmonogram nieobecności: {len(df_harmonogram)} rekordów")
        
        # Pobierz i przetwórz dane harmonogramu pracy
        print("[ETAP 2] Pobieranie danych harmonogramu pracy...")
        df_harmonogram_pracy = load_and_process_harmonogram_pracy(conn)
        if df_harmonogram_pracy is None:
            print("[ETAP 2] ⚠️ Błąd: Nie udało się pobrać danych harmonogramu pracy")
        else:
            print(f"[ETAP 2] ✅ Harmonogram pracy: {len(df_harmonogram_pracy)} rekordów")
        
        # Pobierz i przetwórz dane klientów
        print("[ETAP 2] Pobieranie danych klientów...")
        df_klienci = load_and_process_klienci(conn)
        if df_klienci is None:
            print("[ETAP 2] ⚠️ Ostrzeżenie: Nie udało się pobrać danych klientów")
        else:
            print(f"[ETAP 2] ✅ Klienci: {len(df_klienci)} rekordów")
        
        # Pobierz i przetwórz dane zleceń
        print("[ETAP 2] Pobieranie i przetwarzanie danych zleceń...")
        df_zlecenia = load_and_process_zlecenia(conn)
        if df_zlecenia is None:
            print("[ETAP 2] ❌ Błąd: Nie udało się pobrać danych zleceń - przerywam etap")
            return
        else:
            print(f"[ETAP 2] ✅ Zlecenia: {len(df_zlecenia)} rekordów")
        
        print("[ETAP 2] Pobieranie danych z bazy zakończone")
        
        # Katalog wyjściowy niezależny od CWD
        EXCEL_DIR = Path(__file__).resolve().parent.parent / 'excel'
        EXCEL_DIR.mkdir(parents=True, exist_ok=True)

        # Oblicz wszystkie formuły Excel
        if df_zlecenia is not None:
            print("[ETAP 2] Rozpoczynam obliczenia formuł Excel...")
            try:
                df_zlecenia = calculate_all_formulas(
                    df_zlecenia,
                    df_klienci=df_klienci,
                    df_harmonogram_pracy=df_harmonogram_pracy,
                    df_harmonogram_N=df_harmonogram,
                )
                
                # Ustaw prawidłową kolejność kolumn zgodnie z kolumn.xlsx
                df_zlecenia = set_correct_column_order(df_zlecenia)

                # Końcowe czyszczenie wszystkich kolumn tekstowych: zamień 0/"0"/NaN na pusty string
                text_like_columns = [
                    "Kierowca 1", "Kierowca 2", "Zleceniodawca", "Przewoźnik adres", "Trasa",
                    "Ref. przewoźnika *", "Nr pom. naczepy", "Opiekun spedycyjny", "Opiekun operacyjny",
                    "Przyjmujący zlecenie (opiekun)", "miejsce zjazdu", "zjazdowe", "Spedytor", "Lider", "DYSPOZYTOR",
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
                
                print("[ETAP 2] ✅ Obliczenia formuł Excel zakończone")
            except Exception as e:
                print(f"[ETAP 2] ❌ Błąd podczas obliczeń: {e}")

        # Zapisywanie plików Excel
        print("[ETAP 2] Rozpoczynam zapisywanie plików Excel...")
        
        # Zapisz harmonogram nieobecności do pliku Excel (jeśli dane zostały pobrane)
        if df_harmonogram is not None:
            output_file_nieobecnosci = str(EXCEL_DIR / 'harmonogram_nieobecnosci.xlsx')
            if safe_save_excel(df_harmonogram, output_file_nieobecnosci, "harmonogram nieobecności"):
                print(f"[ETAP 2] ✅ Harmonogram nieobecności: {len(df_harmonogram)} rekordów")
        
        # Zapisz harmonogram pracy do pliku Excel (jeśli dane zostały pobrane)
        if df_harmonogram_pracy is not None:
            output_file_pracy = str(EXCEL_DIR / 'harmonogram_pracy.xlsx')
            if safe_save_excel(df_harmonogram_pracy, output_file_pracy, "harmonogram pracy"):
                print(f"[ETAP 2] ✅ Harmonogram pracy: {len(df_harmonogram_pracy)} rekordów")
        
        # Zapisz klientów do pliku Excel (jeśli dane zostały pobrane)
        if df_klienci is not None:
            output_file_klienci = str(EXCEL_DIR / 'klienci.xlsx')
            if safe_save_excel(df_klienci, output_file_klienci, "klienci"):
                print(f"[ETAP 2] ✅ Klienci: {len(df_klienci)} rekordów")
        
        # Zapisz zlecenia do pliku Excel (jeśli dane zostały pobrane)
        if df_zlecenia is not None:
            output_file_zlecenia = str(EXCEL_DIR / 'zlecenia.xlsx')
            if safe_save_excel(df_zlecenia, output_file_zlecenia, "zlecenia"):
                print(f"[ETAP 2] ✅ Zlecenia: {len(df_zlecenia)} rekordów")
        
        print("[ETAP 2] ✅ Zapisywanie plików Excel zakończone")
        print("[ETAP 2] ✅ Odświeżanie zleceń zakończone pomyślnie!")

        # Wyświetl podsumowanie
        if df_zlecenia is not None:
            print(f"\n📊 Podsumowanie: przetworzono {len(df_zlecenia)} zleceń")

    except pyodbc.Error as e:
        print(f"[ETAP 2] ❌ BŁĄD połączenia z bazą danych: {e}")
    except Exception as e:
        import traceback
        print(f"[ETAP 2] ❌ BŁĄD: Wystąpił błąd: {e}")
        traceback.print_exc()
    finally:
        # WAŻNE: Zawsze zamknij połączenie
        if conn:
            conn.close()
            print("[ETAP 2] 🔒 Połączenie z bazą danych zamknięte")
    
    # ETAP 3: Odśwież PowerBI
    if selected_steps.get("refresh_powerbi", False):
        try:
            print("\n[ETAP 3] Otwieranie PowerBI Desktop...")
            open_pbix_and_wait()
            print("[ETAP 3] ✅ PowerBI Desktop zakończone")
        except Exception as e:
            print(f"[ETAP 3] ❌ Błąd przy otwieraniu PBIX: {e}")
    
    print("\n🎉 Wszystkie wybrane etapy zostały wykonane!")


if __name__ == "__main__":
    main()

    


