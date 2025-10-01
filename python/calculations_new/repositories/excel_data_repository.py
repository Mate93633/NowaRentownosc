"""
Repozytorium dostępu do danych Excel - zastępuje load_all_data() z calculations.py.

Odpowiedzialność:
- Wczytywanie danych z pliku dane_wsadowe.xlsx
- Konwersja typów danych
- Normalizacja macierzy targetów
- Obsługa błędów wczytywania
"""

import pandas as pd
from typing import Optional
from pathlib import Path

from ..models.calculation_data import CalculationData


class ExcelDataRepository:
    """
    Repozytorium dostępu do danych Excel.
    
    Zastępuje funkcję load_all_data() z calculations.py,
    ale w architekturze obiektowej z lepszą obsługą błędów.
    """
    
    def __init__(self, excel_file_path: str = '../excel/dane_wsadowe.xlsx'):
        self.excel_file_path = excel_file_path
    
    def load_all_data(self, df_klienci: Optional[pd.DataFrame] = None, 
                     df_harmonogram_pracy: Optional[pd.DataFrame] = None, 
                     df_harmonogram_N: Optional[pd.DataFrame] = None) -> CalculationData:
        """
        Wczytuje wszystkie dane z pliku dane_wsadowe.xlsx JEDNORAZOWO.
        
        IDENTYCZNA funkcjonalność jak load_all_data() z calculations.py.
        
        Args:
            df_klienci: DataFrame z danymi klientów (opcjonalny)
            df_harmonogram_pracy: DataFrame z harmonogramem pracy (opcjonalny)  
            df_harmonogram_N: DataFrame z harmonogramem nieobecności (opcjonalny)
            
        Returns:
            CalculationData: Struktura z wszystkimi wczytanymi danymi
        """
        print("OPTYMALIZACJA: Wczytywanie wszystkich danych JEDNORAZOWO z dane_wsadowe.xlsx...")
        
        data = CalculationData()
        
        try:
            excel_file = pd.ExcelFile(self.excel_file_path)
            print(f"📊 Dostępne arkusze: {excel_file.sheet_names}")
            
            # Wczytaj wszystkie arkusze za jednym razem
            all_sheets = {}
            for sheet_name in excel_file.sheet_names:
                try:
                    all_sheets[sheet_name] = excel_file.parse(sheet_name, header=0)
                    print(f"OK Wczytano arkusz '{sheet_name}': {len(all_sheets[sheet_name])} rekordów")
                except Exception as e:
                    print(f"UWAGA: Nie udało się wczytać arkusza '{sheet_name}': {e}")
            
            # Przypisz dane do struktury (IDENTYCZNIE jak w oryginalnym kodzie)
            self._load_slownik_zlecen(data, all_sheets)
            self._load_spalanie(data, all_sheets)
            self._load_ceny_on(data, all_sheets)
            self._load_ceny_adblue(data, all_sheets)
            self._load_stale_relacje(data, all_sheets)
            self._load_slownik(data, all_sheets)
            self._load_systemy(data, all_sheets)
            self._load_leasing(data, all_sheets)
            self._load_spedycja(data, all_sheets)
            self._load_pojazdy(data, all_sheets)
            self._load_liderzy(data, all_sheets)
            self._load_regiony(data, all_sheets)
            self._load_slownik_arkusz(data, all_sheets)
            self._load_targets(data, all_sheets)
            self._load_przypisanie(data, all_sheets)
            
            # Przypisz przekazane dane z bazy
            if df_klienci is not None:
                data.klienci = df_klienci
                print(f"OK Przypisano KLIENCI z bazy: {len(df_klienci)} rekordów")
            
            if df_harmonogram_pracy is not None:
                data.harmonogram_praca = df_harmonogram_pracy
                print(f"OK Przypisano HARMONOGRAM_PRACA z bazy: {len(df_harmonogram_pracy)} rekordów")
            
            if df_harmonogram_N is not None:
                data.harmonogram_n = df_harmonogram_N
                print(f"OK Przypisano HARMONOGRAM_N z bazy: {len(df_harmonogram_N)} rekordów")
            
            print("✅ OPTYMALIZACJA: Wszystkie dane wczytane pomyślnie!")
            return data
            
        except Exception as e:
            print(f"❌ BŁĄD podczas wczytywania danych: {e}")
            # Zwróć pustą strukturę w przypadku błędu
            return CalculationData()
    
    def _load_slownik_zlecen(self, data: CalculationData, all_sheets: dict):
        """Wczytuje SLOWNIK_ZLECEN - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.slownik_zlecen = all_sheets.get('SLOWNIK_ZLECEN', pd.DataFrame())
            print(f"OK SLOWNIK_ZLECEN: {len(data.slownik_zlecen)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania SLOWNIK_ZLECEN: {e}")
            data.slownik_zlecen = pd.DataFrame()
    
    def _load_spalanie(self, data: CalculationData, all_sheets: dict):
        """Wczytuje SPALANIE z konwersją typów - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.spalanie = all_sheets.get('SPALANIE', pd.DataFrame())
            if not data.spalanie.empty:
                data.spalanie['SPALANIE'] = pd.to_numeric(data.spalanie['SPALANIE'], errors='coerce')
                data.spalanie['KM'] = pd.to_numeric(data.spalanie['KM'], errors='coerce')
                data.spalanie['LITRY'] = pd.to_numeric(data.spalanie['LITRY'], errors='coerce')
            print(f"OK SPALANIE: {len(data.spalanie)} rekordów, kolumny: {list(data.spalanie.columns) if not data.spalanie.empty else 'BRAK'}")
        except Exception as e:
            print(f"BLAD przypisywania SPALANIE: {e}")
            data.spalanie = pd.DataFrame()
    
    def _load_ceny_on(self, data: CalculationData, all_sheets: dict):
        """Wczytuje CENY_ON z konwersją typów - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.ceny_on = all_sheets.get('CENY_ON', pd.DataFrame())
            if not data.ceny_on.empty:
                data.ceny_on['CENA'] = pd.to_numeric(data.ceny_on['CENA'], errors='coerce')
            print(f"OK CENY_ON: {len(data.ceny_on)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania CENY_ON: {e}")
            data.ceny_on = pd.DataFrame()
    
    def _load_ceny_adblue(self, data: CalculationData, all_sheets: dict):
        """Wczytuje CENY_ADBLUE z konwersją typów - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.ceny_adblue = all_sheets.get('CENY_ADBLUE', pd.DataFrame())
            if not data.ceny_adblue.empty:
                data.ceny_adblue['CENA'] = pd.to_numeric(data.ceny_adblue['CENA'], errors='coerce')
            print(f"OK CENY_ADBLUE: {len(data.ceny_adblue)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania CENY_ADBLUE: {e}")
            data.ceny_adblue = pd.DataFrame()
    
    def _load_stale_relacje(self, data: CalculationData, all_sheets: dict):
        """Wczytuje STALE_RELACJE - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.stale_relacje = all_sheets.get('STALE_RELACJE', pd.DataFrame())
            print(f"OK STALE_RELACJE: {len(data.stale_relacje)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania STALE_RELACJE: {e}")
            data.stale_relacje = pd.DataFrame()
    
    def _load_slownik(self, data: CalculationData, all_sheets: dict):
        """Wczytuje SLOWNIK - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.slownik = all_sheets.get('SLOWNIK', pd.DataFrame())
            print(f"OK SLOWNIK: {len(data.slownik)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania SLOWNIK: {e}")
            data.slownik = pd.DataFrame()
    
    def _load_systemy(self, data: CalculationData, all_sheets: dict):
        """Wczytuje SYSTEMY - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.systemy = all_sheets.get('SYSTEMY', pd.DataFrame())
            print(f"OK SYSTEMY: {len(data.systemy)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania SYSTEMY: {e}")
            data.systemy = pd.DataFrame()
    
    def _load_leasing(self, data: CalculationData, all_sheets: dict):
        """Wczytuje LEASING - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.leasing = all_sheets.get('LEASING', pd.DataFrame())
            print(f"OK LEASING: {len(data.leasing)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania LEASING: {e}")
            data.leasing = pd.DataFrame()
    
    def _load_spedycja(self, data: CalculationData, all_sheets: dict):
        """Wczytuje SPEDYCJA - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.spedycja = all_sheets.get('SPEDYCJA', pd.DataFrame())
            print(f"OK SPEDYCJA: {len(data.spedycja)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania SPEDYCJA: {e}")
            data.spedycja = pd.DataFrame()
    
    def _load_pojazdy(self, data: CalculationData, all_sheets: dict):
        """Wczytuje POJAZDY - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.pojazdy = all_sheets.get('POJAZDY', pd.DataFrame())
            print(f"OK POJAZDY: {len(data.pojazdy)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania POJAZDY: {e}")
            data.pojazdy = pd.DataFrame()
    
    def _load_liderzy(self, data: CalculationData, all_sheets: dict):
        """Wczytuje LIDERZY - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.liderzy = all_sheets.get('LIDERZY', pd.DataFrame())
            print(f"OK LIDERZY: {len(data.liderzy)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania LIDERZY: {e}")
            data.liderzy = pd.DataFrame()
    
    def _load_regiony(self, data: CalculationData, all_sheets: dict):
        """Wczytuje REGIONY - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.regiony = all_sheets.get('REGIONY', pd.DataFrame())
            print(f"OK REGIONY: {len(data.regiony)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania REGIONY: {e}")
            data.regiony = pd.DataFrame()
    
    def _load_slownik_arkusz(self, data: CalculationData, all_sheets: dict):
        """Wczytuje SLOWNIK_ARKUSZ - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.slownik_arkusz = all_sheets.get('SLOWNIK_ARKUSZ', pd.DataFrame())
            print(f"OK SLOWNIK_ARKUSZ: {len(data.slownik_arkusz)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania SLOWNIK_ARKUSZ: {e}")
            data.slownik_arkusz = pd.DataFrame()
    
    def _load_targets(self, data: CalculationData, all_sheets: dict):
        """Wczytuje macierze targetów - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            # TARGET_G_W
            raw_target_g_w = all_sheets.get('Target_G_W', pd.DataFrame())
            data.target_g_w = self._normalize_target_matrix(raw_target_g_w)
            print(f"OK TARGET_G_W: {data.target_g_w.shape if not data.target_g_w.empty else 'BRAK'}")
            
            # TARGET_K  
            raw_target_k = all_sheets.get('Target_K', pd.DataFrame())
            data.target_k = self._normalize_target_matrix(raw_target_k)
            print(f"OK TARGET_K: {data.target_k.shape if not data.target_k.empty else 'BRAK'}")
            
        except Exception as e:
            print(f"BLAD przypisywania TARGET: {e}")
            data.target_g_w = pd.DataFrame()
            data.target_k = pd.DataFrame()
    
    def _load_przypisanie(self, data: CalculationData, all_sheets: dict):
        """Wczytuje PRZYPISANIE - IDENTYCZNIE jak w oryginalnym kodzie."""
        try:
            data.przypisanie = all_sheets.get('PRZYPISANIE', pd.DataFrame())
            print(f"OK PRZYPISANIE: {len(data.przypisanie)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania PRZYPISANIE: {e}")
            data.przypisanie = pd.DataFrame()
    
    def _normalize_target_matrix(self, raw_df: pd.DataFrame) -> pd.DataFrame:
        """
        Normalizuje arkusze Target_* do postaci macierzy.
        
        IDENTYCZNA funkcja jak _normalize_target_matrix z calculations.py.
        """
        if raw_df is None or len(raw_df) == 0:
            return pd.DataFrame()
        df = raw_df.copy()
        # Pierwsza kolumna bywa widoczna jako 'Unnamed: 0' – traktujemy ją jako 'załadunek'
        first_col = df.columns[0]
        df = df.rename(columns={first_col: 'załadunek'})
        # Usuń techniczną kolumnę nagłówkową 'rozładunek' jeśli występuje
        if 'rozładunek' in df.columns:
            df = df.drop(columns=['rozładunek'])
        # Usuń wiersz, w którym w pierwszej kolumnie widnieje napis 'załadunek' (to wiersz-nagłówek z pliku)
        df = df[df['załadunek'].astype(str).str.strip().str.lower() != 'załadunek']
        # Usuń wiersze puste
        df = df[df['załadunek'].notna()]
        # Oczyść nazwy
        df['załadunek'] = df['załadunek'].astype(str).str.strip()
        df.columns = [c if c == 'załadunek' else str(c).strip() for c in df.columns]
        # Ustaw indeks i skonwertuj wartości na liczbowe
        df = df.set_index('załadunek')
        for c in df.columns:
            df[c] = pd.to_numeric(df[c], errors='coerce')
        return df
