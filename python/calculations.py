import pandas as pd

# Globalne słowniki danych - wczytywane raz na początku
SLOWNIK_ZLECEN = None
SPALANIE = None
CENY_ON = None
CENY_ADBLUE = None
STALE_RELACJE = None
SLOWNIK = None
SYSTEMY = None
LEASING = None
KLIENCI = None
SPEDYCJA = None
POJAZDY = None
LIDERZY = None
REGIONY = None
SLOWNIK_ARKUSZ = None
# Tabela: ROK-TYDZIEN -> Współczynnik podwójnej obsady (wyliczana w calculate_wspolczynnik_podwojnej_obsady)
WSPOLCZYNNIK_PODWOJNEJ_OBSADY = None
# Macierze targetów (wiersz = Region załadunek, kolumna = Region rozładunek)
TARGET_G_W = None
TARGET_K = None
PRZYPISANIE = None
HARMONOGRAM_PRACA = None
HARMONOGRAM_N = None

def _normalize_target_matrix(raw_df: pd.DataFrame) -> pd.DataFrame:
    """Normalizuje arkusze Target_* do postaci macierzy
    index = 'załadunek' (Region załadunek), kolumny = Region rozładunek, wartości liczbowe.
    Zostawia tylko kolumny z kierunkami rozładunku, usuwa kolumnę 'rozładunek' oraz wiersz nagłówkowy 'załadunek'.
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

def load_all_data(df_klienci=None, df_harmonogram_pracy=None, df_harmonogram_N=None):
    """ZOPTYMALIZOWANA: Wczytuje wszystkie dane z pliku dane_wsadowe.xlsx JEDNORAZOWO
    
    Args:
        df_klienci: DataFrame z danymi klientów (opcjonalny, jeśli None to wczytuje z pliku)
    """
    global SLOWNIK_ZLECEN, SPALANIE, CENY_ON, CENY_ADBLUE, STALE_RELACJE, SLOWNIK, SYSTEMY, LEASING, KLIENCI, SPEDYCJA, POJAZDY, LIDERZY, REGIONY, SLOWNIK_ARKUSZ, TARGET_G_W, TARGET_K, PRZYPISANIE, HARMONOGRAM_PRACA, HARMONOGRAM_N
    
    print("OPTYMALIZACJA: Wczytywanie wszystkich danych JEDNORAZOWO z dane_wsadowe.xlsx...")
    
    try:
        
        excel_file = pd.ExcelFile('../excel/dane_wsadowe.xlsx')
        print(f"📊 Dostępne arkusze: {excel_file.sheet_names}")
        
        # Wczytaj wszystkie arkusze za jednym razem
        all_sheets = {}
        for sheet_name in excel_file.sheet_names:
            try:
                all_sheets[sheet_name] = excel_file.parse(sheet_name, header=0)
                print(f"OK Wczytano arkusz '{sheet_name}': {len(all_sheets[sheet_name])} rekordów")
            except Exception as e:
                print(f"UWAGA: Nie udało się wczytać arkusza '{sheet_name}': {e}")
        
        # Przypisz dane do globalnych zmiennych
        try:
            SLOWNIK_ZLECEN = all_sheets.get('SLOWNIK_ZLECEN', pd.DataFrame())
            print(f"OK SLOWNIK_ZLECEN: {len(SLOWNIK_ZLECEN)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania SLOWNIK_ZLECEN: {e}")
            SLOWNIK_ZLECEN = pd.DataFrame()
        
        try:
            # SPALANIE - z konwersją typów
            SPALANIE = all_sheets.get('SPALANIE', pd.DataFrame())
            if not SPALANIE.empty:
                SPALANIE['SPALANIE'] = pd.to_numeric(SPALANIE['SPALANIE'], errors='coerce')
                SPALANIE['KM'] = pd.to_numeric(SPALANIE['KM'], errors='coerce')
                SPALANIE['LITRY'] = pd.to_numeric(SPALANIE['LITRY'], errors='coerce')
            print(f"OK SPALANIE: {len(SPALANIE)} rekordów, kolumny: {list(SPALANIE.columns) if not SPALANIE.empty else 'BRAK'}")
        except Exception as e:
            print(f"BLAD przypisywania SPALANIE: {e}")
            SPALANIE = pd.DataFrame()
        
        try:
            # CENY_ON - z konwersją typów
            CENY_ON = all_sheets.get('CENY_ON', pd.DataFrame())
            if not CENY_ON.empty:
                CENY_ON['Średnia cena'] = pd.to_numeric(CENY_ON['Średnia cena'], errors='coerce')
                CENY_ON['Wartość'] = pd.to_numeric(CENY_ON['Wartość'], errors='coerce')
                CENY_ON['Litry'] = pd.to_numeric(CENY_ON['Litry'], errors='coerce')
            print(f"OK CENY_ON: {len(CENY_ON)} rekordów, kolumny: {list(CENY_ON.columns) if not CENY_ON.empty else 'BRAK'}")
        except Exception as e:
            print(f"BLAD przypisywania CENY_ON: {e}")
            CENY_ON = pd.DataFrame()
        
        try:
            CENY_ADBLUE = all_sheets.get('CENY_ADBLUE', pd.DataFrame())
            print(f"OK CENY_ADBLUE: {len(CENY_ADBLUE)} rekordów")
        except Exception as e:
            print(f"BLAD przypisywania CENY_ADBLUE: {e}")
            CENY_ADBLUE = pd.DataFrame()
        
        try:
            # STALE_RELACJE - sprawdź różne możliwe nazwy arkuszy
            STALE_RELACJE = None
            for sheet_name in ['STALE_RELACJE', 'Stałe_relacje', 'Stale_relacje', 'STALE RELACJE']:
                if sheet_name in all_sheets:
                    STALE_RELACJE = all_sheets[sheet_name]
                    print(f"OK STALE_RELACJE: {len(STALE_RELACJE)} rekordów (arkusz: {sheet_name})")
                    break
            if STALE_RELACJE is None:
                STALE_RELACJE = pd.DataFrame()
                print("UWAGA: Nie znaleziono arkusza STALE_RELACJE")
        except Exception as e:
            print(f"BLAD przypisywania STALE_RELACJE: {e}")
            STALE_RELACJE = pd.DataFrame()
        
        try:
            # SŁOWNIK - sprawdź różne możliwe nazwy arkuszy
            SLOWNIK = None
            for sheet_name in ['SŁOWNIK', 'SLOWNIK', 'Słownik', 'Slownik']:
                if sheet_name in all_sheets:
                    SLOWNIK = all_sheets[sheet_name]
                    print(f"OK SŁOWNIK: {len(SLOWNIK)} rekordów (arkusz: {sheet_name})")
                    break
            if SLOWNIK is None:
                SLOWNIK = pd.DataFrame()
                print("UWAGA: Nie znaleziono arkusza SŁOWNIK")
        except Exception as e:
            print(f"BLAD przypisywania SŁOWNIK: {e}")
            SLOWNIK = pd.DataFrame()
        
        try:
            SYSTEMY = all_sheets.get('SYSTEMY', pd.DataFrame())
            print(f"✅ SYSTEMY: {len(SYSTEMY)} rekordów")
        except Exception as e:
            print(f"❌ Błąd przypisywania SYSTEMY: {e}")
            SYSTEMY = pd.DataFrame()
        
        try:
            LEASING = all_sheets.get('LEASING', pd.DataFrame())
            print(f"✅ LEASING: {len(LEASING)} rekordów")
        except Exception as e:
            print(f"❌ Błąd przypisywania LEASING: {e}")
            LEASING = pd.DataFrame()
        
        try:
            SPEDYCJA = all_sheets.get('SPEDYCJA', pd.DataFrame())
            print(f"✅ SPEDYCJA: {len(SPEDYCJA)} rekordów")
        except Exception as e:
            print(f"❌ Błąd przypisywania SPEDYCJA: {e}")
            SPEDYCJA = pd.DataFrame()
        
        try:
            POJAZDY = all_sheets.get('POJAZDY', pd.DataFrame())
            print(f"✅ POJAZDY: {len(POJAZDY)} rekordów")
        except Exception as e:
            print(f"❌ Błąd przypisywania POJAZDY: {e}")
            POJAZDY = pd.DataFrame()
        
        try:
            LIDERZY = all_sheets.get('LIDERZY', pd.DataFrame())
            # Normalizacja kolumn: arkusz LIDERZY ma dane w kolumnach A..C jako
            # TYDZIEŃ, SPEDYTOR, LIDER_ (lub LIDER). Wymuś właściwe nagłówki.
            if LIDERZY is not None and not LIDERZY.empty:
                original_cols = list(LIDERZY.columns)
                if len(original_cols) >= 3:
                    rename_map = {
                        original_cols[0]: 'TYDZIEŃ',
                        original_cols[1]: 'SPEDYTOR',
                        original_cols[2]: 'LIDER'
                    }
                    # Zamień LIDER_ na LIDER, jeśli występuje
                    LIDERZY = LIDERZY.rename(columns=rename_map)
                    if 'LIDER_' in LIDERZY.columns and 'LIDER' not in LIDERZY.columns:
                        LIDERZY = LIDERZY.rename(columns={'LIDER_': 'LIDER'})
                    # Oczyść wartości tekstowe
                    for c in ['TYDZIEŃ', 'SPEDYTOR', 'LIDER']:
                        if c in LIDERZY.columns:
                            LIDERZY[c] = LIDERZY[c].astype(str).str.strip()
            print(f"✅ LIDERZY: {len(LIDERZY)} rekordów")
        except Exception as e:
            print(f"❌ Błąd przypisywania LIDERZY: {e}")
            LIDERZY = pd.DataFrame()
        
        try:
            REGIONY = all_sheets.get('REGIONY', pd.DataFrame())
            print(f"✅ REGIONY: {len(REGIONY)} rekordów")
        except Exception as e:
            print(f"❌ Błąd przypisywania REGIONY: {e}")
            REGIONY = pd.DataFrame()
        
        try:
            # SLOWNIK_ARKUSZ - może być pod nazwą 'Słownik'
            SLOWNIK_ARKUSZ = all_sheets.get('Słownik', all_sheets.get('SLOWNIK_ARKUSZ', pd.DataFrame()))
            print(f"✅ SLOWNIK_ARKUSZ: {len(SLOWNIK_ARKUSZ)} rekordów")
        except Exception as e:
            print(f"❌ Błąd przypisywania SLOWNIK_ARKUSZ: {e}")
            SLOWNIK_ARKUSZ = pd.DataFrame()

        # Targety jako macierze
        try:
            TARGET_G_W = _normalize_target_matrix(all_sheets.get('Target_G_W', pd.DataFrame()))
            print(f"✅ Target_G_W: {TARGET_G_W.shape if TARGET_G_W is not None else (0,0)}")
        except Exception as e:
            print(f"❌ Błąd wczytywania Target_G_W: {e}")
            TARGET_G_W = pd.DataFrame()
        try:
            TARGET_K = _normalize_target_matrix(all_sheets.get('Target_K', pd.DataFrame()))
            print(f"✅ Target_K: {TARGET_K.shape if TARGET_K is not None else (0,0)}")
        except Exception as e:
            print(f"❌ Błąd wczytywania Target_K: {e}")
            TARGET_K = pd.DataFrame()
        try:
            # Arkusz PRZYPISANIE: kolumny A..D (POJAZD, SPEDYTOR, LIDER, ROK-TYDZIEŃ)
            PRZYPISANIE = all_sheets.get('PRZYPISANIE', pd.DataFrame())
            if not PRZYPISANIE.empty:
                cols = list(PRZYPISANIE.columns)
                if len(cols) >= 4:
                    PRZYPISANIE = PRZYPISANIE.rename(columns={
                        cols[0]: 'POJAZD',
                        cols[1]: 'SPEDYTOR',
                        cols[2]: 'LIDER',
                        cols[3]: 'ROK-TYDZIEŃ',
                    })
                    for c in ['POJAZD','SPEDYTOR','LIDER','ROK-TYDZIEŃ']:
                        if c in PRZYPISANIE.columns:
                            PRZYPISANIE[c] = PRZYPISANIE[c].astype(str).str.strip()
            print(f"✅ PRZYPISANIE: {len(PRZYPISANIE)} rekordów")
        except Exception as e:
            print(f"❌ Błąd wczytywania PRZYPISANIE: {e}")
            PRZYPISANIE = pd.DataFrame()
            
        print("🎉 OPTYMALIZACJA: Wszystkie arkusze wczytane jednorazowo!")
        
    except Exception as e:
        print(f"❌ Błąd głównego wczytywania pliku Excel: {e}")
        # Fallback do pustych DataFrames
        SLOWNIK_ZLECEN = SPALANIE = CENY_ON = CENY_ADBLUE = STALE_RELACJE = pd.DataFrame()
        SLOWNIK = SYSTEMY = LEASING = SPEDYCJA = POJAZDY = LIDERZY = REGIONY = SLOWNIK_ARKUSZ = pd.DataFrame()
    
    # Obsługa klientów - niezależnie od głównego pliku Excel
    if df_klienci is not None:
        KLIENCI = df_klienci.copy()
        print(f"✅ KLIENCI: {len(KLIENCI)} rekordów (z bazy danych)")
    else:
        try:
            # Wczytaj KLIENCI z pliku klienci.xlsx (fallback)
            KLIENCI = pd.read_excel('../excel/klienci.xlsx')
            print(f"✅ KLIENCI: {len(KLIENCI)} rekordów (z pliku)")
        except Exception as e:
            print(f"❌ Błąd wczytywania KLIENCI: {e}")
            KLIENCI = pd.DataFrame()

    # Harmonogram pracy – dostarczany z SQL przez warstwę wyżej
    if df_harmonogram_pracy is not None:
        HARMONOGRAM_PRACA = df_harmonogram_pracy.copy()
        print(f"✅ HARMONOGRAM_PRACA: {len(HARMONOGRAM_PRACA)} rekordów (z bazy danych)")
    else:
        if HARMONOGRAM_PRACA is None:
            HARMONOGRAM_PRACA = pd.DataFrame()
    # Harmonogram N – dostarczany z SQL przez warstwę wyżej
    if df_harmonogram_N is not None:
        HARMONOGRAM_N = df_harmonogram_N.copy()
        print(f"✅ HARMONOGRAM_N: {len(HARMONOGRAM_N)} rekordów (z bazy danych)")
    else:
        if HARMONOGRAM_N is None:
            HARMONOGRAM_N = pd.DataFrame()
    
    print("🎉 Wczytywanie danych zakończone!")
    print()
    
    # Sprawdź czy wszystkie dane zostały wczytane poprawnie
    loaded_vars = [
        ('CENY_ON', CENY_ON),
        ('SPALANIE', SPALANIE), 
        ('SLOWNIK_ZLECEN', SLOWNIK_ZLECEN),
        ('CENY_ADBLUE', CENY_ADBLUE),
        ('LEASING', LEASING),
        ('SYSTEMY', SYSTEMY)
    ]
    
    print("Sprawdzenie poprawności wczytania danych:")
    for name, var in loaded_vars:
        if var is not None and len(var) > 0:
            print(f"✅ {name}: {len(var)} rekordów")
        else:
            print(f"⚠️  {name}: Brak danych lub błąd wczytywania")
    print()

def calculate_fracht_koncowy(df):
    """Oblicza kolumnę FRACHT KONCOWY (wektoryzacja, 1:1 z logiką apply)."""
    print("Obliczanie kolumny FRACHT KONCOWY (wektoryzacja)...")
    if SLOWNIK_ZLECEN is not None and len(SLOWNIK_ZLECEN) > 0:
        slownik_clean = SLOWNIK_ZLECEN[SLOWNIK_ZLECEN['FRACHT'].notna()].copy()
        # deduplikacja po ZLECENIE, aby mapowało deterministycznie
        if 'ZLECENIE' in slownik_clean.columns:
            slownik_clean = slownik_clean.drop_duplicates(subset=['ZLECENIE'])
            map_fracht = slownik_clean.set_index('ZLECENIE')['FRACHT']
            mapped = df['Nr pełny'].map(map_fracht)
            out = df['FRACHT'].copy()
            cond = mapped.notna() & (pd.to_numeric(mapped, errors='coerce') >= 0)
            out.loc[cond] = mapped.loc[cond]
            df['FRACHT KONCOWY'] = out
            updated_count = (df['FRACHT KONCOWY'] != df['FRACHT']).sum()
            print(f"Zaktualizowano {int(updated_count)} rekordów wartościami ze słownika")
        else:
            df['FRACHT KONCOWY'] = df['FRACHT']
    else:
        print("Brak danych słownika - używam oryginalnych wartości FRACHT")
        df['FRACHT KONCOWY'] = df['FRACHT']
    print(f"Dodano kolumnę FRACHT KONCOWY z {len(df)} rekordami")
    return df

def calculate_spalanie_auto(df):
    """Oblicza kolumnę SPALANIE AUTO (wektoryzacja, 1:1 z logiką apply)."""
    print("Obliczanie kolumny SPALANIE AUTO (wektoryzacja)...")
    import numpy as np
    global SPALANIE
    spalanie_df = SPALANIE
    if spalanie_df is None or len(spalanie_df) == 0:
        print("UWAGA: SPALANIE jest puste - sprawdź czy load_all_data() zostało wywołane")
        df['SPALANIE AUTO'] = 0
        return df
    
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    rok_tydz = df['ROK-TYDZIEN'].astype(str)
    poj = df['POJAZD'].astype(str)

    # Flota własna: dokładne dopasowanie (ROK-TYDZIEN, Pojazd) -> SPALANIE
    sf = spalanie_df.copy()
    sf = sf.drop_duplicates(subset=['ROK-TYDZIEN', 'Pojazd'])
    map_fw = sf.set_index(['ROK-TYDZIEN', 'Pojazd'])['SPALANIE']
    fw_val = pd.Series(map_fw.get, name=None)
    fw_mapped = list(map(lambda a,b: map_fw.get((a,b), np.nan), rok_tydz, poj))
    fw_mapped = pd.to_numeric(pd.Series(fw_mapped), errors='coerce')
    fw_result = fw_mapped.fillna(26.0)

    # Nie flota własna: średnia tygodniowa (litry/km*100), jeśli km>0, inaczej 0; brak tygodnia → średnia globalna
    week_sum = spalanie_df.groupby('ROK-TYDZIEN', as_index=False)[['LITRY','KM']].sum()
    w_map_l = week_sum.set_index('ROK-TYDZIEN')['LITRY']
    w_map_k = week_sum.set_index('ROK-TYDZIEN')['KM']
    w_l = rok_tydz.map(w_map_l)
    w_k = rok_tydz.map(w_map_k)
    week_avg = np.where(pd.notna(w_k) & (w_k > 0), (w_l / w_k) * 100.0, 0.0)

    # Globalna średnia
    total_l = spalanie_df['LITRY'].sum()
    total_k = spalanie_df['KM'].sum()
    global_avg = (total_l / total_k) * 100.0 if total_k > 0 else 0.0

    # Jeśli tygodnia brak (NaN w w_k), użyj global_avg (apply robił fallback tylko przy braku tygodnia, nie przy km==0)
    non_fw_result = np.where(w_k.isna(), global_avg, week_avg)

    df['SPALANIE AUTO'] = np.where(rodzaj.eq('Flota własna'), fw_result, non_fw_result)
    print(f"Dodano kolumnę SPALANIE AUTO z {len(df)} rekordami")
    return df

def calculate_cena_paliwa_auto(df):
    """Oblicza kolumnę CENA PALIWA AUTO (wektoryzacja, 1:1 z logiką apply)."""
    print("Obliczanie kolumny CENA PALIWA AUTO (wektoryzacja)...")
    import numpy as np
    global CENY_ON
    ceny_df = CENY_ON
    if ceny_df is None or len(ceny_df) == 0:
        print("UWAGA: CENY_ON jest puste - sprawdź czy load_all_data() zostało wywołane")
        df['CENA PALIWA AUTO'] = 0
        return df
    
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    rok_tydz = df['ROK-TYDZIEN'].astype(str)
    poj = df['POJAZD'].astype(str)

    # Mapowanie dokładne dla floty własnej: (Rok+nr_tyg|Pojazd) -> Średnia cena
    cz = ceny_df.copy()
    cz = cz.drop_duplicates(subset=['Rok+nr_tyg','Pojazd'])
    cz['__key'] = cz['Rok+nr_tyg'].astype(str) + '|' + cz['Pojazd'].astype(str)
    price_map = cz.set_index('__key')['Średnia cena']
    key = rok_tydz + '|' + poj
    exact = key.map(price_map)

    # Średnia tygodniowa: sum(Wartość)/sum(Litry) per 'Rok+nr_tyg'
    week_sum = ceny_df.groupby('Rok+nr_tyg', as_index=False)[['Wartość','Litry']].sum()
    w_val = week_sum.set_index('Rok+nr_tyg')['Wartość']
    w_lit = week_sum.set_index('Rok+nr_tyg')['Litry']
    week_val = rok_tydz.map(w_val)
    week_lit = rok_tydz.map(w_lit)
    week_avg = np.where(pd.notna(week_lit) & (week_lit > 0), week_val / week_lit, 0.0)
    week_exists = pd.notna(week_lit)

    # Globalna średnia
    g_tot_val = ceny_df['Wartość'].sum()
    g_tot_lit = ceny_df['Litry'].sum()
    global_avg = (g_tot_val / g_tot_lit) if g_tot_lit > 0 else 0.0

    # Flota własna: exact -> week avg (jeśli tydzień istnieje) -> 0
    res_fw = np.where(exact.notna(), pd.to_numeric(exact, errors='coerce'), np.where(week_exists, week_avg, 1.47))
    # Nie flota własna: week avg (jeśli tydzień istnieje) -> global avg
    res_nfw = np.where(week_exists, week_avg, global_avg)
    df['CENA PALIWA AUTO'] = np.where(rodzaj.eq('Flota własna'), res_fw, res_nfw)
    print(f"Dodano kolumnę CENA PALIWA AUTO z {len(df)} rekordami")
    return df

def calculate_paliwo_auto(df):
    """Oblicza kolumnę PALIWO AUTO (wektoryzacja)."""
    print("Obliczanie kolumny PALIWO AUTO (wektoryzacja)...")
    import numpy as np
    global SLOWNIK_ZLECEN
    rodzaj = df.get('Rodzaj pojazdu','').astype(str)
    nr_full = df.get('Nr pełny','').astype(str)
    km_mapa = pd.to_numeric(df.get('Km wg. mapy suma',0), errors='coerce').fillna(0)
    km_zlec = pd.to_numeric(df.get('Km zleceniodawcy',0), errors='coerce').fillna(0)
    spal = pd.to_numeric(df.get('SPALANIE AUTO',0), errors='coerce').fillna(0)
    cena = pd.to_numeric(df.get('CENA PALIWA AUTO',0), errors='coerce').fillna(0)
    if SLOWNIK_ZLECEN is not None and len(SLOWNIK_ZLECEN) > 0:
        sc = SLOWNIK_ZLECEN[SLOWNIK_ZLECEN['km'].notna()].drop_duplicates(subset=['ZLECENIE'])
        km_map = pd.to_numeric(sc.set_index('ZLECENIE')['km'], errors='coerce')
        km_sl = nr_full.map(km_map)
    else:
        km_sl = pd.Series([np.nan]*len(df))
    km = np.where(pd.notna(km_sl) & (km_sl > 0), km_sl, np.where(km_mapa != 0, km_mapa, km_zlec))
    df['PALIWO AUTO'] = np.where(rodzaj.eq('Flota własna'), (km/100.0) * spal * cena, 0.0)
    print(f"Dodano kolumnę PALIWO AUTO z {len(df)} rekordami")
    return df

def calculate_spalanie_zlecenie(df):
    """Oblicza kolumnę SPALANIE ZLECENIE (wektoryzacja)."""
    print("Obliczanie kolumny SPALANIE ZLECENIE (wektoryzacja)...")
    import numpy as np
    global SPALANIE
    spalanie_df = SPALANIE
    if spalanie_df is None or len(spalanie_df) == 0:
        print("UWAGA: SPALANIE jest puste - sprawdź czy load_all_data() zostało wywołane")
        df['SPALANIE ZLECENIE'] = 0
        return df
    
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    rok_tydz = df['ROK-TYDZIEN'].astype(str)

    agg = spalanie_df.groupby('ROK-TYDZIEN', as_index=False)[['LITRY','KM']].sum()
    map_l = agg.set_index('ROK-TYDZIEN')['LITRY']
    map_k = agg.set_index('ROK-TYDZIEN')['KM']
    w_l = rok_tydz.map(map_l)
    w_k = rok_tydz.map(map_k)
    week_exists = w_k.notna()
    week_avg = np.where(week_exists & (w_k > 0), (w_l / w_k) * 100.0, 0.0)

    g_k = spalanie_df['KM'].sum()
    global_avg = (spalanie_df['LITRY'].sum() / g_k) * 100.0 if g_k > 0 else 0.0
    out = np.where(rodzaj.eq('Flota własna'), np.where(week_exists, week_avg, global_avg), 0.0)
    df['SPALANIE ZLECENIE'] = out
    print(f"Dodano kolumnę SPALANIE ZLECENIE z {len(df)} rekordami")
    return df

def calculate_cena_paliwa_zlecenie(df):
    """Oblicza kolumnę CENA PALIWA ZLECENIE (wektoryzacja)."""
    print("Obliczanie kolumny CENA PALIWA ZLECENIE (wektoryzacja)...")
    import numpy as np
    global CENY_ON
    ceny_df = CENY_ON
    if ceny_df is None or len(ceny_df) == 0:
        print("UWAGA: CENY_ON jest puste - sprawdź czy load_all_data() zostało wywołane")
        df['CENA PALIWA ZLECENIE'] = 0
        return df
    
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    rok_tydz = df['ROK-TYDZIEN'].astype(str)
    cz = ceny_df.copy()
    week = cz.groupby('Rok+nr_tyg', as_index=False)[['Wartość','Litry']].sum()
    map_w = week.set_index('Rok+nr_tyg')['Wartość']
    map_l = week.set_index('Rok+nr_tyg')['Litry']
    w_w = rok_tydz.map(map_w)
    w_l = rok_tydz.map(map_l)
    week_exists = w_w.notna()
    week_avg = np.where(week_exists & (w_l > 0), w_w / w_l, 0.0)

    if not cz.empty:
        cz2 = cz.copy()
        cz2['rok'] = cz2['Rok+nr_tyg'].astype(str).str.split('-').str[0].astype(int)
        latest_year = int(cz2['rok'].max()) if not cz2['rok'].isna().all() else None
        if latest_year is not None:
            ly = cz2[cz2['rok'] == latest_year]
            ly_avg = (ly['Wartość'].sum() / ly['Litry'].sum()) if ly['Litry'].sum() > 0 else 0.0
        else:
            ly_avg = 0.0
    else:
        ly_avg = 0.0
    g_avg = (cz['Wartość'].sum() / cz['Litry'].sum()) if cz['Litry'].sum() > 0 else 0.0
    fallback = ly_avg if ly_avg != 0 else g_avg
    out = np.where(rodzaj.eq('Flota własna'), np.where(week_exists, week_avg, fallback), 1.47)
    df['CENA PALIWA ZLECENIE'] = out
    print(f"Dodano kolumnę CENA PALIWA ZLECENIE z {len(df)} rekordami")
    return df

def calculate_paliwo_zlecenie(df):
    """Oblicza kolumnę PALIWO ZLECENIE (wektoryzacja)."""
    print("Obliczanie kolumny PALIWO ZLECENIE (wektoryzacja)...")
    import numpy as np
    global SLOWNIK_ZLECEN
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    nr_full = df['Nr pełny'].astype(str)
    km_mapa = pd.to_numeric(df['Km wg. mapy suma'], errors='coerce').fillna(0)
    km_zlec = pd.to_numeric(df['Km zleceniodawcy'], errors='coerce').fillna(0)
    spal = pd.to_numeric(df['SPALANIE ZLECENIE'], errors='coerce').fillna(0)
    cena = pd.to_numeric(df['CENA PALIWA AUTO'], errors='coerce').fillna(0)
    if SLOWNIK_ZLECEN is not None and len(SLOWNIK_ZLECEN) > 0:
        sc = SLOWNIK_ZLECEN[SLOWNIK_ZLECEN['km'].notna()].copy()
        sc = sc.drop_duplicates(subset=['ZLECENIE'])
        km_map = sc.set_index('ZLECENIE')['km']
        km_sl = nr_full.map(km_map)
    else:
        km_sl = pd.Series(index=df.index, dtype=float)
    km = np.where(pd.notna(km_sl) & (pd.to_numeric(km_sl, errors='coerce') > 0), pd.to_numeric(km_sl, errors='coerce'), np.where(km_mapa != 0, km_mapa, km_zlec))
    df['PALIWO ZLECENIE'] = np.where(rodzaj.eq('Flota własna'), (spal/100.0) * km * cena, 0.0)
    print(f"Dodano kolumnę PALIWO ZLECENIE z {len(df)} rekordami")
    return df

def calculate_adblue_cena(df):
    """Oblicza kolumnę ADBLUE CENA (wektoryzacja)."""
    print("Obliczanie kolumny ADBLUE CENA (wektoryzacja)...")
    import numpy as np
    global CENY_ADBLUE
    adblue_df = CENY_ADBLUE
    if adblue_df is None or len(adblue_df) == 0:
        print("Brak danych CENY_ADBLUE")
        df['ADBLUE CENA'] = 0
        return df
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    rok_tydz = df['ROK-TYDZIEN'].astype(str)
    week = adblue_df.groupby('ROK-TYDZIEN', as_index=False)[['Wartość','Litry']].sum()
    map_w = week.set_index('ROK-TYDZIEN')['Wartość']
    map_l = week.set_index('ROK-TYDZIEN')['Litry']
    w_w = rok_tydz.map(map_w)
    w_l = rok_tydz.map(map_l)
    week_exists = w_l.notna()
    week_avg = np.where(week_exists & (w_l > 0), w_w / w_l, 0.0)
    g_avg = (adblue_df['Wartość'].sum() / adblue_df['Litry'].sum()) if adblue_df['Litry'].sum() > 0 else 0.0
    df['ADBLUE CENA'] = np.where(rodzaj.eq('Flota własna'), np.where(week_exists, week_avg, g_avg), 0.0)
    print(f"Dodano kolumnę ADBLUE CENA z {len(df)} rekordami")
    return df

def calculate_adblue(df):
    """Oblicza kolumnę ADBLUE (wektoryzacja)."""
    print("Obliczanie kolumny ADBLUE (wektoryzacja)...")
    import numpy as np
    global SLOWNIK_ZLECEN
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    nr_full = df['Nr pełny'].astype(str)
    km_mapa = pd.to_numeric(df['Km wg. mapy suma'], errors='coerce').fillna(0)
    km_zlec = pd.to_numeric(df['Km zleceniodawcy'], errors='coerce').fillna(0)
    cena = pd.to_numeric(df['ADBLUE CENA'], errors='coerce').fillna(0)
    if SLOWNIK_ZLECEN is not None and len(SLOWNIK_ZLECEN) > 0:
        sc = SLOWNIK_ZLECEN[SLOWNIK_ZLECEN['km'].notna()].copy()
        sc = sc.drop_duplicates(subset=['ZLECENIE'])
        km_map = sc.set_index('ZLECENIE')['km']
        km_sl = nr_full.map(km_map)
    else:
        km_sl = pd.Series(index=df.index, dtype=float)
    km = np.where(pd.notna(km_sl) & (pd.to_numeric(km_sl, errors='coerce') > 0), pd.to_numeric(km_sl, errors='coerce'), np.where(km_mapa != 0, km_mapa, km_zlec))
    df['ADBLUE'] = np.where(rodzaj.eq('Flota własna'), (1.65/100.0) * km * cena, 0.0)
    print(f"Dodano kolumnę ADBLUE z {len(df)} rekordami")
    return df

def calculate_myto(df):
    """Oblicza kolumnę MYTO (wektoryzacja)."""
    print("Obliczanie kolumny MYTO (wektoryzacja)...")
    import numpy as np
    global SLOWNIK_ZLECEN
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    km_rzecz = df.get('KM rzeczywiste', pd.Series(["" for _ in range(len(df))])).astype(str)
    km_mapa = pd.to_numeric(df.get('Km wg. mapy suma', 0), errors='coerce').fillna(0)
    km_zlec = pd.to_numeric(df.get('Km zleceniodawcy', 0), errors='coerce').fillna(0)
    myto_eur = pd.to_numeric(df.get('Myto na trasie EUR', 0), errors='coerce')
    nr_full = df.get('Nr pełny', pd.Series(["" for _ in range(len(df))])).astype(str)

    if SLOWNIK_ZLECEN is not None and not SLOWNIK_ZLECEN.empty:
        myto_map = (
            SLOWNIK_ZLECEN[['ZLECENIE', 'myto']]
            .drop_duplicates(subset=['ZLECENIE'])
            .set_index('ZLECENIE')['myto']
        )
        km_map = (
            SLOWNIK_ZLECEN[['ZLECENIE', 'km']]
            .drop_duplicates(subset=['ZLECENIE'])
            .set_index('ZLECENIE')['km']
        )
        myto_sl = nr_full.map(myto_map)
        km_sl = pd.to_numeric(nr_full.map(km_map), errors='coerce')
    else:
        myto_sl = pd.Series(index=df.index, dtype=float)
        km_sl = pd.Series(index=df.index, dtype=float)

    is_flota = rodzaj.eq('Flota własna')
    is_tunel = km_rzecz.eq('TUNEL')
    eur_valid = myto_eur.notna() & (myto_eur != 0)
    myto_sl_valid = myto_sl.notna()  # zgodnie z oryginałem: wystarczy, że niepuste (0 dozwolone)

    # KM źródłowe: słownik km -> km_mapa jeśli !=0 -> km_zlec
    km_base = np.where(pd.notna(km_sl), km_sl, np.where(km_mapa != 0, km_mapa, km_zlec))

    # Priorytety wyboru wartości, tylko dla floty własnej
    out = np.where(is_flota & is_tunel, km_mapa * 0.3,
          np.where(is_flota & myto_sl_valid, pd.to_numeric(myto_sl, errors='coerce').fillna(0),
          np.where(is_flota & eur_valid, myto_eur,
          np.where(is_flota, km_base * 0.27, 0.0))))

    df['MYTO'] = out
    print(f"Dodano kolumnę MYTO z {len(df)} rekordami")
    return df

def calculate_obsada(df):
    """Oblicza kolumnę OBSADA (wektoryzacja)."""
    print("Obliczanie kolumny OBSADA (wektoryzacja)...")
    import numpy as np
    k2 = df.get('Kierowca 2', pd.Series(["" for _ in range(len(df))])).fillna("").astype(str)
    df['OBSADA'] = np.where(k2.eq(""), 1, 2)
    print(f"Dodano kolumnę OBSADA z {len(df)} rekordami")
    return df

def calculate_czy_liczyc_target(df):
    """Oblicza kolumnę Czy liczyć target? (wektoryzacja)."""
    print("Obliczanie kolumny Czy liczyć target? (wektoryzacja)...")
    import numpy as np
    zpa = df.get('Zleceniodawca przypisanie','').astype(str)
    przyjm = df.get('Przyjmujący zlecenie (opiekun)','').astype(str)
    stala = df.get('Stała relacja','').astype(str)
    stala_empty = stala.str.strip().isin(['','nan','none','null','NaN','None','NULL'])
    zpa_norm = zpa.str.normalize('NFKC').str.replace('\u00A0',' ', regex=False).str.lower().str.replace('–','-', regex=False).str.strip()
    war1 = zpa_norm.isin(['współpraca','giełda','wspolpraca','gielda'])
    war2 = (zpa_norm == 'klient - transporeon') & (przyjm.str.strip() != '')
    df['Czy liczyć target?'] = np.where((war1 | war2) & stala_empty, 'TAK', 'NIE')
    print(f"Dodano kolumnę Czy liczyć target? z {len(df)} rekordami")
    return df

def calculate_relacja(df):
    """Oblicza kolumnę Relacja (wektoryzacja)."""
    print("Obliczanie kolumny Relacja (wektoryzacja)...")
    z_kraj = df.get('Zał. kraj', '').fillna('').astype(str)
    z_kod = df.get('Zał. kod pocztowy', '').fillna('').astype(str)
    r_kraj = df.get('Roz. kraj', '').fillna('').astype(str)
    r_kod = df.get('Roz. kod pocztowy', '').fillna('').astype(str)
    df['Relacja'] = z_kraj + z_kod + '-' + r_kraj + r_kod
    print(f"Dodano kolumnę Relacja z {len(df)} rekordami")
    return df

def calculate_stala_relacja(df):
    """Oblicza kolumnę Stała relacja (wektoryzacja)."""
    print("Obliczanie kolumny Stała relacja (wektoryzacja)...")
    import numpy as np
    if STALE_RELACJE is None or STALE_RELACJE.empty:
        df['Stała relacja'] = ""
        print("Brak danych STALE_RELACJE")
        return df

    sr = STALE_RELACJE[['Zleceniodawca','Relacja']].dropna().astype(str)
    key_set = set((sr['Zleceniodawca'] + '||' + sr['Relacja']).tolist())

    n = len(df)
    zlec = df.get('Zleceniodawca', pd.Series(['']*n)).astype(str)
    relacja = df.get('Relacja', pd.Series(['']*n)).astype(str)
    zal_kraj = df.get('Zał. kraj', pd.Series(['']*n)).astype(str)
    zal_kod = df.get('Zał. kod pocztowy', pd.Series(['']*n)).astype(str)
    region = df.get('Region załadunek', pd.Series(['']*n)).astype(str)
    kod_trasy = df.get('Kod trasy', pd.Series(['']*n)).astype(str)

    key1 = zlec + '||' + relacja
    relacja_region = zal_kraj + zal_kod + '-' + region
    key2 = zlec + '||' + relacja_region
    kod_ok = kod_trasy.str.len() >= 8
    kod_relacja = (kod_trasy.str[:4] + '-' + kod_trasy.str[-4:]).where(kod_ok, '')
    key3 = zlec + '||' + kod_relacja

    m1 = key1.isin(key_set)
    m2 = key2.isin(key_set)
    m3 = key3.isin(key_set)
    mask = (m1 | m2 | m3)
    # Bezpieczne wyrównanie maski do indeksu df
    if not isinstance(mask, pd.Series):
        mask = pd.Series(mask, index=df.index)
    else:
        mask = mask.reindex(df.index, fill_value=False)
    out = pd.Series('', index=df.index)
    out.loc[mask] = 'TAK'
    df['Stała relacja'] = out
    print(f"Dodano kolumnę Stała relacja z {len(df)} rekordami")
    return df

def calculate_x_niedziela(df):
    """Oblicza kolumnę x Niedziela (wektoryzacja: liczba dni weekendowych w [start,end])."""
    print("Obliczanie kolumny x Niedziela (wektoryzacja)...")
    import numpy as np
    start = pd.to_datetime(df.get('DNI PROP. START', pd.NaT), errors='coerce')
    end = pd.to_datetime(df.get('DNI PROP. KONIEC', pd.NaT), errors='coerce')
    valid = start.notna() & end.notna() & (end >= start)
    # całkowita liczba dni (włącznie)
    total_days = (end - start).dt.days.add(1).where(valid, 0)
    full_weeks = (total_days // 7).astype(int)
    rem = (total_days % 7).astype(int)
    start_wd = start.dt.weekday.where(valid, 0)
    # offsets do soboty i niedzieli względem startu
    sat_off = (5 - start_wd) % 7
    sun_off = (6 - start_wd) % 7
    # liczba weekendowych w resztkach (r>0): czy wśród pierwszych r dni wystąpi sobota/niedziela
    extra_sat = (rem - 1 >= sat_off).astype(int)
    extra_sun = (rem - 1 >= sun_off).astype(int)
    weekend_count = (full_weeks * 2 + extra_sat + extra_sun).where(valid, 0)
    df['x Niedziela'] = weekend_count.fillna(0).astype(int)
    print(f"Dodano kolumnę x Niedziela z {len(df)} rekordami")
    return df

def calculate_x_dni_ilosc(df):
    """Oblicza kolumnę x Dni ilość na podstawie formuły Excel"""
    print("Obliczanie kolumny x Dni ilość...")
    
    if SLOWNIK_ZLECEN is not None and not SLOWNIK_ZLECEN.empty and {'ZLECENIE'}.issubset(SLOWNIK_ZLECEN.columns):
        # Użyj kolumny E (nie F) do warunku >= 0; jeśli brak nagłówka 'E', weź kolumnę o indeksie 4
        col_E = None
        if 'E' in SLOWNIK_ZLECEN.columns:
            col_E = 'E'
        else:
            try:
                col_E = SLOWNIK_ZLECEN.columns[4]
            except Exception:
                col_E = None
        if col_E is not None:
            vals = pd.to_numeric(SLOWNIK_ZLECEN[col_E], errors='coerce').fillna(-1)
            valid_mask = vals >= 0
            cnt = (
                SLOWNIK_ZLECEN.loc[valid_mask, 'ZLECENIE']
                .astype(str).str.strip()
                .value_counts()
            )
        else:
            cnt = SLOWNIK_ZLECEN['ZLECENIE'].astype(str).str.strip().value_counts()*0  # brak kolumny E → traktuj jak 0
    else:
        cnt = pd.Series(dtype='int64')

    x_niedziela = df['x Niedziela'].fillna(0).astype(float)
    dni_prop_ilosc = df['DNI PROP. ILOŚĆ'].fillna(0).astype(float)
    dni_prop_harmon = df.get('DNI PROP. HARMON.', pd.Series([0]*len(df))).fillna(0).astype(float)
    nr_pelny_key = df['Nr pełny'].astype(str).str.strip()

    
    count_map = nr_pelny_key.map(cnt).fillna(0).astype(int)
    odejmij = ((count_map == 0) & (dni_prop_harmon == 0)).astype(int)
    wynik = dni_prop_ilosc - odejmij * x_niedziela
    df['x Dni ilość'] = wynik.where(wynik >= 0, 0)
    
    
    return df

def calculate_x_dni_koszt(df):
    """Oblicza kolumnę x Dni koszt (wektoryzacja)."""
    import numpy as np
    if SLOWNIK is not None and len(SLOWNIK) > 0:
        sl_map = SLOWNIK.iloc[:, [1, 2]].dropna().drop_duplicates().set_index(SLOWNIK.columns[1])[SLOWNIK.columns[2]]
    else:
        sl_map = pd.Series(dtype=float)
    x_dni_ilosc = pd.to_numeric(df.get('x Dni ilość', 0), errors='coerce').fillna(0)
    rok_tydz = df.get('ROK-TYDZIEN', '').astype(str)
    df['x Dni koszt'] = x_dni_ilosc * 130.0 * (7.0/5.0) + pd.to_numeric(rok_tydz.map(sl_map), errors='coerce').fillna(0)
    return df

def calculate_x_marza(df):
    """Oblicza kolumnę x Marża (wektoryzacja)."""
    import numpy as np
    fracht = pd.to_numeric(df.get('FRACHT KONCOWY', 0), errors='coerce').fillna(0)
    sp_przyp = df.get('Spedycja przypisanie', '').astype(str).str.strip()
    paliwo = pd.to_numeric(df.get('PALIWO ZLECENIE', 0), errors='coerce').fillna(0)
    x_dni_k = pd.to_numeric(df.get('x Dni koszt', df.get('z Dni koszt', 0)), errors='coerce').fillna(0)
    myto = pd.to_numeric(df.get('MYTO', 0), errors='coerce').fillna(0)
    adblue = pd.to_numeric(df.get('ADBLUE', 0), errors='coerce').fillna(0)
    koszty_poz = pd.to_numeric(df.get('KOSZTY POZOSTAŁE', 0), errors='coerce').fillna(0)
    leasing2 = pd.to_numeric(df.get('Leasing2', 0), errors='coerce').fillna(0)
    przewozne = pd.to_numeric(df.get('PRZEWOŹNE', 0), errors='coerce').fillna(0)

    nie_flota_obca = sp_przyp.ne('Flota obca')
    koszty = paliwo + x_dni_k + myto + adblue + koszty_poz + leasing2
    df['x Marża'] = np.where(nie_flota_obca, fracht - koszty, fracht - przewozne)
    return df

def calculate_x_czas_trwania(df):
    """Oblicza kolumnę x Czas trwania (wektoryzacja)."""
    import numpy as np
    dni = pd.to_numeric(df.get('x Dni ilość', 1), errors='coerce').fillna(1)
    df['x Czas trwania'] = np.where(dni > 1, dni, 1)
    return df

def calculate_zjazdowe(df):
    """Oblicza kolumnę zjazdowe (wektoryzacja)."""
    import numpy as np
    n = len(df)
    oskar = df.get('OSKAR', pd.Series(['']*n)).astype(str)
    nr_c = df.get('Nr pom. ciągnika', pd.Series(['']*n)).astype(str)
    przep = df.get('Przepinka nowa', pd.Series(['']*n)).astype(str)
    prev_oskar = df.groupby('POJAZD')['OSKAR'].shift(1).astype(str)
    prev_kod = df.groupby('POJAZD')['Kod załadunku'].shift(1).astype(str)
    has_prev = prev_oskar.notna()
    war2 = prev_oskar.eq('OSKAR')
    war3 = oskar.ne('OSKAR')
    war4 = prev_kod.str.startswith('PL', na=False) | prev_kod.eq('DE15')
    war5 = nr_c.ne('')
    war6 = przep.ne('przepinka')
    mask = has_prev & war2 & war3 & war4 & war5 & war6
    df['zjazdowe'] = np.where(mask, 'zjazdowe', '')
    print(f"Dodano kolumnę zjazdowe z {len(df)} rekordami")
    return df

def calculate_miejsce_zjazdu(df):
    """Oblicza kolumnę miejsce zjazdu (wektoryzacja)."""
    zjazd = df.get('zjazdowe','').astype(str).eq('zjazdowe')
    prev_kod = df.groupby('POJAZD')['Kod załadunku'].shift(1).astype(str)
    df['miejsce zjazdu'] = prev_kod.where(zjazd, '').fillna('')
    print(f"Dodano kolumnę miejsce zjazdu z {len(df)} rekordami")
    return df

def calculate_dni_prop_poprz_rozl(df):
    """Oblicza kolumnę DNI PROP. POPRZ. ROZŁ. (wektorowo; logika 1:1)."""
    print("Obliczanie kolumny DNI PROP. POPRZ. ROZŁ....")
    import numpy as np
    poj = df['POJAZD'].astype(str)
    at = pd.to_datetime(df['POCZATEK'], errors='coerce')
    au = pd.to_datetime(df['KONIEC'], errors='coerce')
    cutoff = pd.Timestamp('2022-01-01')
    au_next = pd.to_datetime(df['KONIEC'].shift(-1).where(poj.shift(-1).eq(poj)), errors='coerce')
    au_next2 = pd.to_datetime(df['KONIEC'].shift(-2).where(poj.shift(-2).eq(poj)), errors='coerce')
    oskar = df['OSKAR'].astype(str)
    poprzoskar = oskar.shift(-1).eq('OSKAR')
    currentoskar = oskar.eq('OSKAR')
    at_frac = (at.dt.hour/24) + (at.dt.minute/1440) + (at.dt.second/86400)
    base_fallback = (1 - at_frac)
    au_next_frac = (au_next.dt.hour/24) + (au_next.dt.minute/1440) + (au_next.dt.second/86400)
    do_13 = au_next_frac <= (13/24)
    same_day = (at.dt.date == au_next.dt.date)
    inny_dzien = ~same_day
    poprz_rozl_inny = au_next2.notna() & (au_next.dt.date != au_next2.dt.date)
    weekend_12 = au_next.dt.weekday.isin([5, 6])

    out = pd.Series(0.0, index=df.index)
    # Stare daty AU < cutoff → base_fallback
    old_mask = au.notna() & (au < cutoff)
    # Brak au_next → base_fallback
    no_next = au_next.isna()
    # Gałęzie
    valid = ~no_next & (~old_mask)
    # 1.1) AU+1 do 13:00 i ten sam dzień jak AT → nie wymaga AU+2
    out = (1 - au_next_frac).where(valid & do_13 & same_day, out)
    out = (1 - au_next_frac).where(valid & do_13 & inny_dzien & (~weekend_12) & poprz_rozl_inny, out)
    out = (1 - au_next_frac).where(valid & (~do_13) & same_day & poprz_rozl_inny, out)
    out = out.where(~(valid & (~do_13) & inny_dzien), other=0.0)
    # Fallbacky
    out = out.where(~old_mask, other=base_fallback)
    out = out.where(~no_next, other=base_fallback)
    df['DNI PROP. POPRZ. ROZŁ.'] = np.where(currentoskar,0,
                                        np.where(poprzoskar & (out > 0), 1, out))
    print(f"Dodano kolumnę DNI PROP. POPRZ. ROZŁ. z {len(df)} rekordami")
    return df

def calculate_system_pracy2(df):
    """Oblicza kolumnę system pracy2 (wektoryzacja)."""
    print("Obliczanie kolumny system pracy2 (wektoryzacja)...")
    import numpy as np
    rodzaj = df.get('Rodzaj pojazdu','').astype(str)
    poj = df.get('POJAZD','').astype(str)
    if SYSTEMY is not None and len(SYSTEMY) > 0:
        mp = SYSTEMY[['Pojazd','System']].drop_duplicates(subset=['Pojazd']).set_index('Pojazd')['System']
        sys_map = poj.map(mp).fillna("")
    else:
        sys_map = pd.Series(["" for _ in range(len(df))])
    df['system pracy2'] = np.where(rodzaj.eq('Flota własna'), sys_map, 'bez systemu')
    print(f"Dodano kolumnę system pracy2 z {len(df)} rekordami")
    return df

def calculate_ciagłosc_systemu(df):
    """Oblicza kolumnę ciągłość systemu (wektoryzacja)."""
    print("Obliczanie kolumny ciągłość systemu (wektoryzacja)...")
    import numpy as np
    sys = df.get('system pracy2','').astype(str)
    set_ci = {"bez systemu", "Stały kierowca", "System 2/1", "System 2/2", "System 2m/1m", "System 4/2"}
    set_bez = {"18/3", "24/4"}
    df['ciągłość systemu'] = np.where(sys.isin(set_ci), 'ciągłość', np.where(sys.isin(set_bez), 'bez ciągłości', ''))
    print(f"Dodano kolumnę ciągłość systemu z {len(df)} rekordami")
    return df

def calculate_leasing(df):
    """Oblicza kolumnę Leasing (wektoryzacja)."""
    print("Obliczanie kolumny Leasing (wektoryzacja)...")
    import numpy as np
    idx = df.index
    rodzaj = df.get('Rodzaj pojazdu', pd.Series(["" for _ in range(len(df))], index=idx)).astype(str).reindex(idx)
    flota_obca = df.get('Flota obca', pd.Series(["" for _ in range(len(df))], index=idx)).astype(str).reindex(idx)
    dni_suma = pd.to_numeric(df.get('DNI PROP. SUMA',0), errors='coerce').fillna(0).reindex(idx)
    nr_full = df.get('Nr pełny','').astype(str).reindex(idx)
    rm = df.get('ROK-MIESIĄC','').astype(str).reindex(idx)
    if SLOWNIK_ZLECEN is not None and len(SLOWNIK_ZLECEN) > 0 and 'CZAS TRWANIA' in SLOWNIK_ZLECEN.columns:
        sl_map = SLOWNIK_ZLECEN[['ZLECENIE','CZAS TRWANIA']].drop_duplicates(subset=['ZLECENIE']).set_index('ZLECENIE')['CZAS TRWANIA']
        czas = pd.to_numeric(nr_full.map(sl_map), errors='coerce').reindex(idx)
    else:
        czas = pd.Series([np.nan]*len(df), index=idx)
    if LEASING is not None and len(LEASING) > 0:
        ls_map = LEASING[['Miesiąc','Koszt dzienny']].drop_duplicates(subset=['Miesiąc']).set_index('Miesiąc')['Koszt dzienny']
        koszt = pd.to_numeric(rm.map(ls_map), errors='coerce').fillna(0).reindex(idx)
    else:
        koszt = pd.Series([0]*len(df), index=idx)
    # Wyrównanie długości i indeksów
    czas = czas.reindex(idx)
    dni_suma = dni_suma.reindex(idx)
    mask_czas = pd.notna(czas) & (czas > 0)
    dni = np.where(mask_czas.values, czas.fillna(0).values, dni_suma.fillna(0).values)
    df['Leasing'] = np.where((rodzaj.eq('Flota własna')).values & (~flota_obca.eq('Flota obca')).values, dni * koszt.fillna(0).values, 0)
    print(f"Dodano kolumnę Leasing z {len(df)} rekordami")
    return df

def calculate_marza_bez_leasingu(df):
    """Oblicza kolumnę Marża bez leasingu (wektoryzacja)."""
    print("Obliczanie kolumny Marża bez leasingu (wektoryzacja)...")
    marza_zlec = pd.to_numeric(df.get('MARŻA ZLECENIE',0), errors='coerce').fillna(0)
    leasing = pd.to_numeric(df.get('Leasing',0), errors='coerce').fillna(0)
    df['Marża bez leasingu'] = marza_zlec + leasing
    print(f"Dodano kolumnę Marża bez leasingu z {len(df)} rekordami")
    return df

def calculate_marza_dzien_bez_leasingu(df):
    """Oblicza kolumnę Marża dzień bez leasingu (wektoryzacja)."""
    print("Obliczanie kolumny Marża dzień bez leasingu (wektoryzacja)...")
    marza_bl = pd.to_numeric(df.get('Marża bez leasingu',0), errors='coerce').fillna(0)
    dni = pd.to_numeric(df.get('DNI PROP. ILOŚĆ',1), errors='coerce').fillna(1)
    dzielnik = dni.where(dni > 1, 1)
    df['Marża dzień bez leasingu'] = marza_bl / dzielnik.replace(0, 1)
    print(f"Dodano kolumnę Marża dzień bez leasingu z {len(df)} rekordami")
    return df

def calculate_koszt_ze_slownika(df):
    """Oblicza kolumnę Koszt ze słownika (wektoryzacja)."""
    print("Obliczanie kolumny Koszt ze słownika (wektoryzacja)...")
    if SLOWNIK_ZLECEN is not None and not SLOWNIK_ZLECEN.empty and 'WYMAGANIA' in SLOWNIK_ZLECEN.columns:
        mp = SLOWNIK_ZLECEN[['ZLECENIE','WYMAGANIA']].drop_duplicates(subset=['ZLECENIE']).set_index('ZLECENIE')['WYMAGANIA']
        df['Koszt ze słownika'] = pd.to_numeric(df.get('Nr pełny','').astype(str).map(mp), errors='coerce').fillna(0)
    else:
            df['Koszt ze słownika'] = 0
    print(f"Dodano kolumnę Koszt ze słownika z {len(df)} rekordami")
    return df

def calculate_promy(df):
    """Oblicza kolumnę Promy (wektoryzacja)."""
    print("Obliczanie kolumny Promy (wektoryzacja)...")
    import numpy as np
    rodzaj = df.get('Rodzaj pojazdu','').astype(str)
    zal = df.get('Zał. kraj','').astype(str)
    roz = df.get('Roz. kraj','').astype(str)
    zlec = df.get('Zleceniodawca','').astype(str)
    trasa = df.get('Trasa','').astype(str)
    war_gb = (zal != 'GB') & (roz == 'GB')
    war_se = zlec.ne('') & (roz == 'SE') & trasa.str.contains('Helsingborg', na=False)
    koszt = np.where(war_gb, 420, 0) + np.where(war_se, 750, 0)
    df['Promy'] = np.where(rodzaj.eq('Flota własna'), koszt, 0)
    print(f"Dodano kolumnę Promy z {len(df)} rekordami")
    return df

def calculate_dodatek_gb(df):
    """Oblicza kolumnę Dodatek GB (wektoryzacja)."""
    print("Obliczanie kolumny Dodatek GB (wektoryzacja)...")
    import numpy as np
    rodzaj = df.get('Rodzaj pojazdu','').astype(str)
    zal = df.get('Zał. kraj','').astype(str)
    roz = df.get('Roz. kraj','').astype(str)
    df['Dodatek GB'] = np.where(rodzaj.eq('Flota własna') & (zal != 'GB') & (roz == 'GB'), 68, 0)
    print(f"Dodano kolumnę Dodatek GB z {len(df)} rekordami")
    return df

def calculate_dk4450(df):
    """Oblicza kolumnę DK4450 (wektoryzacja)."""
    print("Obliczanie kolumny DK4450 (wektoryzacja)...")
    import numpy as np
    rodzaj = df.get('Rodzaj pojazdu','').astype(str)
    roz = df.get('Roz. kraj','').astype(str)
    kod = df.get('Roz. kod pocztowy','').astype(str)
    df['DK4450'] = np.where(rodzaj.eq('Flota własna') & (roz == 'DK') & kod.str.startswith('4', na=False), 126, 0)
    print(f"Dodano kolumnę DK4450 z {len(df)} rekordami")
    return df

def calculate_koszty_pozostale(df):
    """ZOPTYMALIZOWANA: Oblicza kolumnę KOSZTY POZOSTAŁE za pomocą operacji wektorowych"""
    print("🚀 OPTYMALIZACJA: Obliczanie kolumny KOSZTY POZOSTAŁE (wektoryzacja)...")
    
    # Zepnij alias: "Koszty bez prz" = "Koszty bez przewoźnego netto EUR"
    if 'Koszty bez przewoźnego netto EUR' in df.columns:
        df['Koszty bez prz'] = pd.to_numeric(
            df['Koszty bez przewoźnego netto EUR'], errors='coerce'
        ).fillna(0)
    else:
        if 'Koszty bez prz' not in df.columns:
            df['Koszty bez prz'] = 0
        else:
            df['Koszty bez prz'] = pd.to_numeric(df['Koszty bez prz'], errors='coerce').fillna(0)

    # WEKTORYZACJA: Konwertuj wszystkie kolumny na numeric jednocześnie
    columns_to_convert = ['Koszt ze słownika', 'Promy', 'Dodatek GB', 'DK4450', 'Koszty bez prz']
    
    # Utwórz kopie kolumn z bezpieczną konwersją
    for col in columns_to_convert:
        if col not in df.columns:
            df[col] = 0  # Dodaj kolumnę jeśli nie istnieje
        
        # Konwertuj do numeric, zastępując błędy zerami
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # WEKTORYZACJA: Oblicz sumę kosztów dla wszystkich wierszy jednocześnie
    suma_kosztow = (df['Koszt ze słownika'] + 
                   df['Promy'] + 
                   df['Dodatek GB'] + 
                   df['DK4450'])
    
    # WEKTORYZACJA: Użyj np.where do warunkowego przypisania
    import numpy as np
    df['KOSZTY POZOSTAŁE'] = np.where(suma_kosztow != 0, suma_kosztow, df['Koszty bez prz'])
    
    print(f"✅ OPTYMALIZACJA: Dodano kolumnę KOSZTY POZOSTAŁE z {len(df)} rekordami (wektoryzacja)")
    return df

def calculate_x4(df):
    """Dodaje pustą kolumnę x4 (brak formuły w Book1.xlsx)"""
    print("Obliczanie kolumny x4...")
    
    # Dodaj pustą kolumnę z nagłówkiem
    df['x4'] = ""
    
    print(f"Dodano pustą kolumnę x4 z {len(df)} rekordami")
    return df

def calculate_koszt_auto(df):
    """ZOPTYMALIZOWANA: Oblicza kolumnę KOSZT AUTO za pomocą operacji wektorowych"""
    print("🚀 OPTYMALIZACJA: Obliczanie kolumny KOSZT AUTO (wektoryzacja)...")
    
    # WEKTORYZACJA: Przygotuj kolumny z bezpieczną konwersją
    columns_needed = ['PALIWO AUTO', 'DNI PROP. KOSZT', 'MYTO', 'ADBLUE', 'KOSZTY POZOSTAŁE', 'PRZEWOŹNE']
    for col in columns_needed:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # WEKTORYZACJA: Oblicz koszt dla floty własnej
    koszt_flota_wlasna = (df['PALIWO AUTO'] + 
                         df['DNI PROP. KOSZT'] + 
                         df['MYTO'] + 
                         df['ADBLUE'] + 
                         df['KOSZTY POZOSTAŁE'])
    
    # BEZPIECZNE SPRAWDZENIE: Sprawdź czy kolumna 'Rodzaj pojazdu' istnieje
    import numpy as np
    if 'Rodzaj pojazdu' in df.columns:
        # Użyj kolumny jeśli istnieje
        df['KOSZT AUTO'] = np.where(df['Rodzaj pojazdu'] == "Flota własna", 
                                   koszt_flota_wlasna, 
                                   df['PRZEWOŹNE'])
    else:
        # FALLBACK: Użyj domyślnie koszt floty własnej jeśli kolumna nie istnieje
        print("⚠️ Kolumna 'Rodzaj pojazdu' nie istnieje - używam koszt floty własnej")
        df['KOSZT AUTO'] = koszt_flota_wlasna
    
    print(f"✅ OPTYMALIZACJA: Dodano kolumnę KOSZT AUTO z {len(df)} rekordami (wektoryzacja)")
    return df

def calculate_koszt_zlecenie(df):
    """ZOPTYMALIZOWANA: Oblicza kolumnę KOSZT ZLECENIE za pomocą operacji wektorowych"""
    print("🚀 OPTYMALIZACJA: Obliczanie kolumny KOSZT ZLECENIE (wektoryzacja)...")
    
    # WEKTORYZACJA: Przygotuj kolumny z bezpieczną konwersją
    columns_needed = ['PALIWO ZLECENIE', 'DNI PROP. KOSZT', 'MYTO', 'ADBLUE', 'KOSZTY POZOSTAŁE', 
                     'Leasing', 'PRZEWOŹNE']
    for col in columns_needed:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # WEKTORYZACJA: Oblicz koszt dla floty własnej
    koszt_flota_wlasna = (df['PALIWO ZLECENIE'] + 
                         df['DNI PROP. KOSZT'] + 
                         df['MYTO'] + 
                         df['ADBLUE'] + 
                         df['KOSZTY POZOSTAŁE'] + 
                         df['Leasing'])
    
    # WEKTORYZACJA: Oblicz koszt dla floty obcej
    koszt_flota_obca = df['PRZEWOŹNE'] + df['KOSZTY POZOSTAŁE']
    
    # BEZPIECZNE SPRAWDZENIE: Sprawdź czy kolumna 'Rodzaj pojazdu' istnieje
    import numpy as np
    if 'Rodzaj pojazdu' in df.columns:
        # Użyj kolumny jeśli istnieje
        df['KOSZT ZLECENIE'] = np.where(df['Rodzaj pojazdu'] == "Flota własna", 
                                       koszt_flota_wlasna, 
                                       koszt_flota_obca)
    else:
        # FALLBACK: Użyj domyślnie koszt floty własnej jeśli kolumna nie istnieje
        print("⚠️ Kolumna 'Rodzaj pojazdu' nie istnieje - używam koszt floty własnej")
        df['KOSZT ZLECENIE'] = koszt_flota_wlasna
    
    print(f"✅ OPTYMALIZACJA: Dodano kolumnę KOSZT ZLECENIE z {len(df)} rekordami (wektoryzacja)")
    return df

def calculate_marza_auto(df):
    """ZOPTYMALIZOWANA: Oblicza kolumnę MARŻA AUTO za pomocą operacji wektorowych"""
    print("🚀 OPTYMALIZACJA: Obliczanie kolumny MARŻA AUTO (wektoryzacja)...")
    
    # WEKTORYZACJA: Przygotuj kolumny z bezpieczną konwersją
    for col in ['FRACHT KONCOWY', 'KOSZT AUTO']:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # WEKTORYZACJA: Proste odejmowanie wektorowe - najszybsza operacja!
    df['MARŻA AUTO'] = df['FRACHT KONCOWY'] - df['KOSZT AUTO']
    
    print(f"✅ OPTYMALIZACJA: Dodano kolumnę MARŻA AUTO z {len(df)} rekordami (wektoryzacja)")
    return df

def calculate_marza_zlecenie(df):
    """ZOPTYMALIZOWANA: Oblicza kolumnę MARŻA ZLECENIE za pomocą operacji wektorowych"""
    print("🚀 OPTYMALIZACJA: Obliczanie kolumny MARŻA ZLECENIE (wektoryzacja)...")
    
    # WEKTORYZACJA: Przygotuj kolumny z bezpieczną konwersją
    for col in ['FRACHT KONCOWY', 'KOSZT ZLECENIE']:
        if col not in df.columns:
            df[col] = 0
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    
    # WEKTORYZACJA: Proste odejmowanie wektorowe - najszybsza operacja!
    df['MARŻA ZLECENIE'] = df['FRACHT KONCOWY'] - df['KOSZT ZLECENIE']
    
    print(f"✅ OPTYMALIZACJA: Dodano kolumnę MARŻA ZLECENIE z {len(df)} rekordami (wektoryzacja)")
    return df

def calculate_czy_klient(df):
    """Oblicza kolumnę CZY_KLIENT (wektoryzacja)."""
    print("Obliczanie kolumny CZY_KLIENT (wektoryzacja)...")
    # Przygotuj mapę NIP->Typ z KLIENCI z normalizacją i deduplikacją
    if KLIENCI is not None and len(KLIENCI) > 0 and 'NIP' in KLIENCI.columns and 'Typ' in KLIENCI.columns:
        kl = KLIENCI[['NIP', 'Typ']].dropna(subset=['NIP']).copy()
        kl['NIP'] = kl['NIP'].astype(str).str.strip()
        kl['Typ'] = kl['Typ'].astype(str).str.strip()
        kl = kl[kl['Typ'].str.startswith('Klient', na=False)]
        kl = kl.drop_duplicates(subset=['NIP'])
        nip_to_typ = kl.set_index('NIP')['Typ']
    else:
        nip_to_typ = pd.Series(dtype=object)
    # Normalizuj NIP w danych zleceń
    nip = df.get('Nip zleceniodawcy', '').astype(str).str.strip()
    mapped = nip.map(nip_to_typ).fillna("")
    df['CZY_KLIENT'] = mapped
    print(f"Dodano kolumnę CZY_KLIENT z {len(df)} rekordami")
    return df

def calculate_spedycja_sprawdzenie(df):
    """Oblicza kolumnę Spedycja sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny Spedycja sprawdzenie (wektoryzacja)...")
    spedycje = {
            "L.I.T. SPEDITIONS GMBH", "LIT", "HEGELMANN", "HEGELMANN LOGISTICS",
            "HEGELMANN TRANSPORT", "HEGELMANN SPEDITIONS", "HEGELMANN GROUP"
    }
    df['Spedycja\nsprawdzenie'] = df.get('Zleceniodawca', '').astype(str).isin(spedycje).map({True: 'TAK', False: ''})
    print(f"Dodano kolumnę Spedycja sprawdzenie z {len(df)} rekordami")
    return df

def calculate_spedycja_sprawdzenie_2(df):
    """Oblicza kolumnę Spedycja sprawdzenie 2 (wektoryzacja)."""
    print("Obliczanie kolumny Spedycja sprawdzenie 2 (wektoryzacja)...")
    sp_set = {
                            "L.I.T. SPEDITIONS GMBH", "LIT", "HEGELMANN", "HEGELMANN LOGISTICS",
                            "HEGELMANN TRANSPORT", "HEGELMANN SPEDITIONS", "HEGELMANN GROUP"
    }
    if SLOWNIK_ARKUSZ is not None and not SLOWNIK_ARKUSZ.empty and len(SLOWNIK_ARKUSZ.columns) > 15:
        poj_set = set(SLOWNIK_ARKUSZ.iloc[:, 15].dropna().astype(str).unique())
    else:
        poj_set = set()
    mask = df.get('POJAZD', '').astype(str).isin(poj_set) & df.get('Zleceniodawca', '').astype(str).isin(sp_set)
    df['Spedycja\nsprawdzenie 2'] = mask.map({True: 'TAK', False: ''})
    print(f"Dodano kolumnę Spedycja sprawdzenie 2 z {len(df)} rekordami")
    return df

def calculate_spedycja_przypisanie(df):
    """Oblicza kolumnę Spedycja przypisanie (wektoryzacja)."""
    print("Obliczanie kolumny Spedycja przypisanie (wektoryzacja)...")
    import numpy as np
    oskar = df.get('OSKAR', '').astype(str)
    przew = pd.to_numeric(df.get('PRZEWOŹNE', 0), errors='coerce').fillna(0)
    rok = df.get('ROK-TYDZIEN', '').astype(str)
    auto = df.get('POJAZD', '').astype(str)
    
    # Lookup w tabeli SPEDYCJA
    if SPEDYCJA is not None and len(SPEDYCJA) > 0:
        sp = SPEDYCJA[['TYDZIEN','AUTO','SPEDYCJA']].dropna(subset=['TYDZIEN','AUTO']).copy()
        sp_key = sp['TYDZIEN'].astype(str).str.strip() + '||' + sp['AUTO'].astype(str).str.strip()
        sp = sp.assign(_key=sp_key).drop_duplicates(subset=['_key'], keep='last')
        map_ser = sp.set_index('_key')['SPEDYCJA']
        df_key = rok.str.strip() + '||' + auto.str.strip()
        merged = df_key.map(map_ser)
    else:
        merged = pd.Series([np.nan]*len(df), index=df.index)
    
    # Logika zgodna z formułą Excel:
    # IF(AND([@OSKAR]<>"OSKAR";[@PRZEWOŹNE]=0);IFERROR(XLOOKUP(...);"wolne planowanie");IF([@PRZEWOŹNE]>0;"Flota obca";"OSKAR"))
    
    # Warunek 1: OSKAR != "OSKAR" AND PRZEWOŹNE = 0
    mask_lookup = (oskar != 'OSKAR') & (przew == 0)
    
    # Warunek 2: PRZEWOŹNE > 0
    mask_flota_obca = (przew > 0)
    
    # Zastosowanie logiki z nested IF
    df['Spedycja przypisanie'] = np.where(
        mask_lookup, 
        merged.fillna('wolne planowanie'),  # Lookup lub "wolne planowanie"
        np.where(
            mask_flota_obca,
            'Flota obca',  # PRZEWOŹNE > 0
            'OSKAR'        # Pozostałe przypadki
        )
    )
    
    print(f"Dodano kolumnę Spedycja przypisanie z {len(df)} rekordami")
    return df

def calculate_zleceniodawca_przypisanie(df):
    """Oblicza kolumnę Zleceniodawca przypisanie (wektoryzacja).

    Priorytet źródeł:
    1) Jeśli 'Spedycja przypisanie' == 'OSKAR' → 'OSKAR'
    2) XLOOKUP: SŁOWNIK_ZLECEN[ZLECENIE]->SŁOWNIK_ZLECEN[Zleceniodawca]
    3) LOOKUP: KLIENCI[NIP]->KLIENCI[Typ]
    4) Domyślnie: 'Giełda'
    """
    print("Obliczanie kolumny Zleceniodawca przypisanie (wektoryzacja)...")
    import numpy as np

    idx = df.index
    sp_przyp = df.get('Spedycja przypisanie', pd.Series(['']*len(df), index=idx)).astype(str)
    nr_pelny = df.get('Nr pełny', pd.Series(['']*len(df), index=idx)).astype(str)
    nip = df.get('Nip zleceniodawcy', pd.Series(['']*len(df), index=idx)).astype(str)

    # Mapy słownikowe (odporne na brak kolumn)
    sl_map = pd.Series(dtype=object)
    if SLOWNIK_ZLECEN is not None and len(SLOWNIK_ZLECEN) > 0 and \
       'ZLECENIE' in SLOWNIK_ZLECEN.columns and 'Zleceniodawca' in SLOWNIK_ZLECEN.columns:
        sl = SLOWNIK_ZLECEN[['ZLECENIE','Zleceniodawca']].dropna(subset=['ZLECENIE']).copy()
        sl['ZLECENIE'] = sl['ZLECENIE'].astype(str).str.strip()
        sl['Zleceniodawca'] = sl['Zleceniodawca'].astype(str).str.strip()
        sl = sl.drop_duplicates(subset=['ZLECENIE'])
        sl_map = sl.set_index('ZLECENIE')['Zleceniodawca']

    kl_map = pd.Series(dtype=object)
    if KLIENCI is not None and len(KLIENCI) > 0 and \
       'NIP' in KLIENCI.columns and 'Typ' in KLIENCI.columns:
        kl = KLIENCI[['NIP','Typ']].dropna(subset=['NIP']).copy()
        kl['NIP'] = kl['NIP'].astype(str).str.strip()
        kl['Typ'] = kl['Typ'].astype(str).str.strip()
        kl = kl.drop_duplicates(subset=['NIP'])
        kl_map = kl.set_index('NIP')['Typ']

    val_sl = nr_pelny.str.strip().map(sl_map)
    val_kl = nip.str.strip().map(kl_map)

    # Priorytet: słownik → klienci → Giełda
    # Jeżeli w SŁOWNIK_ZLECEN wartość jest pusta/"blank" (''/None/nan/null), przechodzimy do kl_map
    val_sl_stripped = val_sl.astype(str).str.strip()
    mask_sl_valid = val_sl.notna() & (val_sl_stripped != '') & (val_sl_stripped.str.lower() != 'nan')
    base = np.where(mask_sl_valid, val_sl_stripped,
                    np.where(val_kl.notna(), val_kl.astype(str), 'Giełda'))
    out = np.where(sp_przyp.eq('OSKAR'), 'OSKAR', base)
    df['Zleceniodawca przypisanie'] = out
    print(f"Dodano kolumnę Zleceniodawca przypisanie z {len(df)} rekordami")
    return df

def calculate_x1(df):
    """Dodaje pustą kolumnę x1"""
    print("Obliczanie kolumny x1...")
    
    # Dodaj pustą kolumnę
    df['x1'] = ""
    
    print(f"Dodano pustą kolumnę x1 z {len(df)} rekordami")
    return df

def calculate_fracht_sprawdzenie(df):
    """Oblicza kolumnę FRACHT sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny FRACHT sprawdzenie (wektoryzacja)...")
    df['FRACHT\nsprawdzenie'] = ""
    print(f"Dodano kolumnę FRACHT sprawdzenie z {len(df)} rekordami")
    return df

def calculate_marza_sprawdzenie(df):
    """Oblicza kolumnę MARŻA sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny MARŻA sprawdzenie (wektoryzacja)...")
    import numpy as np
    marza = pd.to_numeric(df.get('MARŻA ZLECENIE', 0), errors='coerce').fillna(0)
    oskar = df.get('OSKAR', '').astype(str)
    df['MARŻA sprawdzenie'] = np.where((marza < 0) & (oskar != 'OSKAR'), 'sprawdź', '')
    print(f"Dodano kolumnę MARŻA sprawdzenie z {len(df)} rekordami")
    return df

def calculate_bez_frachtu_sprawdzenie(df):
    """Oblicza kolumnę BEZ FRACHTU sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny BEZ FRACHTU sprawdzenie (wektoryzacja)...")
    import numpy as np
    fracht = pd.to_numeric(df.get('FRACHT', 0), errors='coerce').fillna(0)
    oskar = df.get('OSKAR', '').astype(str)
    df['BEZ FRACHTU sprawdzenie'] = np.where((fracht <= 1) & (oskar != 'OSKAR'), 'sprawdź', '')
    print(f"Dodano kolumnę BEZ FRACHTU sprawdzenie z {len(df)} rekordami")
    return df

def calculate_daty_sprawdzenie(df):
    """Oblicza kolumnę DATY sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny DATY sprawdzenie (wektoryzacja)...")
    import numpy as np
    pod = df.get('Podjęcie rzeczywiste', '')
    dos = df.get('Dostarczenie rzeczywiste', '')
    pod_empty = pod.astype(str).eq('') | pd.isna(pod)
    dos_empty = dos.astype(str).eq('') | pd.isna(dos)
    empty_mask = pod_empty | dos_empty
    pod_dt = pd.to_datetime(pod, errors='coerce')
    dos_dt = pd.to_datetime(dos, errors='coerce')
    gt_mask = pod_dt > dos_dt
    df['DATY sprawdzenie'] = np.where(empty_mask | gt_mask, 'sprawdź', '')
    print(f"Dodano kolumnę DATY sprawdzenie z {len(df)} rekordami")
    return df

def calculate_ujemne_koszty_sprawdzenie(df):
    """Oblicza kolumnę UJEMNE KOSZTY sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny UJEMNE KOSZTY sprawdzenie (wektoryzacja)...")
    import numpy as np
    pa = pd.to_numeric(df.get('PALIWO AUTO', 0), errors='coerce').fillna(0)
    pz = pd.to_numeric(df.get('PALIWO ZLECENIE', 0), errors='coerce').fillna(0)
    ad = pd.to_numeric(df.get('ADBLUE', 0), errors='coerce').fillna(0)
    my = pd.to_numeric(df.get('MYTO', 0), errors='coerce').fillna(0)
    dk = pd.to_numeric(df.get('DNI PROP. KOSZT', 0), errors='coerce').fillna(0)
    neg = (pa < 0) | (pz < 0) | (ad < 0) | (my < 0) | (dk < 0)
    df['UJEMNE KOSZTY sprawdzenie'] = np.where(neg, 'sprawdź', '')
    print(f"Dodano kolumnę UJEMNE KOSZTY sprawdzenie z {len(df)} rekordami")
    return df

def calculate_marka_auto(df):
    """Oblicza kolumnę MARKA AUTO (wektoryzacja)."""
    print("Obliczanie kolumny MARKA AUTO (wektoryzacja)...")
    if POJAZDY is not None and len(POJAZDY) > 0:
        mp = POJAZDY[['AUTO','MARKA']].drop_duplicates(subset=['AUTO']).set_index('AUTO')['MARKA']
        df['MARKA AUTO'] = df.get('POJAZD','').astype(str).map(mp).fillna("")
    else:
        df['MARKA AUTO'] = ""
    print(f"Dodano kolumnę MARKA AUTO z {len(df)} rekordami")
    return df

def calculate_rok_auto(df):
    """Oblicza kolumnę ROK AUTO (wektoryzacja)."""
    print("Obliczanie kolumny ROK AUTO (wektoryzacja)...")
    if POJAZDY is not None and len(POJAZDY) > 0:
        mp = POJAZDY[['AUTO','ROK']].drop_duplicates(subset=['AUTO']).set_index('AUTO')['ROK']
        df['ROK AUTO'] = df.get('POJAZD','').astype(str).map(mp).fillna("")
    else:
        df['ROK AUTO'] = ""
    print(f"Dodano kolumnę ROK AUTO z {len(df)} rekordami")
    return df

def calculate_zleceniodawca_auto(df):
    """Oblicza kolumnę Zleceniodawca auto (wektoryzacja)."""
    print("Obliczanie kolumny Zleceniodawca auto (wektoryzacja)...")
    import numpy as np
    przew = pd.to_numeric(df.get('PRZEWOŹNE', 0), errors='coerce').fillna(0)
    rok = df.get('ROK-TYDZIEN', '').astype(str)
    auto = df.get('POJAZD', '').astype(str)
    if SPEDYCJA is not None and len(SPEDYCJA) > 0:
        sp = SPEDYCJA.copy()
        sp['__key'] = sp['TYDZIEN'].astype(str) + sp['AUTO'].astype(str)
        smap = sp.drop_duplicates(subset=['__key']).set_index('__key')['SPEDYCJA']
        val = (rok + auto).map(smap)
    else:
        val = pd.Series([np.nan]*len(df))
    df['Zleceniodawca auto'] = np.where(przew == 0, val.fillna('wolne planowanie'), 'Flota obca')
    print(f"Dodano kolumnę Zleceniodawca auto z {len(df)} rekordami")
    return df

def calculate_all_formulas(df, df_klienci=None, df_harmonogram_pracy=None, df_harmonogram_N=None, use_parallel=True, n_workers=None, use_defragmentation=True):
    """ZOPTYMALIZOWANA: Wykonuje wszystkie obliczenia formuł Excel z defragmentacją DataFrame
    
    Args:
        df: DataFrame ze zleceniami
        df_klienci: DataFrame z danymi klientów (opcjonalny)
        use_parallel: Czy używać równoległego przetwarzania (domyślnie True)
        n_workers: Liczba procesów roboczych (domyślnie auto-detect)
        use_defragmentation: Czy używać defragmentacji DataFrame (domyślnie True)
    """
    import multiprocessing as mp
    import numpy as np
    from functools import partial
    import os
    import time
    
    print("🚀 OPTYMALIZACJA #5: Rozpoczynam obliczanie z defragmentacją DataFrame...")
    
    # Wczytaj wszystkie dane na początku (z przekazanymi ramkami z bazy)
    load_all_data(df_klienci=df_klienci, df_harmonogram_pracy=df_harmonogram_pracy, df_harmonogram_N=df_harmonogram_N)
    
    # Auto-detect liczby rdzeni jeśli nie podano
    if n_workers is None:
        n_workers = max(1, mp.cpu_count() - 1)  # Zostaw 1 rdzeń dla systemu
    
    print(f"💻 Dostępne rdzenie CPU: {mp.cpu_count()}, używam: {n_workers}")
    
    # Lista wszystkich funkcji obliczających w kolejności zgodnej z Book1.xlsx
    calculation_functions = [
        # Kolumny z Book1.xlsx w dokładnej kolejności
        calculate_fracht_koncowy,           # FRACHT KONCOWY
        calculate_rodzaj_pojazdu,           # Rodzaj pojazdu ⚡ PRZENIESIONE NA POCZĄTEK!
        calculate_spalanie_auto,            # SPALANIE AUTO
        calculate_cena_paliwa_auto,         # CENA PALIWA AUTO
        calculate_paliwo_auto,              # PALIWO AUTO
        calculate_spalanie_zlecenie,        # SPALANIE ZLECENIE
        calculate_cena_paliwa_zlecenie,    # CENA PALIWA ZLECENIE
        calculate_paliwo_zlecenie,         # PALIWO ZLECENIE
        calculate_adblue_cena,              # ADBLUE CENA
        calculate_adblue,                   # ADBLUE
        calculate_myto,                     # MYTO
        calculate_obsada,                   # OBSADA
        calculate_relacja,                  # Relacja
        calculate_stala_relacja,            # Stała relacja
        calculate_target_testy,             # Target TESTY
        calculate_dni_prop_poprz_rozl,     # DNI PROP. POPRZ. ROZŁ.
        calculate_dni_prop_start,          # DNI PROP. START
        calculate_dni_prop_koniec,         # DNI PROP. KONIEC
        calculate_dni_prop_pełne_dni,      # DNI PROP. PEŁNE DNI
        calculate_dni_prop_rozl,           # DNI PROP. ROZŁ.
        calculate_dni_prop_suma,           # DNI PROP. SUMA
        calculate_dni_prop_harmon,         # DNI PROP. HARMON.
        calculate_dni_prop_ilosc,          # DNI PROP. ILOŚĆ
        calculate_x_niedziela,              # x Niedziela (po wyliczeniu START/KONIEC/ILOŚĆ/HARMON)
        calculate_x_dni_ilosc,              # x Dni ilość (zależy od x Niedziela i DNI PROP.)
        calculate_x_dni_koszt,              # x Dni koszt (zależy od x Dni ilość)
        calculate_x_czas_trwania,           # x Czas trwania
        calculate_wspolczynnik_podwojnej_obsady, # Podwójna obsada  
        calculate_dni_prop_koszt,          # DNI PROP. KOSZT
        calculate_system_pracy2,            # system pracy2
        calculate_ciagłosc_systemu,        # ciągłość systemu
        calculate_leasing,                  # Leasing
        calculate_koszty_pozostale,        # KOSZTY POZOSTAŁE ✅ ZWEKTORYZOWANE
        calculate_x4,                       # x4
        calculate_koszt_auto,               # KOSZT AUTO ✅ ZWEKTORYZOWANE
        calculate_koszt_zlecenie,          # KOSZT ZLECENIE ✅ ZWEKTORYZOWANE
        calculate_marza_auto,               # MARŻA AUTO ✅ ZWEKTORYZOWANE
        calculate_marza_zlecenie,          # MARŻA ZLECENIE ✅ ZWEKTORYZOWANE
        calculate_marza_bez_leasingu,      # Marża bez leasingu
        calculate_marza_dzien_bez_leasingu, # Marża dzień bez leasingu
        calculate_koszt_ze_slownika,       # Koszt ze słownika
        calculate_promy,                    # Promy
        calculate_dodatek_gb,               # Dodatek GB
        calculate_dk4450,                   # DK4450
        calculate_czy_klient,               # CZY_KLIENT
        calculate_spedycja_sprawdzenie,     # Spedycja sprawdzenie
        calculate_spedycja_sprawdzenie_2,   # Spedycja sprawdzenie 2
        calculate_spedycja_przypisanie,     # Spedycja przypisanie
        calculate_zleceniodawca_przypisanie, # Zleceniodawca przypisanie
        # Wylicz dzień załadunku przed Spedytorem, bo Spedytor zależy od tej kolumny
        calculate_dzien_zaladunku,          # Dzień załadunku
        calculate_spedytor,                 # Spedytor
        calculate_glowny_spedytor,          # Główny spedytor
        calculate_lider,                    # Lider
        calculate_kod_zaladunku,            # Kod załadunku
        calculate_zjazdowe,                 # zjazdowe
        calculate_miejsce_zjazdu,           # miejsce zjazdu
        calculate_kod_zal,                  # KOD ZAŁ
        calculate_kod_rozladunek,           # Kod rozładunku
        calculate_kod_roz,                  # KOD ROZ
        calculate_region_pomocnicza_zaladunek, # Region pomocnicza załadunek
        calculate_region_zaladunek,         # Region załadunek
        calculate_marza_dzien,              # Marża/dzień ✅ ZWEKTORYZOWANE
        calculate_przed_klientem,           # Przed klientem
        calculate_wyswietl_w_raporcie,      # Wyświetl w raporcie
        calculate_przepinka_nowa,           # Przepinka nowa
        calculate_import,                   # Import
        calculate_spedycja_sprawdzenie_miesiac, # Spedycja sprawdzenie MIESIAC
        calculate_spedycja_przypisanie_miesiac, # Spedycja przypisanie MIESIAC
        calculate_region_poprz_rozladunek_pomocnicza, # Region poprzed. rozładunek pomocnicza
        calculate_region_poprz_rozladunek,  # Region poprzed. rozładunek
        calculate_region_rozladunek_pomocnicza, # Region rozładunek pomocnicza
        calculate_region_rozladunek,        # Region rozładunek
        calculate_dzien_rozladunek,         # Dzień rozładunku
        calculate_dzien_rozladunek_dzien_tygodnia, # Dzień rozładunku dzień tygodnia
        calculate_dzien_zaladunku_dzien_tygodnia, # Dzień załadunku dzień tygodnia
        calculate_target,                   # Target
        calculate_marza_target,             # Marża - target
        calculate_czas_trwania,             # Czas trwania
        calculate_target_czas,               # Target * Czas
        calculate_roznica_target,           # Różnica target
        calculate_tydzien_wykres,           # Tydzień wykres
        calculate_punkty_support,           # Punkty support
        calculate_punkty_zal_po_13,         # Punkty zał. po 13
        calculate_poprzednie_zlecenie,      # Poprzednie zlecenie
        calculate_nastepne_zlecenie,        # Następne zlecenie
        calculate_ile_dni_w_trasie,         # Ile dni w trasie
        calculate_liczba_aut_spedytor,      # Liczba aut SPEDYTOR
        calculate_liczba_aut_lider,         # Liczba aut LIDER
        calculate_czy_liczyc_target,       # Czy liczyć target? (NA KOŃCU – po wszystkich normalizacjach)
        calculate_aktualny_koszt_leasingu_per_auto, # Aktualny koszt leasingu per auto
        calculate_rzeczywisty_koszt_leasingu_per_auto, # Rzeczywisty koszt leasingu per auto
        calculate_liczba_zlecen_per_spedytor, # Liczba zleceń per spedytor
        # Funkcje sprawdzające - na końcu po obliczeniu wszystkich kolumn
        calculate_x1,                       # x1
        calculate_fracht_sprawdzenie,       # FRACHT sprawdzenie
        calculate_marza_sprawdzenie,        # MARŻA sprawdzenie
        calculate_bez_frachtu_sprawdzenie,  # BEZ FRACHTU sprawdzenie
        calculate_daty_sprawdzenie,         # DATY sprawdzenie
        calculate_ujemne_koszty_sprawdzenie, # UJEMNE KOSZTY sprawdzenie
        calculate_koszt_dniowki_znormalizowany, # Koszt dniówki znormalizowany
        calculate_marza_znormalizowana,     # Marża znormalizowana
        calculate_marza_znormalizowana_bez_leasingu, # Marża znormalizowana bez leasingu
        calculate_marza_per_zlecenie_finalna, # Marża per zlecenie finalna
        calculate_target_miesiac,           # Target miesiac (po wyliczeniu marż)
        calculate_ostatni_dzien_poprzedniego_tygodnia, # Ostatni dzień poprzedniego tygodnia
        calculate_leasing2,                 # Leasing2
        calculate_x_marza,                  # x Marża
        calculate_po_kliencie,              # Po kliencie
        calculate_zleceniodawca_kolko,      # Zleceniodawca kolko
        calculate_trasa_kolko,              # Trasa kolko
        calculate_typ_klienta_kolko,        # Typ klienta kolko
        calculate_korytarz,                 # Korytarz
        # Dodatkowe funkcje które mogą być potrzebne
        calculate_czas_oczekiwania,
        calculate_marka_auto,
        calculate_rok_auto,
        calculate_zleceniodawca_auto,
    ]
    
    start_time = time.time()
    
    # NOWA OPTYMALIZACJA: Defragmentacja DataFrame
    if use_defragmentation and len(df) > 1000:
        print("🧩 OPTYMALIZACJA #5: Używam defragmentacji DataFrame (grupowanie kolumn)")
        df = _process_with_defragmentation(df, calculation_functions)
    else:
        # Standardowe przetwarzanie
        if not use_parallel or len(df) < 1000 or n_workers == 1:
            print("📊 Używam sekwencyjnego przetwarzania (mały dataset lub wyłączone)")
            for func in calculation_functions:
                df = func(df)
        else:
            print(f"⚡ Używam równoległego przetwarzania z {n_workers} procesami")
            df = _process_parallel(df, calculation_functions, n_workers)
    
    total_time = time.time() - start_time
    print(f"✅ Wszystkie obliczenia zostały zakończone w {total_time:.2f}s")
    return df

def _process_with_defragmentation(df, calculation_functions):
    """OPTYMALIZACJA #5: Przetwarzanie z defragmentacją DataFrame"""
    import time
    import pandas as pd
    
    print("🧩 DEFRAGMENTACJA: Grupowanie obliczeń w batche...")
    
    # BATCH_SIZE - ile funkcji przetwarzamy w jednej grupie
    BATCH_SIZE = 10
    
    # Podziel funkcje na batche
    batches = []
    for i in range(0, len(calculation_functions), BATCH_SIZE):
        batch = calculation_functions[i:i + BATCH_SIZE]
        batches.append(batch)
    
    print(f"🔢 Podzielono {len(calculation_functions)} funkcji na {len(batches)} batchy po {BATCH_SIZE} funkcji")
    
    total_start = time.time()
    
    # Przetwórz każdy batch
    for batch_num, batch in enumerate(batches, 1):
        batch_start = time.time()
        print(f"📦 BATCH {batch_num}/{len(batches)}: Przetwarzam {len(batch)} funkcji...")
        
        # Zbierz wszystkie zmiany w tym batchu
        original_df = df.copy()  # Kopia dla każdego batchu
        
        # Wykonaj funkcje w batchu na tymczasowym DataFrame
        temp_df = original_df.copy()
        for func in batch:
            func_name = func.__name__.replace('calculate_', '')
            print(f"  🔧 {func_name}")
            
            # Wykonaj funkcję na tymczasowym DataFrame
            temp_df = func(temp_df)
        
        # DEFRAGMENTACJA: Zachowaj WSZYSTKIE zmiany z batcha
        # To gwarantuje, że także NADPISANE istniejące kolumny trafią do wyniku
        df = temp_df.copy()
        batch_time = time.time() - batch_start
        # Informacyjnie: liczba nowych kolumn w tym batchu
        new_cols_count = sum(1 for c in df.columns if c not in original_df.columns)
        print(f"✅ BATCH {batch_num}: Dodano/zmieniono kolumny w {batch_time:.2f}s (nowe: {new_cols_count})")
        
        # DEFRAGMENTACJA: Skopiuj DataFrame aby ograniczyć fragmentację
        if batch_num % 3 == 0:  # Co 3 batche
            print(f"🔄 DEFRAGMENTACJA: Kopiuję DataFrame (batch {batch_num})")
            df = df.copy()
    
    total_time = time.time() - total_start
    print(f"🎯 DEFRAGMENTACJA: Zakończono w {total_time:.2f}s")
    
    return df

def _process_parallel(df, calculation_functions, n_workers):
    """NAPRAWIONA: Pomocnicza funkcja do równoległego przetwarzania DataFrame"""
    import multiprocessing as mp
    import numpy as np
    import time
    
    print(f"🔄 UWAGA: Równoległe przetwarzanie wymaga dodatkowej konfiguracji dla globalnych zmiennych")
    print(f"⚠️ TYMCZASOWO: Używam sekwencyjnego przetwarzania dla stabilności")
    
    # PROBLEM: Globalne zmienne nie są dostępne w procesach potomnych
    # ROZWIĄZANIE TYMCZASOWE: Użyj sekwencyjnego przetwarzania
    
    start_time = time.time()
    
    print("📊 Wykonywanie wszystkich funkcji sekwencyjnie (bezpieczne)...")
    for i, func in enumerate(calculation_functions, 1):
        print(f"  📋 [{i}/{len(calculation_functions)}] {func.__name__}")
        df = func(df)
    
    total_time = time.time() - start_time
    print(f"🎯 Całkowity czas przetwarzania: {total_time:.2f}s")
    
    return df

def safe_divide(numerator, denominator, default=0):
    """Bezpieczne dzielenie z obsługą błędów"""
    try:
        if denominator == 0 or pd.isna(denominator):
            return default
        return numerator / denominator
    except:
        return default

def safe_multiply(a, b, default=0):
    """Bezpieczne mnożenie z obsługą błędów"""
    try:
        if pd.isna(a) or pd.isna(b):
            return default
        return a * b
    except:
        return default

def safe_add(a, b, default=0):
    """Bezpieczne dodawanie z obsługą błędów"""
    try:
        if pd.isna(a) and pd.isna(b):
            return default
        if pd.isna(a):
            return b
        if pd.isna(b):
            return a
        return a + b
    except:
        return default

def safe_float(value, default=0):
    """Bezpieczna konwersja na float z obsługą błędów"""
    try:
        if value == '' or pd.isna(value):
            return default
        return float(value)
    except:
        return default 

def calculate_czas_oczekiwania(df):
    """Oblicza kolumnę Czas oczekiwania na podstawie formuły Excel (wektorowo)."""
    print("Obliczanie kolumny Czas oczekiwania...")
    poj = df['POJAZD'].astype(str)
    przep = df['Przepinka nowa'].astype(str)
    przep_next = df['Przepinka nowa'].shift(+1).astype(str)
    same_next = poj.shift(+1).eq(poj)

    # Koniec bieżącego zlecenia
    end = df['Dostarczenie rzeczywiste'].where(pd.notna(df['Dostarczenie rzeczywiste']), df['Dostarczenie'])
    end = pd.to_datetime(end , errors='coerce')

    # Podjęcie kolejnego zlecenia
    podj_next = df['Podjęcie rzeczywiste'].shift(+1)
    podj_next = podj_next.where(pd.notna(podj_next), df['Podjęcie'].shift(+1))
    podj_next = pd.to_datetime(podj_next, errors='coerce')

    cond = (poj != "") & (przep != 'przepinka') & same_next & (przep_next != 'przepinka') & end.notna() & podj_next.notna()
    roznica = (podj_next - end).dt.total_seconds() / 3600.0
    vals = roznica.where(cond)  # NaN gdy warunek niespełniony
    # vals = vals.mask(vals <= 0, 0)  # dla spełnionych warunków i ujemnych/zerowych -> 0
    # Zwracamy wartość liczbową (dni) lub NaN, aby kolumna pozostała liczbowa
    df['Czas oczekiwania'] = pd.to_numeric(vals, errors='coerce')
    print(f"Dodano kolumnę Czas oczekiwania z {len(df)} rekordami")
    return df

def calculate_spedytor(df):
    """Oblicza kolumnę Spedytor (wektoryzacja)."""
    print("Obliczanie kolumny Spedytor (wektoryzacja)...")
    import numpy as np
    dz = pd.to_datetime(df.get('Dzień załadunku', pd.NaT), errors='coerce')
    nr = df.get('Nr pom. ciągnika', '').astype(str)
    op_op = df.get('Opiekun operacyjny', '').astype(str)
    prj = df.get('Przyjmujący zlecenie (opiekun)', '').astype(str)
    zpa = df.get('Zleceniodawca przypisanie', '').astype(str)
    op_sp = df.get('Opiekun spedycyjny', '').astype(str)
    date_cut = pd.Timestamp('2024-12-23')
    c1 = (dz.notna()) & (dz >= date_cut) & (nr.str.len() > 1)
    c2 = (prj != '') & ((zpa == 'Klient - Transporeon') | (prj == 'Buga Artem'))
    c3 = (op_sp != '')
    df['Spedytor'] = np.select([c1, c2, c3], [op_op, prj, op_sp], default='BRAK SPEDYTORA')
    print(f"Dodano kolumnę Spedytor z {len(df)} rekordami")
    return df

def calculate_lider(df):
    """Oblicza kolumnę Lider (wektoryzacja)."""
    print("Obliczanie kolumny Lider (wektoryzacja)...")
    import numpy as np
    sp = df.get('Spedytor', '').astype(str)
    tydz = df.get('ROK-TYDZIEN', '').astype(str)
    gl = df.get('Główny spedytor', '').astype(str)
    if LIDERZY is not None and len(LIDERZY) > 0:
        lid = LIDERZY.copy()
        lid['__key'] = lid['SPEDYTOR'].astype(str) + lid['TYDZIEŃ'].astype(str)
        lmap = lid.drop_duplicates(subset=['__key']).set_index('__key')['LIDER']
        lid2 = lid.copy()
        lid2['__key2'] = lid2['SPEDYTOR'].astype(str) + lid2['TYDZIEŃ'].astype(str)
        lmap2 = lid2.drop_duplicates(subset=['__key2']).set_index('__key2')['LIDER']
    else:
        lmap = pd.Series(dtype=object)
        lmap2 = pd.Series(dtype=object)
    v1 = (sp + tydz).map(lmap)
    v2 = (gl + tydz).map(lmap2)
    df['Lider'] = np.where(v1.notna(), v1.astype(str), np.where(v2.notna(), v2.astype(str), 'dispo'))
    print(f"Dodano kolumnę Lider z {len(df)} rekordami")
    return df

def calculate_kod_zaladunku(df):
    """Oblicza kolumnę Kod załadunku (wektoryzacja)."""
    print("Obliczanie kolumny Kod załadunku (wektoryzacja)...")
    kt = df.get('Kod trasy', '').fillna('').astype(str)
    out = kt.where(kt != '', '').str[:4]
    df['Kod załadunku'] = out.where(kt != '', '')
    print(f"Dodano kolumnę Kod załadunku z {len(df)} rekordami")
    return df

def calculate_kod_zal(df):
    """Oblicza kolumnę KOD ZAŁ (wektoryzacja)."""
    print("Obliczanie kolumny KOD ZAŁ (wektoryzacja)...")
    kz = df.get('Kod załadunku', '').fillna('').astype(str)
    df['KOD ZAŁ'] = kz.where(kz.str.len() >= 2, '').str[-2:]
    print(f"Dodano kolumnę KOD ZAŁ z {len(df)} rekordami")
    return df

def calculate_kod_rozladunek(df):
    """Oblicza kolumnę Kod rozładunku (wektoryzacja)."""
    print("Obliczanie kolumny Kod rozładunku (wektoryzacja)...")
    kt = df.get('Kod trasy', '').fillna('').astype(str)
    df['Kod rozładunku'] = kt.where(kt.str.len() >= 4, '').str[-4:]
    print(f"Dodano kolumnę Kod rozładunku z {len(df)} rekordami")
    return df

def calculate_kod_roz(df):
    """Oblicza kolumnę KOD ROZ (wektoryzacja)."""
    print("Obliczanie kolumny KOD ROZ (wektoryzacja)...")
    kr = df.get('Kod rozładunku','').fillna('').astype(str)
    df['KOD ROZ'] = kr.where(kr.str.len() >= 2, '').str[-2:]
    print(f"Dodano kolumnę KOD ROZ z {len(df)} rekordami")
    return df

def calculate_region_pomocnicza_zaladunek(df):
    """Oblicza kolumnę Region pomocnicza załadunek (wektoryzacja)."""
    print("Obliczanie kolumny Region pomocnicza załadunek (wektoryzacja)...")
    import numpy as np
    kt = df.get('Kod trasy','').fillna('').astype(str)
    right4 = kt.str[:4]
    left2 = right4.str[:2]
    left3 = right4.str[:3]
    left4 = right4
    cond_a = left2.isin(["ES","FR","GB","AT","CZ","DE"]) & right4.ne("")
    cond_b = left2.isin(["IT","PL","SI"]) & right4.ne("")
    df['Region pomocnicza załadunek'] = np.select([cond_a, cond_b, right4.ne("")], [left4, left3, left2], default="")
    print(f"Dodano kolumnę Region pomocnicza załadunek z {len(df)} rekordami")
    return df

def calculate_region_zaladunek(df):
    """Oblicza kolumnę Region załadunek (wektoryzacja)."""
    print("Obliczanie kolumny Region załadunek (wektoryzacja)...")
    if SLOWNIK_ZLECEN is not None and not SLOWNIK_ZLECEN.empty and 'ZLECENIE' in SLOWNIK_ZLECEN and 'rozł.' in SLOWNIK_ZLECEN.columns:
        sl_map = SLOWNIK_ZLECEN.drop_duplicates(subset=['ZLECENIE']).set_index('ZLECENIE')['rozł.']
    else:
        sl_map = pd.Series(dtype=object)
    if REGIONY is not None and not REGIONY.empty and 'KOD' in REGIONY and 'REGION' in REGIONY:
        reg_map = REGIONY.drop_duplicates(subset=['KOD']).set_index('KOD')['REGION']
    else:
        reg_map = pd.Series(dtype=object)
    prim = df.get('Nr pełny','').astype(str).map(sl_map).fillna('')
    fb = df.get('Region pomocnicza załadunek','').astype(str).map(reg_map).fillna('')
    df['Region załadunek'] = prim.where(prim.astype(str) != '', fb)
    print(f"Dodano kolumnę Region załadunek z {len(df)} rekordami")
    return df

def calculate_marza_dzien(df):
    """ZOPTYMALIZOWANA: Oblicza kolumnę Marża/dzień za pomocą operacji wektorowych"""
    print("🚀 OPTYMALIZACJA: Obliczanie kolumny Marża/dzień (wektoryzacja)...")
    
    # WEKTORYZACJA: Przygotuj kolumny z bezpieczną konwersją
    for col in ['MARŻA ZLECENIE', 'DNI PROP. ILOŚĆ']:
        if col not in df.columns:
            df[col] = 0 if col == 'MARŻA ZLECENIE' else 1
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0 if col == 'MARŻA ZLECENIE' else 1)
    
    # WEKTORYZACJA: Utwórz dzielnik - jeśli DNI PROP. ILOŚĆ > 1, użyj tej wartości, inaczej 1
    import numpy as np
    dzielnik = np.where(df['DNI PROP. ILOŚĆ'] > 1, df['DNI PROP. ILOŚĆ'], 1)
    
    # WEKTORYZACJA: Bezpieczne dzielenie wektorowe
    df['Marża/dzień'] = np.where(dzielnik != 0, df['MARŻA ZLECENIE'] / dzielnik, df['MARŻA ZLECENIE'])
    
    print(f"✅ OPTYMALIZACJA: Dodano kolumnę Marża/dzień z {len(df)} rekordami (wektoryzacja)")
    return df

def calculate_przed_klientem(df):
    """Oblicza kolumnę Przed klientem (wektorowo; -1 w obrębie tego samego pojazdu)."""
    print("Obliczanie kolumny Przed klientem (wektoryzacja)...")
    import numpy as np
    poj = df['POJAZD'].astype(str)
    curr_assign = df['Zleceniodawca przypisanie'].astype(str)
    # Poprzednia wartość przypisania klienta w obrębie tego samego pojazdu
    prev_assign = df.groupby('POJAZD')['Zleceniodawca przypisanie'].shift(1).astype(str)
    # Poprzednia wartość kolumny "Stała relacja" (to jest dawny "BR")
    prev_stala = df.groupby('POJAZD')['Stała relacja'].shift(1).astype(str)
    not_blocked = ~curr_assign.isin(["OSKAR", "Klient bezpośredni", "Targi"])
    prev_ok = prev_assign.isin(["Klient", "Targi", "Klient bezpośredni"]) | (prev_stala.str.upper() == "TAK")
    out = np.where(not_blocked & prev_ok, "TAK", "")
    df['Przed klientem'] = out
    print(f"Dodano kolumnę Przed klientem z {len(df)} rekordami")
    return df

def calculate_wyswietl_w_raporcie(df):
    """Oblicza kolumnę Wyświetl w raporcie (wektorowo via XLOOKUP Słownik[B]->Słownik[A])."""
    print("Obliczanie kolumny Wyświetl w raporcie (wektoryzacja)...")
    # Użyj globalnej zmiennej SLOWNIK_ARKUSZ
    if SLOWNIK_ARKUSZ is not None and len(SLOWNIK_ARKUSZ) > 0:
        print(f"Używam dane słownika z {len(SLOWNIK_ARKUSZ)} rekordami")
        # map: B -> A
        try:
            map_df = SLOWNIK_ARKUSZ.iloc[:, [1, 0]].copy()
            map_df.columns = ['ROK-TYDZIEN', 'WARTOSC']
            merged = (
                df[['ROK-TYDZIEN']]
                .merge(map_df, on='ROK-TYDZIEN', how='left')
                .drop(columns=['ROK-TYDZIEN'])
            )
            df['Wyświetl w raporcie'] = merged['WARTOSC'].fillna("")
        except Exception:
            # Bezpieczny fallback na pustą kolumnę, jeśli struktura SŁOWNIK jest inna
            df['Wyświetl w raporcie'] = ""
    else:
        print("Brak danych słownika - używam pustych wartości")
        df['Wyświetl w raporcie'] = ""
    print(f"Dodano kolumnę Wyświetl w raporcie z {len(df)} rekordami")
    return df

def calculate_przepinka_nowa(df):
    """Oblicza kolumnę Przepinka nowa (wektoryzacja)."""
    print("Obliczanie kolumny Przepinka nowa (wektoryzacja)...")
    import numpy as np
    pocz = pd.to_numeric(df.get('POCZATEK', 0), errors='coerce').fillna(0)
    base = df.get('PRZEPINKA', '').astype(str)
    mask = (pocz > 45600) & (pocz <= 45627)
    df['Przepinka nowa'] = np.where(mask, 'przepinka', base)
    print(f"Dodano kolumnę Przepinka nowa z {len(df)} rekordami")
    return df

def calculate_import(df):
    """Oblicza kolumnę Import (wektorowo)."""
    print("Obliczanie kolumny Import (wektoryzacja)...")
    import numpy as np
    oskar = df['OSKAR'].astype(str)
    kraj = df['Roz. kraj'].astype(str)
    kodp = df['Roz. kod pocztowy'].astype(str)
    kodr = df['Kod rozładunku'].astype(str)
    warunek = (oskar != "OSKAR") & ((kraj.eq("PL") & kodp.str.startswith('6')) | (kodr.isin(["DE10","DE11","DE12","DE13","DE14","DE15"])))
    df['Import'] = np.where(warunek, "import", "bez importu")
    print(f"Dodano kolumnę Import z {len(df)} rekordami")
    return df

def calculate_rodzaj_pojazdu(df):
    """Oblicza kolumnę Rodzaj pojazdu (wektoryzacja)."""
    print("Obliczanie kolumny Rodzaj pojazdu (wektoryzacja)...")
    import numpy as np
    nr = df.get('Nr pom. ciągnika', pd.Series([None]*len(df))).astype(str).fillna("")
    cond_c = nr.str.startswith('C', na=False)
    cond_z = nr.str.startswith('Z', na=False)
    df['Rodzaj pojazdu'] = np.select([cond_c, cond_z], ['Flota własna','Flota kontraktowa'], default='Flota obca')
    print(f"Dodano kolumnę Rodzaj pojazdu z {len(df)} rekordami")
    return df

def calculate_spedycja_sprawdzenie_miesiac(df):
    """Oblicza kolumnę Spedycja sprawdzenie MIESIAC (wektorowo)."""
    print("Obliczanie kolumny Spedycja sprawdzenie MIESIAC (wektoryzacja)...")
    import numpy as np
    poj = df['POJAZD'].astype(str)
    zle = df['Zleceniodawca'].astype(str)
    out = np.where(zle.isin(["L.I.T. SPEDITIONS GMBH", "LIT"]), "LIT",
          np.where(zle.eq("HEGELMANN - PL"), "HEGELMANN",
          np.where(poj != "", "wolne planowanie", "Flota obca")))
    df['Spedycja sprawdzenie MIESIAC'] = out
    print(f"Dodano kolumnę Spedycja sprawdzenie MIESIAC z {len(df)} rekordami")
    return df

def calculate_spedycja_przypisanie_miesiac(df):
    """Oblicza kolumnę Spedycja przypisanie MIESIAC (wektorowo; uproszczona zgodnie z wcześniejszą logiką)."""
    print("Obliczanie kolumny Spedycja przypisanie MIESIAC (wektoryzacja)...")
    import numpy as np
    nr = df['Nr pom. ciągnika'].astype(str)
    df['Spedycja przypisanie MIESIAC'] = np.where(nr.str.startswith('C'), "wolne planowanie", "Flota obca")
    print(f"Dodano kolumnę Spedycja przypisanie MIESIAC z {len(df)} rekordami")
    return df

def calculate_region_poprz_rozladunek_pomocnicza(df):
    """Oblicza kolumnę Region poprzed. rozładunek pomocnicza (wektoryzacja)."""
    print("Obliczanie kolumny Region poprzed. rozładunek pomocnicza (wektoryzacja)...")
    import numpy as np
    # Poprzednie zlecenie dla tego samego pojazdu = wiersz +1 w obrębie grupy POJAZD (dane sortowane)
    prev_kod_trasy = df.groupby('POJAZD')['Kod trasy'].shift(-1)
    right4 = prev_kod_trasy.fillna("").astype(str).str[-4:]
    left2 = right4.str[:2]
    left3 = right4.str[:3]
    left4 = right4
    cond_a = left2.isin(["ES", "FR", "GB", "AT", "CZ", "DE"]) & right4.ne("")
    cond_b = left2.isin(["IT", "PL", "SI"]) & right4.ne("")
    result = np.select([cond_a, cond_b, right4.ne("")], [left4, left3, left2], default="")
    df['Region poprzed. rozładunek pomocnicza'] = result
    print(f"Dodano kolumnę Region poprzed. rozładunek pomocnicza z {len(df)} rekordami")
    return df

def calculate_region_poprz_rozladunek(df):
    """Oblicza kolumnę Region poprzed. rozładunek (wektoryzacja z fallbackiem na słowniki)."""
    print("Obliczanie kolumny Region poprzed. rozładunek (wektoryzacja)...")
    # mapy słownikowe (mogą być puste)
    if SLOWNIK_ZLECEN is not None and not SLOWNIK_ZLECEN.empty and 'ZLECENIE' in SLOWNIK_ZLECEN and 'poprz. rozł.' in SLOWNIK_ZLECEN:
        z_to_poprz = SLOWNIK_ZLECEN.drop_duplicates(subset=['ZLECENIE']).set_index('ZLECENIE')['poprz. rozł.']
    else:
        z_to_poprz = pd.Series(dtype=object)
    if REGIONY is not None and not REGIONY.empty and 'KOD' in REGIONY and 'REGION' in REGIONY:
        kod_to_region = REGIONY.drop_duplicates(subset=['KOD']).set_index('KOD')['REGION']
    else:
        kod_to_region = pd.Series(dtype=object)
    prim = df['Nr pełny'].map(z_to_poprz).fillna('')
    fallback = df['Region poprzed. rozładunek pomocnicza'].map(kod_to_region).fillna('')
    df['Region poprzed. rozładunek'] = prim.where(prim.astype(str) != '', fallback)
    print(f"Dodano kolumnę Region poprzed. rozładunek z {len(df)} rekordami")
    return df

def calculate_region_rozladunek_pomocnicza(df):
    """Oblicza kolumnę Region rozładunek pomocnicza (wektoryzacja)."""
    print("Obliczanie kolumny Region rozładunek pomocnicza (wektoryzacja)...")
    import numpy as np
    kod = df['Kod trasy'].astype(str)
    right4 = kod.str[-4:]
    left2 = right4.str[:2]
    left3 = right4.str[:3]
    left4 = right4
    cond_a = left2.isin(["ES", "FR", "GB", "AT", "CZ", "DE"]) & right4.ne("")
    cond_b = left2.isin(["IT", "PL", "SI"]) & right4.ne("")
    result = np.select([cond_a, cond_b, right4.ne("")], [left4, left3, left2], default="")
    df['Region rozładunek pomocnicza'] = result
    print(f"Dodano kolumnę Region rozładunek pomocnicza z {len(df)} rekordami")
    return df

def calculate_region_rozladunek(df):
    """Oblicza kolumnę Region rozładunek (wektoryzacja z fallbackiem na słowniki)."""
    print("Obliczanie kolumny Region rozładunek (wektoryzacja)...")
    if SLOWNIK_ZLECEN is not None and not SLOWNIK_ZLECEN.empty and 'ZLECENIE' in SLOWNIK_ZLECEN and 'zał.' in SLOWNIK_ZLECEN:
        z_to_zal = SLOWNIK_ZLECEN.drop_duplicates(subset=['ZLECENIE']).set_index('ZLECENIE')['zał.']
    else:
        z_to_zal = pd.Series(dtype=object)
    if REGIONY is not None and not REGIONY.empty and 'KOD' in REGIONY and 'REGION' in REGIONY:
        kod_to_region = REGIONY.drop_duplicates(subset=['KOD']).set_index('KOD')['REGION']
    else:
        kod_to_region = pd.Series(dtype=object)
    prim = df['Nr pełny'].map(z_to_zal).fillna('')
    fallback = df['Region rozładunek pomocnicza'].map(kod_to_region).fillna('')
    df['Region rozładunek'] = prim.where(prim.astype(str) != '', fallback)
    print(f"Dodano kolumnę Region rozładunek z {len(df)} rekordami")
    return df

def calculate_dzien_rozladunek(df):
    """Oblicza kolumnę Dzień rozładunku (wektoryzacja: normalizacja daty)."""
    print("Obliczanie kolumny Dzień rozładunku (wektoryzacja)...")
    # zachowaj puste ciągi jak wcześniej: jeśli brak daty, zwracamy ""
    ser = pd.to_datetime(df['KONIEC'], errors='coerce').dt.normalize()
    val = ser.where(ser.notna(), "")
    df['Dzień rozładunku'] = val
    print(f"Dodano kolumnę Dzień rozładunku z {len(df)} rekordami")
    return df

def calculate_dzien_zaladunku(df):
    """Oblicza kolumnę Dzień załadunku (wektoryzacja: normalizacja daty)."""
    print("Obliczanie kolumny Dzień załadunku (wektoryzacja)...")
    ser = pd.to_datetime(df['POCZATEK'], errors='coerce').dt.normalize()
    df['Dzień załadunku'] = ser.where(ser.notna(), "")
    return df

def calculate_dzien_rozladunek_dzien_tygodnia(df):
    """Oblicza kolumnę Dzień rozładunku dzień tygodnia (wektoryzacja)."""
    names = {0:'Poniedziałek',1:'Wtorek',2:'Środa',3:'Czwartek',4:'Piątek',5:'Sobota',6:'Niedziela'}
    ser = pd.to_datetime(df['Dzień rozładunku'], errors='coerce').dt.weekday.map(names).fillna("")
    df['Dzień rozładunku dzień tygodnia'] = ser
    return df

def calculate_dzien_zaladunku_dzien_tygodnia(df):
    """Oblicza kolumnę Dzień załadunku dzień tygodnia (wektoryzacja)."""
    names = {0:'Poniedziałek',1:'Wtorek',2:'Środa',3:'Czwartek',4:'Piątek',5:'Sobota',6:'Niedziela'}
    ser = pd.to_datetime(df['Dzień załadunku'], errors='coerce').dt.weekday.map(names).fillna("")
    df['Dzień załadunku dzień tygodnia'] = ser
    return df

def calculate_target(df):
    """Oblicza kolumnę Target (wektoryzacja) na podstawie macierzy Target_G_W / Target_K.
    - 'Giełda' lub 'Współpraca' → Target_G_W; 'Klient bezpośredni...' → Target_K; inaczej "".
    - Klucze: wiersz = `Region załadunek`, kolumna = `Region rozładunek`.
    - Jeśli któryś region zaczyna się od 'GB' → "".
    """
    print("Obliczanie kolumny Target (wektoryzacja)...")
    import numpy as np

    zpa = df['Zleceniodawca przypisanie'].astype(str)
    r_row = df['Region załadunek'].astype(str).str.strip()
    r_col = df['Region rozładunek'].astype(str).str.strip()

    mask_gb = r_row.str.startswith('GB') | r_col.str.startswith('GB')
    mask_gw = zpa.isin(['Giełda', 'Współpraca'])
    mask_k = zpa.str.startswith('Klient bezpośredni')

    # Przygotuj mapy (long) dla obu macierzy
    def melt_matrix(mat: pd.DataFrame) -> pd.DataFrame:
        if mat is None or len(mat) == 0:
            return pd.DataFrame(columns=['ROW','COL','VAL'])
        tmp = mat.copy()
        # zapewnij istnienie kolumny ROW niezależnie od nazwy indeksu
        tmp['ROW'] = tmp.index.astype(str)
        tmp = tmp.reset_index(drop=True)
        long = tmp.melt(id_vars=['ROW'], var_name='COL', value_name='VAL')
        long['ROW'] = long['ROW'].astype(str).str.strip()
        long['COL'] = long['COL'].astype(str).str.strip()
        return long

    long_gw = melt_matrix(TARGET_G_W)
    long_k = melt_matrix(TARGET_K)

    # Merge dla GW
    out = pd.Series(np.nan, index=df.index, dtype=float)
    if not long_gw.empty:
        gw_df = df.loc[mask_gw & ~mask_gb, ['Region załadunek','Region rozładunek']].copy()
        gw_df.columns = ['ROW','COL']
        gw_join = gw_df.merge(long_gw, on=['ROW','COL'], how='left')
        gw_vals = pd.to_numeric(gw_join['VAL'], errors='coerce')
        out.loc[gw_df.index] = gw_vals.values

    # Merge dla K
    if not long_k.empty:
        k_df = df.loc[mask_k & ~mask_gb, ['Region załadunek','Region rozładunek']].copy()
        k_df.columns = ['ROW','COL']
        k_join = k_df.merge(long_k, on=['ROW','COL'], how='left')
        k_vals = pd.to_numeric(k_join['VAL'], errors='coerce')
        out.loc[k_df.index] = k_vals.values

    df['Target'] = out
    return df

def calculate_marza_target(df):
    """Oblicza kolumnę Marża - target (wektoryzacja)."""
    import numpy as np
    t_raw = df.get('Target', '')
    t_num = pd.to_numeric(t_raw, errors='coerce')
    marza_dzien = pd.to_numeric(df.get('Marża/dzień', 0), errors='coerce').fillna(0)
    valid = t_raw.astype(str).ne('') & t_num.notna()
    # Liczba lub NaN (zamiast pustego stringa), by zachować typ liczbowy
    df['Marża - target'] = np.where(valid, marza_dzien - t_num, np.nan)
    return df

def calculate_czas_trwania(df):
    """Oblicza kolumnę Czas trwania (wektoryzacja)."""
    import numpy as np
    dni = pd.to_numeric(df.get('DNI PROP. ILOŚĆ', 1), errors='coerce').fillna(1)
    df['Czas trwania'] = np.where(dni > 1, dni, 1)
    return df

def calculate_target_czas(df):
    """Oblicza kolumnę Target * Czas (wektoryzacja)."""
    import numpy as np
    t_raw = df.get('Target', '')
    t_num = pd.to_numeric(t_raw, errors='coerce')
    czas = pd.to_numeric(df.get('Czas trwania', 1), errors='coerce').fillna(1)
    valid = t_raw.astype(str).ne('') & t_num.notna()
    # Liczba lub NaN (zamiast pustego stringa), by zachować typ liczbowy
    df['Target * Czas'] = np.where(valid, t_num * czas, np.nan)
    print(f"Dodano kolumnę Target * Czas z {len(df)} rekordami")
    return df

def calculate_roznica_target(df):
    """Oblicza kolumnę Różnica target (wektoryzacja)."""
    import numpy as np
    tc_raw = df.get('Target * Czas', np.nan)
    tc_num = pd.to_numeric(tc_raw, errors='coerce')
    marza = pd.to_numeric(df.get('MARŻA ZLECENIE', 0), errors='coerce').fillna(0)
    valid = tc_raw.astype(str).ne('') & tc_num.notna()
    # Liczba lub NaN (zamiast pustego stringa), by zachować typ liczbowy
    df['Różnica target'] = np.where(valid, marza - tc_num, np.nan)
    print(f"Dodano kolumnę Różnica target z {len(df)} rekordami")
    return df

def calculate_tydzien_wykres(df):
    """Oblicza kolumnę Tydzień wykres (wektoryzacja)."""
    print("Obliczanie kolumny Tydzień wykres (wektoryzacja)...")
    df['Tydzień wykres'] = df.get('ROK-TYDZIEN', '')
    print(f"Dodano kolumnę Tydzień wykres z {len(df)} rekordami")
    return df

def calculate_punkty_support(df):
    """Oblicza kolumnę Punkty support (wektoryzacja)."""
    print("Obliczanie kolumny Punkty support (wektoryzacja)...")
    import numpy as np
    przed = df.get('Przed klientem', '').astype(str)
    # Km puste wg. mapy z poprzedniego wiersza w obrębie tego samego POJAZD
    poj = df['POJAZD'].astype(str)
    km_curr = pd.to_numeric(df.get('Km puste wg. mapy', 0), errors='coerce').fillna(0)
    km_prev_same = km_curr.shift(1).where(poj.shift(1).eq(poj), np.nan)
    km_ref = km_prev_same.fillna(0)
    factor = np.where(km_ref <= 50, 1.5, np.where(km_ref <= 100, 1.0, 0.5))
    df['Punkty support'] = np.where(przed.eq('TAK'), 1, 0) * factor
    print(f"Dodano kolumnę Punkty support z {len(df)} rekordami")
    return df

def calculate_punkty_zal_po_13(df):
    """Oblicza kolumnę Punkty zał. po 13 na podstawie formuły Excel (wektorowo)."""
    print("Obliczanie kolumny Punkty zał. po 13...")
    # Przygotuj indeks następnego wiersza w grupie pojazdu
    poj = df['POJAZD'].astype(str)
    at = pd.to_datetime(df['POCZATEK'], errors='coerce')
    au_next = pd.to_datetime(df['KONIEC'].shift(-1).where(poj.shift(-1).eq(poj)), errors='coerce')

    same_day = (at.dt.date == au_next.dt.date)
    frac = (at.dt.hour/24) + (at.dt.minute/1440) + (at.dt.second/86400)
    frac_next = (au_next.dt.hour/24) + (au_next.dt.minute/1440) + (au_next.dt.second/86400)
    cond = same_day & (frac > (13/24)) & (frac_next > (13/24))
    df['Punkty zał. po 13'] = cond.astype(int)
    print(f"Dodano kolumnę Punkty zał. po 13 z {len(df)} rekordami")
    return df

def calculate_poprzednie_zlecenie(df):
    """Zwraca 'Ref. przewoźnika *' z wiersza index+1, jeśli ten sam 'Nr pom. ciągnika'."""
    print("Obliczanie kolumny Poprzednie zlecenie...")
    import numpy as np

    nr_cur = df['Nr pom. ciągnika'].astype(str)
    nr_next = df['Nr pom. ciągnika'].shift(-1).astype(str)
    ref_next = df['Ref. przewoźnika *'].shift(-1)

    mask = (nr_cur != "") & (nr_cur == nr_next)
    df['Poprzednie zlecenie'] = np.where(mask, ref_next.fillna(""), "")

    print(f"Dodano kolumnę Poprzednie zlecenie z {len(df)} rekordami")
    return df

def calculate_nastepne_zlecenie(df):
    """Zwraca 'Ref. przewoźnika *' z wiersza index-1, jeśli ten sam 'Nr pom. ciągnika'."""
    print("Obliczanie kolumny Następne zlecenie...")
    import numpy as np

    nr_cur = df['Nr pom. ciągnika'].astype(str)
    nr_prev = df['Nr pom. ciągnika'].shift(1).astype(str)
    ref_prev = df['Ref. przewoźnika *'].shift(1)

    mask = (nr_cur != "") & (nr_cur == nr_prev)
    df['Następne zlecenie'] = np.where(mask, ref_prev.fillna(""), "")

    print(f"Dodano kolumnę Następne zlecenie z {len(df)} rekordami")
    return df

def calculate_ile_dni_w_trasie(df):
    """Oblicza kolumnę Ile dni w trasie na podstawie formuły Excel"""
    print("Obliczanie kolumny Ile dni w trasie...")

    
    HARM_PRACA = HARMONOGRAM_PRACA

    if HARM_PRACA is None or HARM_PRACA.empty:
        df['Ile dni w trasie'] = 0
        print("⚠️ Brak danych Harmonogram__PRACA – 'Ile dni w trasie' ustawione na 0")
        return df

    key_df = df['ROK-MIESIĄC'].astype(str).str.strip() + '|' + df['POJAZD'].astype(str).str.strip()
    key_hp = HARM_PRACA['ROK-MIESIAC'].astype(str).str.strip() + '|' + HARM_PRACA['Pojazd'].astype(str).str.strip()
    counts = key_hp.value_counts()
    df['Ile dni w trasie'] = key_df.map(counts).fillna(0).astype(int)
    
    print(f"Dodano kolumnę Ile dni w trasie z {len(df)} rekordami")
    return df

def calculate_liczba_aut_spedytor(df):
    """Oblicza kolumnę Liczba aut SPEDYTOR na podstawie formuły Excel"""
    print("Obliczanie kolumny Liczba aut SPEDYTOR...")
    
    
    if PRZYPISANIE is None or PRZYPISANIE.empty:
        df['Liczba aut SPEDYTOR'] = ""
        print("⚠️ Brak danych PRZYPISANIE – kolumna ustawiona pusta")
        return df

    key = df['ROK-TYDZIEN'].astype(str).str.strip() + '|' + df['Główny spedytor'].astype(str).str.strip()
    pr_key = PRZYPISANIE['ROK-TYDZIEŃ'].astype(str).str.strip() + '|' + PRZYPISANIE['SPEDYTOR'].astype(str).str.strip()
    counts = pr_key.value_counts()
    df['Liczba aut SPEDYTOR'] = key.map(counts).fillna(0).astype(int)
    
    print(f"Dodano kolumnę Liczba aut SPEDYTOR z {len(df)} rekordami")
    return df

def calculate_liczba_aut_lider(df):
    """Oblicza kolumnę Liczba aut LIDER na podstawie formuły Excel"""
    print("Obliczanie kolumny Liczba aut LIDER...")
    
    if PRZYPISANIE is None or PRZYPISANIE.empty:
        df['Liczba aut LIDER'] = ""
        print("⚠️ Brak danych PRZYPISANIE – kolumna ustawiona pusta")
        return df

    key = df['ROK-TYDZIEN'].astype(str).str.strip() + '|' + df['Lider'].astype(str).str.strip()
    pr_key = PRZYPISANIE['ROK-TYDZIEŃ'].astype(str).str.strip() + '|' + PRZYPISANIE['LIDER'].astype(str).str.strip()
    counts = pr_key.value_counts()
    df['Liczba aut LIDER'] = key.map(counts).fillna(0).astype(int)
    
    print(f"Dodano kolumnę Liczba aut LIDER z {len(df)} rekordami")
    return df

def calculate_target_miesiac(df):
    """Oblicza kolumnę Target miesiac na podstawie formuły Excel"""
    print("Obliczanie kolumny Target miesiac...")
    
    # Wersja wektorowa SUMIFS po samym df (sumujemy w obrębie DataFrame)
    if not {'Nr pom. ciągnika','ROK-MIESIĄC','OSKAR','Marża per zlecenie finalna'}.issubset(df.columns):
        df['Target miesiac'] = 0
        print("⚠️ Brak wymaganych kolumn do wyliczenia Target miesiac – ustawiam 0")
        return df

    src = df.copy()
    src['__key'] = src['Nr pom. ciągnika'].astype(str).str.strip() + '|' + src['ROK-MIESIĄC'].astype(str).str.strip()
    # Warunek OSKAR <> "OSKAR" – traktujemy NaN jako nie-OSKAR
    mask_valid = src['OSKAR'].astype(str).str.strip().ne('OSKAR')
    grouped_sum = src.loc[mask_valid].groupby('__key', as_index=False)['Marża per zlecenie finalna'].sum()
    sum_map = dict(zip(grouped_sum['__key'], grouped_sum['Marża per zlecenie finalna']))
    df['Target miesiac'] = src['__key'].map(sum_map).fillna(0.0)
    df.drop(columns=['__key'], inplace=True, errors='ignore')

    # Cleanup po starszej kolumnie z literówką: 'Target  miesiac' (podwójna spacja)
    if 'Target  miesiac' in df.columns:
        try:
            mask_replace = df['Target miesiac'].isna() | (df['Target miesiac'] == 0)
            df.loc[mask_replace, 'Target miesiac'] = df.loc[mask_replace, 'Target  miesiac']
            df.drop(columns=['Target  miesiac'], inplace=True)
            print("🧹 Ujednolicono kolumnę 'Target miesiac' (usunięto 'Target  miesiac').")
        except Exception:
            pass
    
    print(f"Dodano kolumnę Target miesiac z {len(df)} rekordami")
    return df

def calculate_aktualny_koszt_leasingu_per_auto(df):
    """Oblicza kolumnę Aktualny koszt leasingu per auto na podstawie formuły Excel"""
    print("Obliczanie kolumny Aktualny koszt leasingu per auto...")
    
    # SUMIFS wektorowo po samym DataFrame: suma kolumny 'Leasing' dla pary (Nr pom. ciągnika, ROK-MIESIĄC)
    # z warunkiem OSKAR <> "OSKAR"
    required = {'Nr pom. ciągnika','ROK-MIESIĄC','OSKAR','Leasing'}
    if not required.issubset(df.columns):
        df['Aktualny koszt leasingu per auto'] = 0.0
        print("⚠️ Brak wymaganych kolumn do wyliczenia Aktualny koszt leasingu per auto – ustawiam 0")
        return df

    src = df.copy()
    src['__key'] = src['Nr pom. ciągnika'].astype(str).str.strip() + '|' + src['ROK-MIESIĄC'].astype(str).str.strip()
    mask_valid = src['OSKAR'].astype(str).str.strip().ne('OSKAR')
    grouped_sum = src.loc[mask_valid].groupby('__key', as_index=False)['Leasing'].sum()
    sum_map = dict(zip(grouped_sum['__key'], grouped_sum['Leasing']))
    df['Aktualny koszt leasingu per auto'] = src['__key'].map(sum_map).fillna(0.0)
    df.drop(columns=['__key'], inplace=True, errors='ignore')
    
    print(f"Dodano kolumnę Aktualny koszt leasingu per auto z {len(df)} rekordami")
    return df

def calculate_rzeczywisty_koszt_leasingu_per_auto(df):
    """Oblicza kolumnę Rzeczywisty koszt leasingu per auto (wektoryzacja)."""
    print("Obliczanie kolumny Rzeczywisty koszt leasingu per auto (wektoryzacja)...")
    import numpy as np
    dost = pd.to_datetime(df.get('Dostarczenie rzeczywiste', pd.NaT), errors='coerce')
    rok_m = df.get('ROK-MIESIĄC', '').astype(str)
    today = pd.Timestamp.now().normalize()
    month_end = (dost + pd.offsets.MonthEnd(0)).dt.normalize()
    days = np.where(today > month_end, month_end.dt.day, pd.Timestamp.now().day)
    if LEASING is not None and not LEASING.empty:
        ls = LEASING[['Miesiąc','Koszt dzienny']].drop_duplicates(subset=['Miesiąc']).copy()
        ls_map = ls.set_index('Miesiąc')['Koszt dzienny']
        dzienny = pd.to_numeric(rok_m.map(ls_map), errors='coerce').fillna(0)
    else:
        dzienny = pd.Series([0]*len(df))
    valid = dost.notna() & rok_m.str.strip().ne('')
    days_series = pd.Series(days, index=df.index)
    df['Rzeczywisty koszt leasingu per auto'] = np.where(valid, pd.to_numeric(days_series, errors='coerce').fillna(0) * dzienny, 0.0)
    print(f"Dodano kolumnę Rzeczywisty koszt leasingu per auto z {len(df)} rekordami")
    return df

def calculate_liczba_zlecen_per_spedytor(df):
    """Oblicza kolumnę Liczba zleceń per spedytor (wektorowo).
    Liczy zlecenia per (Nr pom. ciągnika, ROK-MIESIĄC, Spedytor), wykluczając wiersze z OSKAR."""
    print("Obliczanie kolumny Liczba zleceń per spedytor...")

    # Przygotuj wymagane kolumny
    for col in ['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor', 'OSKAR']:
        if col not in df.columns:
            df[col] = ''

    # Filtrowanie: OSKAR różny od "OSKAR"
    mask_not_oskar = df['OSKAR'] != 'OSKAR'
    base = df.loc[mask_not_oskar, ['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor']].copy()

    # Liczność per klucz
    counts = (
        base.groupby(['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor'], dropna=False)
            .size()
            .rename('Liczba zleceń per spedytor')
            .reset_index()
    )

    # Merge z oryginalnym df
    df = df.merge(
        counts,
        on=['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor'],
        how='left'
    )
    df['Liczba zleceń per spedytor'] = df['Liczba zleceń per spedytor'].fillna(0).astype(int)

    print(f"Dodano kolumnę Liczba zleceń per spedytor z {len(df)} rekordami")
    return df

def calculate_glowny_spedytor(df):
    """Oblicza kolumnę Główny spedytor jako spedytora z największą liczbą zleceń
    w danym miesiącu dla danego pojazdu (wykluczając OSKAR)."""
    print("Obliczanie kolumny Główny spedytor...")

    # Przygotuj wymagane kolumny
    for col in ['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor', 'OSKAR']:
        if col not in df.columns:
            df[col] = ''

    # Filtrowanie: OSKAR różny od "OSKAR"
    mask_not_oskar = df['OSKAR'] != 'OSKAR'
    base = df.loc[mask_not_oskar, ['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor']].copy()

    # Liczność per klucz
    counts = (
        base.groupby(['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor'], dropna=False)
            .size()
            .rename('count')
            .reset_index()
    )

    # Wybierz spedytora o największej liczbie zleceń per (auto, miesiac)
    if not counts.empty:
        idx = counts.groupby(['Nr pom. ciągnika', 'ROK-MIESIĄC'])['count'].idxmax()
        top = counts.loc[idx, ['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Spedytor']]
        top = top.rename(columns={'Spedytor': 'Główny spedytor'})
    else:
        top = pd.DataFrame(columns=['Nr pom. ciągnika', 'ROK-MIESIĄC', 'Główny spedytor'])

    # Merge z df; fallback do bieżącego Spedytora jeśli brak wyniku
    df = df.merge(top, on=['Nr pom. ciągnika', 'ROK-MIESIĄC'], how='left')
    if 'Główny spedytor' not in df.columns:
        df['Główny spedytor'] = ''
    df['Główny spedytor'] = df['Główny spedytor'].where(df['Główny spedytor'].notna(), df.get('Spedytor', ''))

    print(f"Dodano kolumnę Główny spedytor z {len(df)} rekordami")
    return df

def calculate_marza_per_zlecenie_finalna(df):
    """Oblicza kolumnę Marża per zlecenie finalna (wektoryzacja)."""
    print("Obliczanie kolumny Marża per zlecenie finalna (wektoryzacja)...")
    df['Marża per zlecenie finalna'] = pd.to_numeric(df.get('Marża znormalizowana bez leasingu', 0), errors='coerce').fillna(0)
    print(f"Dodano kolumnę Marża per zlecenie finalna z {len(df)} rekordami")
    return df

def calculate_koszt_dniowki_znormalizowany(df):
    """Oblicza kolumnę Koszt dniówki znormalizowany (wektoryzacja)."""
    print("Obliczanie kolumny Koszt dniówki znormalizowany (wektoryzacja)...")
    import numpy as np
    global WSPOLCZYNNIK_PODWOJNEJ_OBSADY
    zlec = df.get('Zleceniodawca', '').astype(str)
    dni = pd.to_numeric(df.get('DNI PROP. ILOŚĆ', 0), errors='coerce').fillna(0)
    stawka = np.where(zlec.isin(['HELLMANN','PAKKEN']), 60.0, 130.0)
    # Dolicz współczynnik podwójnej obsady per tydzień (ROK-TYDZIEN)
    rt = df.get('ROK-TYDZIEN', '').astype(str)
    if (WSPOLCZYNNIK_PODWOJNEJ_OBSADY is not None) and (len(WSPOLCZYNNIK_PODWOJNEJ_OBSADY) > 0):
        dod = pd.to_numeric(rt.map(WSPOLCZYNNIK_PODWOJNEJ_OBSADY), errors='coerce').fillna(0)
    else:
        dod = pd.Series([0]*len(df))
    df['Koszt dniówki znormalizowany'] = (stawka * dni) + dod
    # Diagnostyka dla konkretnego zlecenia (tymczasowa)
    try:
        mask_dbg = df.get('Nr pełny','').astype(str).str.strip().eq('17057/07/2025/L')
        if mask_dbg.any():
            rt_dbg = df.loc[mask_dbg, 'ROK-TYDZIEN'].astype(str).iloc[0]
            print('[DBG Koszt dniówki] Nr pełny=17057/07/2025/L, ROK-TYDZIEN=', rt_dbg,
                  ', DNI PROP. ILOŚĆ=', float(dni.loc[mask_dbg].iloc[0]),
                  ', stawka=', float(stawka[mask_dbg][0]),
                  ', dod=', float(dod.loc[mask_dbg].iloc[0]),
                  ', wynik=', float(df.loc[mask_dbg, 'Koszt dniówki znormalizowany'].iloc[0]))
    except Exception:
        pass
    print(f"Dodano kolumnę Koszt dniówki znormalizowany z {len(df)} rekordami")
    return df

def calculate_marza_znormalizowana(df):
    """Oblicza kolumnę Marża znormalizowana (wektoryzacja)."""
    print("Obliczanie kolumny Marża znormalizowana (wektoryzacja)...")
    import numpy as np
    try:
        mask_dbg = df.get('Nr pełny','').astype(str).str.strip().eq('17057/07/2025/L')
        if mask_dbg.any():
            print('[DBG wejście marza_znormalizowana] KDZ=', df.loc[mask_dbg, 'Koszt dniówki znormalizowany'].iloc[0])
    except Exception:
        pass
    fracht = pd.to_numeric(df.get('FRACHT KONCOWY', 0), errors='coerce').fillna(0)
    rodzaj = df.get('Rodzaj pojazdu','').astype(str)
    paliwo = pd.to_numeric(df.get('PALIWO ZLECENIE', 0), errors='coerce').fillna(0)
    koszt_dn = pd.to_numeric(df.get('Koszt dniówki znormalizowany', 0), errors='coerce').fillna(0)
    myto = pd.to_numeric(df.get('MYTO', 0), errors='coerce').fillna(0)
    adblue = pd.to_numeric(df.get('ADBLUE', 0), errors='coerce').fillna(0)
    koszty_poz = pd.to_numeric(df.get('KOSZTY POZOSTAŁE', 0), errors='coerce').fillna(0)
    leasing = pd.to_numeric(df.get('Leasing', 0), errors='coerce').fillna(0)
    przewozne = pd.to_numeric(df.get('PRZEWOŹNE', 0), errors='coerce').fillna(0)
    koszty_fl_wlasna = paliwo + koszt_dn + myto + adblue + koszty_poz + leasing
    koszty_inne = przewozne + koszty_poz
    koszty = np.where(rodzaj.eq('Flota własna'), koszty_fl_wlasna, koszty_inne)
    df['Marża znormalizowana'] = fracht - koszty
    print(f"Dodano kolumnę Marża znormalizowana z {len(df)} rekordami")
    return df

def calculate_marza_znormalizowana_bez_leasingu(df):
    """Oblicza kolumnę Marża znormalizowana bez leasingu (wektoryzacja)."""
    print("Obliczanie kolumny Marża znormalizowana bez leasingu (wektoryzacja)...")
    import numpy as np
    fracht = pd.to_numeric(df.get('FRACHT KONCOWY', 0), errors='coerce').fillna(0)
    rodzaj = df.get('Rodzaj pojazdu','').astype(str)
    paliwo = pd.to_numeric(df.get('PALIWO ZLECENIE', 0), errors='coerce').fillna(0)
    koszt_dn = pd.to_numeric(df.get('Koszt dniówki znormalizowany', 0), errors='coerce').fillna(0)
    myto = pd.to_numeric(df.get('MYTO', 0), errors='coerce').fillna(0)
    adblue = pd.to_numeric(df.get('ADBLUE', 0), errors='coerce').fillna(0)
    koszty_poz = pd.to_numeric(df.get('KOSZTY POZOSTAŁE', 0), errors='coerce').fillna(0)
    przewozne = pd.to_numeric(df.get('PRZEWOŹNE', 0), errors='coerce').fillna(0)
    koszty_fl_wlasna = paliwo + koszt_dn + myto + adblue + koszty_poz
    koszty_inne = przewozne + koszty_poz
    koszty = np.where(rodzaj.eq('Flota własna'), koszty_fl_wlasna, koszty_inne)
    df['Marża znormalizowana bez leasingu'] = fracht - koszty
    print(f"Dodano kolumnę Marża znormalizowana bez leasingu z {len(df)} rekordami")
    return df

def calculate_ostatni_dzien_poprzedniego_tygodnia(df):
    """Oblicza kolumnę Ostatni dzień poprzedniego tygodnia (wektoryzacja)."""
    print("Obliczanie kolumny Ostatni dzień poprzedniego tygodnia (wektoryzacja)...")
    today = pd.Timestamp.now().normalize()
    start_of_current_week = today - pd.Timedelta(days=today.weekday())
    last_day_prev_week = start_of_current_week - pd.Timedelta(days=1)
    df['Ostatni dzień poprzedniego tygodnia'] = last_day_prev_week
    print(f"Dodano kolumnę Ostatni dzień poprzedniego tygodnia z {len(df)} rekordami")
    return df

def calculate_leasing2(df):
    """Oblicza kolumnę Leasing2 (wektoryzacja)."""
    print("Obliczanie kolumny Leasing2 (wektoryzacja)...")
    if LEASING is not None and not LEASING.empty:
        mp = LEASING[['Miesiąc','Koszt dzienny']].drop_duplicates(subset=['Miesiąc']).set_index('Miesiąc')['Koszt dzienny']
        koszt = pd.to_numeric(df.get('ROK-MIESIĄC','').astype(str).map(mp), errors='coerce').fillna(0)
    else:
        koszt = pd.Series([0]*len(df))
    x_dni = pd.to_numeric(df.get('x Dni ilość', 0), errors='coerce').fillna(0)
    df['Leasing2'] = x_dni * koszt * (7/5)
    print(f"Dodano kolumnę Leasing2 z {len(df)} rekordami")
    return df

def calculate_po_kliencie(df):
    """Oblicza kolumnę Po kliencie (wektorowo; +1 w obrębie tego samego pojazdu)."""
    print("Obliczanie kolumny Po kliencie (wektoryzacja)...")
    import numpy as np
    curr_assign = df['Zleceniodawca przypisanie'].astype(str)
    poj = df['POJAZD'].astype(str)
    next_assign_same_poj = df.groupby('POJAZD')['Zleceniodawca przypisanie'].shift(-1).astype(str)
    mask_curr_ok = (poj != "") & (~curr_assign.isin(["OSKAR", "Klient bezpośredni", "Targi"]))
    mask_next_client = next_assign_same_poj.isin(["Klient bezpośredni", "Targi"])
    df['Po kliencie'] = np.where(mask_curr_ok & mask_next_client, "TAK", "")
    print(f"Dodano kolumnę Po kliencie z {len(df)} rekordami")
    return df

def calculate_zleceniodawca_kolko(df):
    """Oblicza kolumnę Zleceniodawca kolko (wektorowo; zależność od ±1 wiersza)."""
    print("Obliczanie kolumny Zleceniodawca kolko (wektoryzacja)...")
    import numpy as np
    po = df['Po kliencie'].astype(str)
    pr = df['Przed klientem'].astype(str)
    base = df['Zleceniodawca'].astype(str)
    next_val = df['Zleceniodawca'].shift(-1)
    prev_val = df['Zleceniodawca'].shift(1)
    out = base.copy()
    out = np.where(po.eq("TAK"), next_val.fillna(base), out)
    out = np.where((po.ne("TAK")) & pr.eq("TAK"), prev_val.fillna(base), out)
    df['Zleceniodawca kolko'] = out
    print(f"Dodano kolumnę Zleceniodawca kolko z {len(df)} rekordami")
    return df

def calculate_trasa_kolko(df):
    """Oblicza kolumnę Trasa kolko (wektorowo; zależność od ±1 wiersza)."""
    print("Obliczanie kolumny Trasa kolko (wektoryzacja)...")
    import numpy as np
    po = df['Po kliencie'].astype(str)
    pr = df['Przed klientem'].astype(str)
    base = df['Trasa'].astype(str)
    next_val = df['Trasa'].shift(-1)
    prev_val = df['Trasa'].shift(1)
    out = base.copy()
    out = np.where(po.eq("TAK"), next_val.fillna(base), out)
    out = np.where((po.ne("TAK")) & pr.eq("TAK"), prev_val.fillna(base), out)
    df['Trasa kolko'] = out
    print(f"Dodano kolumnę Trasa kolko z {len(df)} rekordami")
    return df

def calculate_typ_klienta_kolko(df):
    """Oblicza kolumnę Typ klienta kolko (wektorowo; zależność od ±1 wiersza)."""
    print("Obliczanie kolumny Typ klienta kolko (wektoryzacja)...")
    import numpy as np
    po = df['Po kliencie'].astype(str)
    pr = df['Przed klientem'].astype(str)
    base = df['Zleceniodawca przypisanie'].astype(str)
    next_val = df['Zleceniodawca przypisanie'].shift(-1)
    prev_val = df['Zleceniodawca przypisanie'].shift(1)
    out = base.copy()
    out = np.where(po.eq("TAK"), next_val.fillna(base), out)
    out = np.where((po.ne("TAK")) & pr.eq("TAK"), prev_val.fillna(base), out)
    df['Typ klienta kolko'] = out
    print(f"Dodano kolumnę Typ klienta kolko z {len(df)} rekordami")
    return df

def calculate_korytarz(df):
    """Oblicza kolumnę Korytarz (wektoryzacja)."""
    print("Obliczanie kolumny Korytarz (wektoryzacja)...")
    import numpy as np
    rodzaj = df['Rodzaj pojazdu'].astype(str)
    poj = df['POJAZD'].astype(str)
    przyp = df['Zleceniodawca przypisanie'].astype(str)

    # Poprzedni i następny wiersz w obrębie tej samej grupy POJAZD
    prev_poj = poj.shift(1)
    next_poj = poj.shift(-1)
    prev_przyp = df['Zleceniodawca przypisanie'].shift(1).astype(str)
    next_przyp = df['Zleceniodawca przypisanie'].shift(-1).astype(str)

    curr_set = ['Klient bezpośredni', 'Targi', 'Współpraca']
    neighbor_set = ['Klient bezpośredni', 'Targi']
    curr_ok = przyp.isin(curr_set)
    prev_ok = prev_przyp.isin(neighbor_set)
    next_ok = next_przyp.isin(neighbor_set)

    # Zgodnie z formułą: drugi warunek AND zawiera OR(prev in {KB,Targi} lub current==Współpraca)
    cond_prev = (poj == prev_poj) & curr_ok & (prev_ok | (przyp == 'Współpraca'))
    cond_next = (poj == next_poj) & curr_ok & (next_ok | (przyp == 'Współpraca'))
    cond_any = (rodzaj != 'Flota obca') & (cond_prev | cond_next)

    df['Korytarz'] = np.where(cond_any, "1", "")
    print(f"Dodano kolumnę Korytarz z {len(df)} rekordami")
    return df

def calculate_target_testy(df):
    """Oblicza kolumnę Target TESTY (wektoryzacja)."""
    print("Obliczanie kolumny Target TESTY (wektoryzacja)...")
    df['Target TESTY'] = ""
    print(f"Dodano kolumnę Target TESTY z {len(df)} rekordami")
    return df

def calculate_dni_prop_start(df):
    """Oblicza kolumnę DNI PROP. START (wektorowo; logika 1:1)."""
    print("Obliczanie kolumny DNI PROP. START...")
    poj = df['POJAZD'].astype(str)
    at = pd.to_datetime(df['POCZATEK'], errors='coerce')
    au = pd.to_datetime(df['KONIEC'], errors='coerce')
    cutoff = pd.Timestamp('2022-01-01')
    au_next = pd.to_datetime(df['KONIEC'].shift(-1).where(poj.shift(-1).eq(poj)), errors='coerce')
    at_floor = at.dt.normalize()
    at_plus1 = at_floor + pd.Timedelta(days=1)
    # domyślnie (AU < cutoff lub brak next): at_plus1
    start_vals = at_plus1.copy()
    valid = au.notna() & (au >= cutoff) & au_next.notna()
    same_day = (at.dt.date == au_next.dt.date)
    inny_dzien = ~same_day
    frac_next = (au_next.dt.hour/24) + (au_next.dt.minute/1440) + (au_next.dt.second/86400)
    do_13 = frac_next <= (13/24)
    weekday = au_next.dt.weekday
    weekend_12 = weekday.isin([5, 6])
    weekend_221 = weekday.isin([4, 5, 6])
    au_next_floor = au_next.dt.normalize()
    au_next_plus1 = au_next_floor + pd.Timedelta(days=1)
    # 1.1
    start_vals = start_vals.where(~(valid & do_13 & same_day), at_plus1)
    # 1.2
    start_vals = start_vals.where(~(valid & do_13 & inny_dzien & (~weekend_12)), au_next_plus1)
    start_vals = start_vals.where(~(valid & do_13 & inny_dzien & weekend_12), at_floor)
    # 2.1
    start_vals = start_vals.where(~(valid & (~do_13) & same_day), at_plus1)
    # 2.2
    start_vals = start_vals.where(~(valid & (~do_13) & inny_dzien & weekend_221), at_floor)
    start_vals = start_vals.where(~(valid & (~do_13) & inny_dzien & (~weekend_221)), au_next_plus1)
    df['DNI PROP. START'] = start_vals
    print(f"Dodano kolumnę DNI PROP. START z {len(df)} rekordami")
    return df

def calculate_dni_prop_koniec(df):
    """Oblicza kolumnę DNI PROP. KONIEC (wektorowo; logika 1:1)."""
    print("Obliczanie kolumny DNI PROP. KONIEC...")
    poj = df['POJAZD'].astype(str)
    au = pd.to_datetime(df['KONIEC'], errors='coerce')
    at_prev = pd.to_datetime(df['POCZATEK'].shift(1).where(poj.shift(1).eq(poj)), errors='coerce')
    # helpery
    def eod_minus1(s):
        return s.dt.normalize() + pd.Timedelta(days=1) - pd.Timedelta(minutes=1)
    def mid_minus1(s):
        return s.dt.normalize() - pd.Timedelta(minutes=1)
    default_val = eod_minus1(au)
    has_prev = at_prev.notna()
    frac_au = (au.dt.hour/24) + (au.dt.minute/1440) + (au.dt.second/86400)
    do_13 = frac_au <= (13/24)
    same_day = (au.dt.date == at_prev.dt.date)
    inny_dzien = ~same_day
    weekday = au.dt.weekday
    weekend_12 = weekday.isin([5, 6])
    weekend_221 = weekday.isin([4, 5, 6])
    at_eod_m1 = eod_minus1(at_prev)
    at_mid_m1 = mid_minus1(at_prev)
    au_eod_m1 = eod_minus1(au)
    out = default_val.copy()
    # 1.1
    out = out.where(~(has_prev & do_13 & same_day), au_eod_m1)
    # 1.2
    out = out.where(~(has_prev & do_13 & inny_dzien & (~weekend_12)), au_eod_m1)
    out = out.where(~(has_prev & do_13 & inny_dzien & weekend_12), at_mid_m1)
    # 2.1
    out = out.where(~(has_prev & (~do_13) & same_day), at_eod_m1)
    # 2.2
    out = out.where(~(has_prev & (~do_13) & inny_dzien & weekend_221), at_mid_m1)
    out = out.where(~(has_prev & (~do_13) & inny_dzien & (~weekend_221)), au_eod_m1)
    df['DNI PROP. KONIEC'] = out
    print(f"Dodano kolumnę DNI PROP. KONIEC z {len(df)} rekordami")
    return df

def calculate_dni_prop_pełne_dni(df):
    """Oblicza kolumnę DNI PROP. PEŁNE DNI (wektorowo)."""
    print("Obliczanie kolumny DNI PROP. PEŁNE DNI...")
    start = pd.to_datetime(df['DNI PROP. START'], errors='coerce')
    end = pd.to_datetime(df['DNI PROP. KONIEC'], errors='coerce')
    diff = (end - start).dt.total_seconds() / 86400.0
    df['DNI PROP. PEŁNE DNI'] = diff.fillna(0).astype(int)
    print(f"Dodano kolumnę DNI PROP. PEŁNE DNI z {len(df)} rekordami")
    return df

def calculate_dni_prop_rozl(df):
    """Oblicza kolumnę DNI PROP. ROZŁ. (wektoryzacja 1:1 z logiką)."""
    print("Obliczanie kolumny DNI PROP. ROZŁ. (wektoryzacja)...")
    import numpy as np
    poj = df['POJAZD'].astype(str)
    au = pd.to_datetime(df['KONIEC'], errors='coerce')
    oskar = df['OSKAR'].astype(str)
    nastoskar = oskar.shift(1).eq('OSKAR')
    currentoskar = oskar.eq('OSKAR')
    # Excel używa: $B(row) = $B(row-1) do wykrycia "NIE najnowsze" oraz OFFSET(AU;1;0) (bez filtrowania po pojeździe)
    prev_same = poj.shift(1).eq(poj)
    prev_at = pd.to_datetime(df['POCZATEK'].shift(1).where(prev_same), errors='coerce')
    next_au = pd.to_datetime(df['KONIEC'].shift(-1), errors='coerce')
    cutoff = pd.Timestamp('2022-01-01')
    valid = au.notna() & (au >= cutoff)
    prev_is_date = prev_at.notna()  # ISTEXT(AT(prev)) = FALSE
    frac = (au.dt.hour/24) + (au.dt.minute/1440) + (au.dt.second/86400)
    do13 = frac <= (13/24)
    same_prev = prev_is_date & (au.dt.date == prev_at.dt.date)
    weekend = au.dt.weekday.isin([5, 6])
    # OFFSET(AU;1;0): porównujemy do następnego wiersza niezależnie od pojazdu
    zal_inny = next_au.notna() & (au.dt.date != next_au.dt.date)

    out = pd.Series(0.0, index=df.index)
    # 1) NIE najnowsze zlecenie dla danego pojazdu? -> poprzedni wiersz należy do tego samego pojazdu i ma datę
    b1 = prev_is_date & valid

    # 1.1) do 13, ten sam dzień, różny dzień następnego załadunku
    m = b1 & do13 & same_prev & zal_inny
    out = out.where(~m, frac)

    # 1.2) do 13, inny dzień
    m = b1 & do13 & (~same_prev) & (~weekend) & zal_inny
    out = out.where(~m, frac)
    m = b1 & do13 & (~same_prev) & weekend
    out = out.where(~m, 1.0)

    # 2.1) po 13, ten sam dzień
    m = b1 & (~do13) & same_prev & zal_inny
    out = out.where(~m, frac)

    # 2.2) po 13, inny dzień
    m = b1 & (~do13) & (~same_prev) & zal_inny
    out = out.where(~m, 1.0)

    # Gałąź 3) najnowsze zlecenie: frac jeśli zal_inny, inaczej 0
    m_else = (~b1) & zal_inny & valid
    out = out.where(~m_else, frac)

    out = out.where(valid, 0.0).fillna(0.0)

    df['DNI PROP. ROZŁ.'] = np.where(currentoskar, 0, 
                                   np.where(nastoskar& (out > 0), 1, out))
    print(f"Dodano kolumnę DNI PROP. ROZŁ. z {len(df)} rekordami")
    return df

def calculate_dni_prop_suma(df):
    """Oblicza kolumnę DNI PROP. SUMA (wektoryzacja)."""
    print("Obliczanie kolumny DNI PROP. SUMA (wektoryzacja)...")
    import numpy as np
    s1 = pd.to_numeric(df.get('DNI PROP. POPRZ. ROZŁ.', 0), errors='coerce').fillna(0)
    s2 = pd.to_numeric(df.get('DNI PROP. PEŁNE DNI', 0), errors='coerce').fillna(0)
    s3 = pd.to_numeric(df.get('DNI PROP. ROZŁ.', 0), errors='coerce').fillna(0)
    suma = s1 + s2 + s3

    # Warunek o przepince (AV):
    # IF(NOT(OR(AV=\"przepinka\"; AND(AV(+1)=\"przepinka\"; BC=BC(+1)))); SUM(...); AU-AT)
    poj = df['POJAZD'].astype(str)
    prz = df.get('PRZEPINKA', '').astype(str).str.lower()
    prz_next = prz.shift(-1).fillna('')
    same_veh_next = poj.eq(poj.shift(-1))
    is_przepinka_curr = prz.eq('przepinka')
    is_przepinka_next_same = prz_next.eq('przepinka') & same_veh_next
    skip_sum = is_przepinka_curr | is_przepinka_next_same

    at = pd.to_datetime(df.get('POCZATEK'), errors='coerce')
    au = pd.to_datetime(df.get('KONIEC'), errors='coerce')
    diff_days = (au - at).dt.total_seconds() / 86400.0

    out = np.where(~skip_sum, suma, diff_days)
    out_ser = pd.Series(out, index=df.index)
    df['DNI PROP. SUMA'] = pd.to_numeric(out_ser, errors='coerce').fillna(0)
    print(f"Dodano kolumnę DNI PROP. SUMA z {len(df)} rekordami")
    return df

def calculate_dni_prop_harmon(df):
    """Oblicza kolumnę DNI PROP. HARMON. na podstawie formuły Excel (implementacja wektorowa zgodna z Polars)."""
    print("Obliczanie kolumny DNI PROP. HARMON....")
    try:
        global HARMONOGRAM_N
        harmon = HARMONOGRAM_N
        if harmon is None or len(harmon) == 0:
            df['DNI PROP. HARMON.'] = 0
            print(f"Dodano kolumnę DNI PROP. HARMON. z {len(df)} rekordami")
            return df

        # Przygotuj granice zakresów
        lb = df['DNI PROP. START'].where((df['DNI PROP. POPRZ. ROZŁ.'] == 0) | (df['DNI PROP. POPRZ. ROZŁ.'].isna()),
                                         df['DNI PROP. START'] - pd.Timedelta(days=1))
        ub = df['DNI PROP. KONIEC']
        poj = df['POJAZD']

        # Normalizuj daty do północy
        lb = pd.to_datetime(lb, errors='coerce').dt.normalize()
        ub = pd.to_datetime(ub, errors='coerce').dt.normalize()

        # Zliczaj dopasowania przez grupowanie po pojeździe i dacie
        h = harmon[['Pojazd', 'Data']].copy()
        h['Data'] = pd.to_datetime(h['Data'], errors='coerce').dt.normalize()

        # Zgrupuj: dla każdego pojazdu i daty liczba rekordów (COUNTIFS liczy rekordy, nie unikalne dni)
        grouped = h.groupby(['Pojazd', 'Data']).size().rename('CNT').reset_index()

        # Dołącz per-pojazd, a następnie policz dni w [lb, ub]
        # Aby pozostać w Pandas bez joinów per-wiersz, użyj pętli na grupach pojazdów (wektorowo w obrębie grupy)
        result = pd.Series(0, index=df.index, dtype='int64')
        for veh, idxs in poj.groupby(poj).groups.items():
            mask_poj = grouped['Pojazd'] == veh
            if not mask_poj.any():
                continue
            sub = grouped.loc[mask_poj, ['Data', 'CNT']]
            # Dla każdego wiersza z tym pojazdem policz dni w zakresie
            lb_loc = lb.loc[idxs]
            ub_loc = ub.loc[idxs]
            counts = []
            for l, u in zip(lb_loc.values, ub_loc.values):
                if pd.isna(l) or pd.isna(u):
                    counts.append(0)
                else:
                    mask_range = (sub['Data'] >= l) & (sub['Data'] <= u)
                    counts.append(int(sub.loc[mask_range, 'CNT'].sum()))
            result.loc[idxs] = counts

        df['DNI PROP. HARMON.'] = result
    except Exception:
        df['DNI PROP. HARMON.'] = 0
    
    print(f"Dodano kolumnę DNI PROP. HARMON. z {len(df)} rekordami")
    return df

def calculate_dni_prop_ilosc(df):
    """Oblicza kolumnę DNI PROP. ILOŚĆ (wektoryzacja)."""
    print("Obliczanie kolumny DNI PROP. ILOŚĆ (wektoryzacja)...")
    import numpy as np
    rodzaj = df.get('Rodzaj pojazdu', '').astype(str)
    suma = pd.to_numeric(df.get('DNI PROP. SUMA', 0), errors='coerce').fillna(0)
    harmon = pd.to_numeric(df.get('DNI PROP. HARMON.', 0), errors='coerce').fillna(0)
    nr_pelny = df.get('Nr pełny', '').astype(str)

    if SLOWNIK_ZLECEN is not None and len(SLOWNIK_ZLECEN) > 0 and {'ZLECENIE','CZAS TRWANIA'}.issubset(SLOWNIK_ZLECEN.columns):
        sl = SLOWNIK_ZLECEN.copy()
        cz = pd.to_numeric(sl['CZAS TRWANIA'], errors='coerce')
        sl = sl.loc[cz >= 0, ['ZLECENIE', 'CZAS TRWANIA']]
        sl = sl.drop_duplicates(subset=['ZLECENIE'])
        manual_map = sl.set_index('ZLECENIE')['CZAS TRWANIA']
        manual_val = pd.to_numeric(nr_pelny.map(manual_map), errors='coerce')
    else:
        manual_val = pd.Series([np.nan]*len(df))
    
    fallback = (suma - harmon).where((suma - harmon) > 0, 0)
    result = np.where(manual_val.notna(), manual_val, fallback)
    df['DNI PROP. ILOŚĆ'] = np.where(rodzaj.eq('Flota własna'), result, 0)
    
    print(f"Dodano kolumnę DNI PROP. ILOŚĆ z {len(df)} rekordami")
    return df

def calculate_dni_prop_koszt(df):
    """Oblicza kolumnę DNI PROP. KOSZT (wektoryzacja)."""
    print("Obliczanie kolumny DNI PROP. KOSZT (wektoryzacja)...")
    import numpy as np
    global WSPOLCZYNNIK_PODWOJNEJ_OBSADY
    rodzaj = df.get('Rodzaj pojazdu', '').astype(str)
    zlec = df.get('Zleceniodawca', '').astype(str)
    ilosc = pd.to_numeric(df.get('DNI PROP. ILOŚĆ', 0), errors='coerce').fillna(0)
    stawka = np.where(zlec.isin(['HELLMANN','PAKKEN']), 60.0, 130.0)
    base_koszt = np.where(rodzaj.eq('Flota własna'), stawka * ilosc, 0.0)
    # Pobierz współczynnik z tabeli tygodniowej: ROK-TYDZIEN -> wsp
    rt = df.get('ROK-TYDZIEN', '').astype(str)
    if WSPOLCZYNNIK_PODWOJNEJ_OBSADY is not None and len(WSPOLCZYNNIK_PODWOJNEJ_OBSADY) > 0:
        wsp = rt.map(WSPOLCZYNNIK_PODWOJNEJ_OBSADY).fillna(0.0)
    else:
        wsp = pd.Series([0.0]*len(df), index=df.index)
    df['DNI PROP. KOSZT'] = base_koszt + np.where(rodzaj.eq('Flota własna'), wsp, 0.0)
    print(f"Dodano kolumnę DNI PROP. KOSZT z {len(df)} rekordami")
    return df

def calculate_wspolczynnik_podwojnej_obsady(df):
    """
    Oblicza współczynnik podwójnej obsady
    """
    print("Obliczanie współczynnika podwojnej obsady (wektoryzacja)...")
    import numpy as np
    global WSPOLCZYNNIK_PODWOJNEJ_OBSADY

    idx = df.index

    dni_ilosc = pd.to_numeric(df.get('DNI PROP. ILOŚĆ', 0), errors='coerce').fillna(0).reindex(idx)
    obsada = pd.to_numeric(df.get('OBSADA', 0), errors='coerce').fillna(0).astype(int).reindex(idx)
    rok_tydzien = df.get('ROK-TYDZIEN', pd.Series(['']*len(df), index=idx)).astype(str).fillna('').str.strip().reindex(idx)
    spedycja_przyp = df.get('Spedycja przypisanie', pd.Series(['']*len(df), index=idx)).astype(str).fillna('').str.strip().reindex(idx)

    # Licznik: SUMIFS(DNI PROP. ILOŚĆ; OBSADA; 2; ROK-TYDZIEN; [ROK-TYDZIEN]) * 130
    mask_obsada_2 = obsada.eq(2)
    suma_dni_per_week = dni_ilosc.where(mask_obsada_2, 0).groupby(rok_tydzien).sum()
    stawka_130 = 130.0
    koszt_per_week = suma_dni_per_week * stawka_130

    # Mianownik: COUNTIFS(ROK-TYDZIEN; [ROK-TYDZIEN]; Spedycja przypisanie; <>"Flota obca")
    mask_nie_flota_obca = spedycja_przyp.ne('Flota obca')
    licznik_zlecen_per_week = mask_nie_flota_obca.groupby(rok_tydzien).sum()

    # Współczynnik per tydzień z ochroną przed dzieleniem przez zero
    wspolczynnik_per_week = (koszt_per_week / licznik_zlecen_per_week.replace({0: np.nan})).fillna(0.0)

    # Zapisz jako osobną tabelę (mapowanie): ROK-TYDZIEN -> współczynnik
    WSPOLCZYNNIK_PODWOJNEJ_OBSADY = wspolczynnik_per_week

    # Dla wygody diagnostyki wypełnij też kolumnę na ramce (ta sama wartość dla wszystkich wierszy tygodnia)
    df['Podwójna obsada'] = rok_tydzien.map(wspolczynnik_per_week).fillna(0.0)

    print(f"Zapisano tabelę współczynnika podwójnej obsady dla {wspolczynnik_per_week.shape[0]} tygodni")
    return df

def calculate_spedycja_sprawdzenie(df):
    """Oblicza kolumnę Spedycja sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny Spedycja sprawdzenie (wektoryzacja)...")
    sp_list = ["L.I.T. SPEDITIONS GMBH", "LIT", "HEGELMANN", "HEGELMANN LOGISTICS", "HEGELMANN TRANSPORT", "HEGELMANN SPEDITIONS", "HEGELMANN GROUP"]
    df['Spedycja\nsprawdzenie'] = df.get('Zleceniodawca', '').isin(sp_list).map({True:'TAK', False:'NIE'})
    print(f"Dodano kolumnę Spedycja sprawdzenie z {len(df)} rekordami")
    return df

def calculate_spedycja_sprawdzenie_2(df):
    """Oblicza kolumnę Spedycja sprawdzenie 2 (wektoryzacja)."""
    print("Obliczanie kolumny Spedycja sprawdzenie 2 (wektoryzacja)...")
    import numpy as np
    sp_list = ["L.I.T. SPEDITIONS GMBH", "LIT", "HEGELMANN", "HEGELMANN LOGISTICS", "HEGELMANN TRANSPORT", "HEGELMANN SPEDITIONS", "HEGELMANN GROUP"]
    if SLOWNIK_ARKUSZ is not None and not SLOWNIK_ARKUSZ.empty and SLOWNIK_ARKUSZ.shape[1] > 15:
        poj_set = set(SLOWNIK_ARKUSZ.iloc[:,15].dropna().astype(str).unique())
    else:
        poj_set = set()
    poj = df.get('POJAZD','').astype(str)
    zle = df.get('Zleceniodawca','').astype(str)
    df['Spedycja\nsprawdzenie 2'] = np.where(poj.isin(poj_set) & zle.isin(sp_list), 'TAK', 'NIE')
    print(f"Dodano kolumnę Spedycja sprawdzenie 2 z {len(df)} rekordami")
    return df

def calculate_fracht_sprawdzenie(df):
    """Oblicza kolumnę FRACHT sprawdzenie (wektoryzacja)."""
    print("Obliczanie kolumny FRACHT sprawdzenie (wektoryzacja)...")
    df['FRACHT\nsprawdzenie'] = ""
    print(f"Dodano kolumnę FRACHT sprawdzenie z {len(df)} rekordami")
    return df

## REMOVED: calculate_target_miesiac_fixed – używamy calculate_target_miesiac

def set_correct_column_order(df):
    """
    Ustawia prawidłową kolejność kolumn zgodnie z zdefiniowaną listą
    Usuwa kolumny których nie ma w prawidłowej kolejności
    """
    print("Ustawianie prawidłowej kolejności kolumn...")
    
    # Prawidłowa kolejność kolumn (ręcznie zdefiniowana)
    correct_order = [
        'Nr pełny',
        'Nr pom. ciągnika',
        'Zleceniodawca',
        'Przewoźnik adres',
        'Podjęcie',
        'Podjęcie rzeczywiste',
        'Dostarczenie',
        'Dostarczenie rzeczywiste',
        'Trasa',
        'Zał. kod pocztowy',
        'Roz. kod pocztowy',
        'Kod trasy',
        'Frachty zafakturowane',
        'Zał. kraj',
        'Roz. kraj',
        'Ref. przewoźnika *',
        'Kierowca 1',
        'Kierowca 2',
        'Km puste wg. zleceniodawcy',
        'Km ład. wg. zleceniodawcy',
        'Km zleceniodawcy',
        'Km puste wg. mapy',
        'Km ład. wg. mapy',
        'Km wg. mapy suma',
        'Kilometry puste wg licznika',
        'Kilometry lad. wg licznika',
        'KM puste rzeczywiste',
        'KM ład. rzeczywiste',
        'KM rzeczywiste',
        'Przesyłki',
        'System pracy',
        'Opiekun CS',
        'ROK-TYDZIEN PRZESYLKI',
        'Opiekun handlowy',
        'Myto na trasie EUR',
        'Koszty bez przewoźnego netto EUR',
        'Wymagania',
        'Opis samochodu',
        'Nr pom. naczepy',
        'Opiekun spedycyjny',
        'Opiekun operacyjny',
        'Przyjmujący zlecenie (opiekun)',
        'Grupa ciągnika',
        'Grupa naczepy',
        'DOSTARCZENIE_R_DATA',
        'POCZATEK',
        'KONIEC',
        'PRZEPINKA',
        'OSKAR',
        'ROK-TYDZIEN',
        'ROK-MIESIĄC',
        'Nip zleceniodawcy',
        'PRZEWOŹNE',
        'FRACHT',
        'POJAZD',
        'KM LICZNIK',
        'DYSPOZYTOR',
        'FRACHT KONCOWY',
        'SPALANIE AUTO',
        'CENA PALIWA AUTO',
        'PALIWO AUTO',
        'SPALANIE ZLECENIE',
        'CENA PALIWA ZLECENIE',
        'PALIWO ZLECENIE',
        'ADBLUE CENA',
        'ADBLUE',
        'MYTO',
        'OBSADA',
        'Czy liczyć target?',
        'Relacja',
        'Stała relacja',
        'x Niedziela',
        'x Dni ilość',
        'x Dni koszt',
        'x Marża',
        'x Czas trwania',
        'Target TESTY',
        'DNI PROP. POPRZ. ROZŁ.',
        'DNI PROP. START',
        'DNI PROP. KONIEC',
        'DNI PROP. PEŁNE DNI',
        'DNI PROP. ROZŁ.',
        'DNI PROP. SUMA',
        'DNI PROP. HARMON.',
        'DNI PROP. ILOŚĆ',
        'DNI PROP. KOSZT',
        'zjazdowe',
        'miejsce zjazdu',
        'system pracy2',
        'ciągłość systemu',
        'Leasing',
        'Marża bez leasingu',
        'Marża dzień bez leasingu',
        'Koszt ze słownika',
        'Promy',
        'Dodatek GB',
        'DK4450',
        'KOSZTY POZOSTAŁE',
        'x4',
        'KOSZT AUTO',
        'KOSZT ZLECENIE',
        'MARŻA AUTO',
        'MARŻA ZLECENIE',
        'CZY_KLIENT',
        'Spedycja\nsprawdzenie',
        'Spedycja\nsprawdzenie 2',
        'Spedycja przypisanie',
        'Zleceniodawca przypisanie',
        'x1',
        'FRACHT\nsprawdzenie',
        'MARŻA sprawdzenie',
        'BEZ FRACHTU sprawdzenie',
        'DATY sprawdzenie',
        'UJEMNE KOSZTY sprawdzenie',
        'MARKA AUTO',
        'ROK AUTO',
        'Zleceniodawca auto',
        'Czas oczekiwania',
        'Spedytor',
        'Lider',
        'Kod załadunku',
        'KOD ZAŁ',
        'Kod rozładunku',
        'KOD ROZ',
        'Region pomocnicza załadunek',
        'Region załadunek',
        'Marża/dzień',
        'Przed klientem',
        'Wyświetl w raporcie',
        'Przepinka nowa',
        'Import',
        'Rodzaj pojazdu',
        'Spedycja sprawdzenie MIESIAC',
        'Spedycja przypisanie MIESIAC',
        'Region poprzed. rozładunek pomocnicza',
        'Region poprzed. rozładunek',
        'Region rozładunek pomocnicza',
        'Region rozładunek',
        'Dzień rozładunku',
        'Dzień załadunku',
        'Dzień rozładunku dzień tygodnia',
        'Dzień załadunku dzień tygodnia',
        'Target',
        'Marża - target',
        'Czas trwania',
        'Target * Czas',
        'Różnica target',
        'Tydzień wykres',
        'Punkty support',
        'Punkty zał. po 13',
        'Poprzednie zlecenie',
        'Następne zlecenie',
        'Ile dni w trasie',
        'Liczba aut SPEDYTOR',
        'Liczba aut LIDER',
        'Target miesiac',
        'Aktualny koszt leasingu per auto',
        'Rzeczywisty koszt leasingu per auto',
        'Liczba zleceń per spedytor',
        'Główny spedytor',
        'Marża per zlecenie finalna',
        'Koszt dniówki znormalizowany',
        'Marża znormalizowana',
        'Marża znormalizowana bez leasingu',
        'Ostatni dzień poprzedniego tygodnia',
        'Leasing2',
        'Po kliencie',
        'Zleceniodawca kolko',
        'Trasa kolko',
        'Typ klienta kolko',
        'Korytarz'
    ]
    
    print(f"Prawidłowa kolejność zawiera {len(correct_order)} kolumn")
    
    # Znajdź kolumny do usunięcia (te których nie ma w prawidłowej kolejności)
    columns_to_remove = []
    for col in df.columns:
        if col not in correct_order:
            columns_to_remove.append(col)
    
    if columns_to_remove:
        print(f"Usuwanie {len(columns_to_remove)} kolumn których nie ma w prawidłowej kolejności:")
        for col in columns_to_remove:
            print(f"  - {col}")
        df = df.drop(columns=columns_to_remove)
    
    # Ustaw kolejność zgodnie z prawidłową listą
    available_columns = []
    for col in correct_order:
        if col in df.columns:
            available_columns.append(col)
    
    # Sprawdź czy wszystkie wymagane kolumny są dostępne
    missing_columns = []
    for col in correct_order:
        if col not in df.columns:
            missing_columns.append(col)
    
    if missing_columns:
        print(f"Ostrzeżenie: Brakuje {len(missing_columns)} kolumn:")
        for col in missing_columns:
            print(f"  - {col}")
    
    # Ustaw kolejność kolumn
    df_reordered = df[available_columns]
    
    print(f"Ustawiono kolejność {len(df_reordered.columns)} kolumn")
    
    # Sprawdź pozycję "Rodzaj pojazdu"
    if 'Rodzaj pojazdu' in df_reordered.columns:
        position = df_reordered.columns.get_loc('Rodzaj pojazdu')
        expected_position = correct_order.index('Rodzaj pojazdu')
        print(f"Pozycja 'Rodzaj pojazdu': {position + 1} (powinna być: {expected_position + 1})")
        
        if position == expected_position:
            print("✅ Pozycja 'Rodzaj pojazdu' jest PRAWIDŁOWA!")
        else:
            print("❌ Pozycja 'Rodzaj pojazdu' jest BŁĘDNA!")
    
    return df_reordered

