"""
Serwis obliczeń związanych z paliwem.

Zawiera funkcje:
- calculate_spalanie_auto
- calculate_cena_paliwa_auto  
- calculate_paliwo_auto
- calculate_spalanie_zlecenie
- calculate_cena_paliwa_zlecenie
- calculate_paliwo_zlecenie
- calculate_adblue_cena
- calculate_adblue

IDENTYCZNA logika jak w oryginalnym calculations.py, ale w architekturze OOP.
"""

import pandas as pd
import numpy as np
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from ...models.calculation_data import CalculationData


class FuelCalculations:
    """
    Serwis obliczeń związanych z paliwem.
    
    Każda funkcja ma identyczną logikę jak w oryginalnym calculations.py,
    ale używa przekazanej struktury danych zamiast globalnych zmiennych.
    """
    
    def calculate_spalanie_auto(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę SPALANIE AUTO (wektoryzacja, 1:1 z logiką apply).
        
        IDENTYCZNA logika jak calculate_spalanie_auto z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny SPALANIE AUTO (wektoryzacja)...")
        
        spalanie_df = data.spalanie
        if spalanie_df is None or len(spalanie_df) == 0:
            print("⚠️ UWAGA: SPALANIE jest puste - sprawdź czy load_all_data() zostało wywołane")
            df['SPALANIE AUTO'] = 0
            return df
        
        rodzaj = df['Rodzaj pojazdu'].astype(str)
        rok_tydz = df['ROK-TYDZIEN'].astype(str)
        poj = df['POJAZD'].astype(str)

        # Flota własna: dokładne dopasowanie (ROK-TYDZIEN, Pojazd) -> SPALANIE
        sf = spalanie_df.copy()
        sf = sf.drop_duplicates(subset=['ROK-TYDZIEN', 'Pojazd'])
        map_fw = sf.set_index(['ROK-TYDZIEN', 'Pojazd'])['SPALANIE']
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
        print(f"✅ Dodano kolumnę SPALANIE AUTO z {len(df)} rekordami")
        return df

    def calculate_cena_paliwa_auto(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę CENA PALIWA AUTO (wektoryzacja, 1:1 z logiką apply).
        
        IDENTYCZNA logika jak calculate_cena_paliwa_auto z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny CENA PALIWA AUTO (wektoryzacja)...")
        
        ceny_df = data.ceny_on
        if ceny_df is None or len(ceny_df) == 0:
            print("⚠️ UWAGA: CENY_ON jest puste - sprawdź czy load_all_data() zostało wywołane")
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
        print(f"✅ Dodano kolumnę CENA PALIWA AUTO z {len(df)} rekordami")
        return df

    def calculate_paliwo_auto(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę PALIWO AUTO (wektoryzacja).
        
        IDENTYCZNA logika jak calculate_paliwo_auto z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny PALIWO AUTO (wektoryzacja)...")
        
        rodzaj = df.get('Rodzaj pojazdu','').astype(str)
        nr_full = df.get('Nr pełny','').astype(str)
        km_mapa = pd.to_numeric(df.get('Km wg. mapy suma',0), errors='coerce').fillna(0)
        km_zlec = pd.to_numeric(df.get('Km zleceniodawcy',0), errors='coerce').fillna(0)
        spal = pd.to_numeric(df.get('SPALANIE AUTO',0), errors='coerce').fillna(0)
        cena = pd.to_numeric(df.get('CENA PALIWA AUTO',0), errors='coerce').fillna(0)
        
        if data.slownik_zlecen is not None and len(data.slownik_zlecen) > 0:
            sc = data.slownik_zlecen[data.slownik_zlecen['km'].notna()].drop_duplicates(subset=['ZLECENIE'])
            km_map = pd.to_numeric(sc.set_index('ZLECENIE')['km'], errors='coerce')
            km_sl = nr_full.map(km_map)
        else:
            km_sl = pd.Series([np.nan]*len(df))
            
        km = np.where(pd.notna(km_sl) & (km_sl > 0), km_sl, np.where(km_mapa != 0, km_mapa, km_zlec))
        df['PALIWO AUTO'] = np.where(rodzaj.eq('Flota własna'), (km/100.0) * spal * cena, 0.0)
        print(f"✅ Dodano kolumnę PALIWO AUTO z {len(df)} rekordami")
        return df

    def calculate_spalanie_zlecenie(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę SPALANIE ZLECENIE (wektoryzacja).
        
        IDENTYCZNA logika jak calculate_spalanie_zlecenie z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny SPALANIE ZLECENIE (wektoryzacja)...")
        
        spalanie_df = data.spalanie
        if spalanie_df is None or len(spalanie_df) == 0:
            print("⚠️ UWAGA: SPALANIE jest puste - sprawdź czy load_all_data() zostało wywołane")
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
        print(f"✅ Dodano kolumnę SPALANIE ZLECENIE z {len(df)} rekordami")
        return df

    def calculate_cena_paliwa_zlecenie(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę CENA PALIWA ZLECENIE (wektoryzacja).
        
        IDENTYCZNA logika jak calculate_cena_paliwa_zlecenie z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny CENA PALIWA ZLECENIE (wektoryzacja)...")
        
        ceny_df = data.ceny_on
        if ceny_df is None or len(ceny_df) == 0:
            print("⚠️ UWAGA: CENY_ON jest puste - sprawdź czy load_all_data() zostało wywołane")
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
        print(f"✅ Dodano kolumnę CENA PALIWA ZLECENIE z {len(df)} rekordami")
        return df

    def calculate_paliwo_zlecenie(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę PALIWO ZLECENIE (wektoryzacja).
        
        IDENTYCZNA logika jak calculate_paliwo_zlecenie z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny PALIWO ZLECENIE (wektoryzacja)...")
        
        rodzaj = df['Rodzaj pojazdu'].astype(str)
        nr_full = df['Nr pełny'].astype(str)
        km_mapa = pd.to_numeric(df['Km wg. mapy suma'], errors='coerce').fillna(0)
        km_zlec = pd.to_numeric(df['Km zleceniodawcy'], errors='coerce').fillna(0)
        spal = pd.to_numeric(df['SPALANIE ZLECENIE'], errors='coerce').fillna(0)
        cena = pd.to_numeric(df['CENA PALIWA AUTO'], errors='coerce').fillna(0)
        
        if data.slownik_zlecen is not None and len(data.slownik_zlecen) > 0:
            sc = data.slownik_zlecen[data.slownik_zlecen['km'].notna()].copy()
            sc = sc.drop_duplicates(subset=['ZLECENIE'])
            km_map = sc.set_index('ZLECENIE')['km']
            km_sl = nr_full.map(km_map)
        else:
            km_sl = pd.Series(index=df.index, dtype=float)
            
        km = np.where(pd.notna(km_sl) & (pd.to_numeric(km_sl, errors='coerce') > 0), pd.to_numeric(km_sl, errors='coerce'), np.where(km_mapa != 0, km_mapa, km_zlec))
        df['PALIWO ZLECENIE'] = np.where(rodzaj.eq('Flota własna'), (spal/100.0) * km * cena, 0.0)
        print(f"✅ Dodano kolumnę PALIWO ZLECENIE z {len(df)} rekordami")
        return df

    def calculate_adblue_cena(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę ADBLUE CENA (wektoryzacja).
        
        IDENTYCZNA logika jak calculate_adblue_cena z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny ADBLUE CENA (wektoryzacja)...")
        
        adblue_df = data.ceny_adblue
        if adblue_df is None or len(adblue_df) == 0:
            print("⚠️ Brak danych CENY_ADBLUE")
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
        print(f"✅ Dodano kolumnę ADBLUE CENA z {len(df)} rekordami")
        return df

    def calculate_adblue(self, df: pd.DataFrame, data: 'CalculationData') -> pd.DataFrame:
        """
        Oblicza kolumnę ADBLUE (wektoryzacja).
        
        IDENTYCZNA logika jak calculate_adblue z calculations.py.
        """
        print("🚀 OPTYMALIZACJA: Obliczanie kolumny ADBLUE (wektoryzacja)...")
        
        rodzaj = df['Rodzaj pojazdu'].astype(str)
        nr_full = df['Nr pełny'].astype(str)
        km_mapa = pd.to_numeric(df['Km wg. mapy suma'], errors='coerce').fillna(0)
        km_zlec = pd.to_numeric(df['Km zleceniodawcy'], errors='coerce').fillna(0)
        cena = pd.to_numeric(df['ADBLUE CENA'], errors='coerce').fillna(0)
        
        if data.slownik_zlecen is not None and len(data.slownik_zlecen) > 0:
            sc = data.slownik_zlecen[data.slownik_zlecen['km'].notna()].copy()
            sc = sc.drop_duplicates(subset=['ZLECENIE'])
            km_map = sc.set_index('ZLECENIE')['km']
            km_sl = nr_full.map(km_map)
        else:
            km_sl = pd.Series(index=df.index, dtype=float)
            
        km = np.where(pd.notna(km_sl) & (pd.to_numeric(km_sl, errors='coerce') > 0), pd.to_numeric(km_sl, errors='coerce'), np.where(km_mapa != 0, km_mapa, km_zlec))
        df['ADBLUE'] = np.where(rodzaj.eq('Flota własna'), (km/100.0) * 3.0 * cena, 0.0)
        print(f"✅ Dodano kolumnę ADBLUE z {len(df)} rekordami")
        return df
