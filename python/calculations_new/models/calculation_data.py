"""
Model danych dla calculations - zamienia globalne zmienne na strukturę danych.

Zastępuje 25 globalnych zmiennych z calculations.py:
SLOWNIK_ZLECEN, SPALANIE, CENY_ON, CENY_ADBLUE, STALE_RELACJE, SLOWNIK, 
SYSTEMY, LEASING, KLIENCI, SPEDYCJA, POJAZDY, LIDERZY, REGIONY, 
SLOWNIK_ARKUSZ, WSPOLCZYNNIK_PODWOJNEJ_OBSADY, TARGET_G_W, TARGET_K, 
PRZYPISANIE, HARMONOGRAM_PRACA, HARMONOGRAM_N
"""

from dataclasses import dataclass, field
from typing import Optional
import pandas as pd


@dataclass
class CalculationData:
    """
    Centralna struktura danych dla wszystkich obliczeń.
    
    Zastępuje globalne zmienne z calculations.py, zapewniając:
    - Bezpieczeństwo typów
    - Jasne zależności
    - Łatwiejsze testowanie
    - Brak globalnego stanu
    """
    
    # Podstawowe słowniki danych
    slownik_zlecen: Optional[pd.DataFrame] = None
    spalanie: Optional[pd.DataFrame] = None
    ceny_on: Optional[pd.DataFrame] = None
    ceny_adblue: Optional[pd.DataFrame] = None
    stale_relacje: Optional[pd.DataFrame] = None
    slownik: Optional[pd.DataFrame] = None
    systemy: Optional[pd.DataFrame] = None
    leasing: Optional[pd.DataFrame] = None
    
    # Dane organizacyjne
    klienci: Optional[pd.DataFrame] = None
    spedycja: Optional[pd.DataFrame] = None
    pojazdy: Optional[pd.DataFrame] = None
    liderzy: Optional[pd.DataFrame] = None
    regiony: Optional[pd.DataFrame] = None
    slownik_arkusz: Optional[pd.DataFrame] = None
    
    # Dane obliczeniowe
    wspolczynnik_podwojnej_obsady: Optional[pd.DataFrame] = None
    
    # Macierze targetów
    target_g_w: Optional[pd.DataFrame] = None
    target_k: Optional[pd.DataFrame] = None
    przypisanie: Optional[pd.DataFrame] = None
    
    # Harmonogramy
    harmonogram_praca: Optional[pd.DataFrame] = None
    harmonogram_n: Optional[pd.DataFrame] = None
    
    def is_loaded(self) -> bool:
        """Sprawdza czy podstawowe dane zostały wczytane."""
        return (
            self.slownik_zlecen is not None and 
            not self.slownik_zlecen.empty and
            self.spalanie is not None and 
            not self.spalanie.empty
        )
    
    def get_summary(self) -> dict:
        """Zwraca podsumowanie wczytanych danych."""
        summary = {}
        for field_name, field_value in self.__dict__.items():
            if isinstance(field_value, pd.DataFrame):
                summary[field_name] = {
                    'loaded': field_value is not None and not field_value.empty,
                    'rows': len(field_value) if field_value is not None else 0,
                    'columns': list(field_value.columns) if field_value is not None and not field_value.empty else []
                }
            else:
                summary[field_name] = field_value
        return summary
