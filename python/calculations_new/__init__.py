"""
Nowa architektura calculations z zachowaniem 100% kompatybilności wstecznej.

Ten moduł zastępuje monolityczny calculations.py, dzieląc go na:
- models: Modele danych (zamiana globalnych zmiennych)
- services: Logika biznesowa (obliczenia)
- repositories: Dostęp do danych (Excel)

BACKWARD COMPATIBILITY: Eksportuje te same funkcje co stary calculations.py
"""

from .services.calculation_coordinator import CalculationCoordinator
from .services.column_order_service import ColumnOrderService

# BACKWARD COMPATIBILITY: Eksportuj te same funkcje co stary calculations.py
def calculate_all_formulas(df, df_klienci=None, df_harmonogram_pracy=None, df_harmonogram_N=None, use_parallel=True, n_workers=None, use_defragmentation=True):
    """100% kompatybilna funkcja z calculations.py"""
    coordinator = CalculationCoordinator()
    return coordinator.calculate_all_formulas(
        df, df_klienci, df_harmonogram_pracy, df_harmonogram_N, 
        use_parallel, n_workers, use_defragmentation
    )

def set_correct_column_order(df):
    """100% kompatybilna funkcja z calculations.py"""
    column_service = ColumnOrderService()
    return column_service.set_correct_column_order(df)

__all__ = [
    'calculate_all_formulas',
    'set_correct_column_order',
    'CalculationCoordinator',
    'ColumnOrderService'
]
