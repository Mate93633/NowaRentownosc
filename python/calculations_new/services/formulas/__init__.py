"""
Serwisy formuł - podzielone tematycznie dla łatwiejszego zarządzania.
"""

from .fuel_calculations import FuelCalculations
from .cost_calculations import CostCalculations
from .basic_calculations import BasicCalculations
from .time_calculations import TimeCalculations
from .target_calculations import TargetCalculations
from .validation_calculations import ValidationCalculations

__all__ = [
    'FuelCalculations',
    'CostCalculations', 
    'BasicCalculations',
    'TimeCalculations',
    'TargetCalculations',
    'ValidationCalculations'
]
