"""Odświeżanie Power Query w skoroszycie Excel i zapis.

Używa COM (win32com) do uruchomienia Excela, załadowania skoroszytu,
wykonania RefreshAll, oczekiwania na zakończenie i zapisania zmian.

Wymaga Windows i zainstalowanego Microsoft Excel.
"""

from __future__ import annotations

import os
import time
from typing import Optional

try:
    import win32com.client  # type: ignore
    import pythoncom  # type: ignore
except Exception as _e:  # pragma: no cover
    win32com = None  # type: ignore
    pythoncom = None  # type: ignore

from config import EXCEL_PQ_WB_PATH, EXCEL_PQ_TIMEOUT_MIN, EXCEL_PQ_VISIBLE


def _wait_for_excel_idle(app, deadline: float) -> None:
    while time.time() < deadline:
        try:
            # xlCalculationStateDone == 0
            if not getattr(app, "CalculateState", 0):
                break
        except Exception:
            pass
        time.sleep(0.5)


def _set_background_query_false(wb) -> None:
    """Ustawia BackgroundQuery=False gdzie to możliwe, aby RefreshAll blokował do końca."""
    try:
        if wb.Connections.Count > 0:
            for conn in wb.Connections:
                try:
                    if hasattr(conn, "ODBCConnection") and conn.ODBCConnection:
                        conn.ODBCConnection.BackgroundQuery = False
                except Exception:
                    pass
                try:
                    if hasattr(conn, "OLEDBConnection") and conn.OLEDBConnection:
                        conn.OLEDBConnection.BackgroundQuery = False
                except Exception:
                    pass
    except Exception:
        pass


def _wait_for_connections_done(wb, deadline: float) -> None:
    """Czeka aż żadne połączenie nie będzie miało stanu 'Refreshing'."""
    while time.time() < deadline:
        busy = False
        try:
            for conn in getattr(wb, "Connections", []) or []:
                try:
                    if hasattr(conn, "ODBCConnection") and conn.ODBCConnection and getattr(conn.ODBCConnection, "Refreshing", False):
                        busy = True
                        break
                except Exception:
                    pass
                try:
                    if hasattr(conn, "OLEDBConnection") and conn.OLEDBConnection and getattr(conn.OLEDBConnection, "Refreshing", False):
                        busy = True
                        break
                except Exception:
                    pass
        except Exception:
            busy = False
        if not busy:
            break
        time.sleep(0.5)


def refresh_excel_power_query(workbook_path: Optional[str] = None, timeout_min: Optional[int] = None, visible: Optional[bool] = None) -> bool:
    if win32com is None or pythoncom is None:
        print("[Excel] Brak win32com – pomijam odświeżanie.")
        return False

    path = (workbook_path or EXCEL_PQ_WB_PATH).strip()
    if not os.path.exists(path):
        print(f"[Excel] Plik nie istnieje: {path}")
        return False

    timeout_sec = max(30, int(60 * (timeout_min if timeout_min is not None else EXCEL_PQ_TIMEOUT_MIN)))
    visible_flag = bool(EXCEL_PQ_VISIBLE if visible is None else visible)

    pythoncom.CoInitialize()
    app = None
    wb = None
    try:
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = visible_flag
        app.DisplayAlerts = False

        print(f"[Excel] Otwieram: {path}")
        wb = app.Workbooks.Open(path, ReadOnly=False)
        if getattr(wb, "ReadOnly", False):
            print("[Excel] Uwaga: plik otwarty jako tylko do odczytu – zapis może się nie powieść.")

        # Refresh All (Power Query, pivoty itp.)
        print("[Excel] Odświeżanie (RefreshAll)...")
        # Wymuś BackgroundQuery=False PRZED wywołaniem RefreshAll
        _set_background_query_false(wb)
        wb.RefreshAll()

        deadline = time.time() + timeout_sec
        # Czekaj aż przestanie się przeliczać/odświeżać
        try:
            # Starsze wersje Excela: CalculateUntilAsyncQueriesDone
            calc_until = getattr(app, "CalculateUntilAsyncQueriesDone", None)
            if callable(calc_until):
                calc_until()
        except Exception:
            pass
        _wait_for_connections_done(wb, deadline)
        _wait_for_excel_idle(app, deadline)

        # Zapisz
        print("[Excel] Zapisuję zmiany...")
        wb.Save()
        print("[Excel] Zapis zakończony.")
        # Dodatkowo zamknij z SaveChanges=True, aby utrwalić wyniki odświeżenia
        try:
            wb.Close(SaveChanges=True)
        except Exception:
            pass
        return True
    except Exception as e:
        print(f"[Excel] Błąd: {e}")
        return False
    finally:
        try:
            if wb is not None:
                # jeśli wciąż otwarty, zamknij bez dodatkowego zapisu (już zapisywaliśmy)
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


__all__ = [
    "refresh_excel_power_query",
]


