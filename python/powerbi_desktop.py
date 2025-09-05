"""Uruchamianie Power BI Desktop (PBIX) i odświeżanie raportu.

Uwaga: Power BI Desktop nie posiada oficjalnego, stabilnego API do zdalnego odświeżania PBIX.
W praktyce najpewniejszym rozwiązaniem produkcyjnym jest odświeżanie datasetu w Power BI Service.
Ten moduł umożliwia eksperymentalne, lokalne otwarcie PBIX i próbę wymuszenia odświeżenia.

Scenariusz wsparcia (opcjonalny):
- Otwórz PBIX przez PBIDesktop.exe i czekaj określony czas, aby użytkownik/Power BI wykonał auto-refresh.
- Można też użyć External Tools lub skryptu PowerShell (Tabular Editor / TOM) – poza zakresem tutaj.
"""

from __future__ import annotations

import os
import time
import subprocess
import traceback
from typing import Optional

from config import (
    PBI_PBIX_PATH,
    PBI_DESKTOP_EXE,
    PBI_DESKTOP_TIMEOUT_MIN,
    PBI_DESKTOP_AUTO_REFRESH,
    PBI_DESKTOP_PRE_REFRESH_SEC,
    PBI_DESKTOP_SAVE_AND_CLOSE,
    PBI_DESKTOP_MINIMIZE_INTERRUPTION,
)


def _focus_window(win, force_focus: bool = False) -> bool:
    """Próbuje ustawić fokus na okno PBIDesktop (opcjonalnie).
    
    Args:
        win: Okno do ustawienia fokusu
        force_focus: Czy wymuszać focus (domyślnie False - nie przeszkadza użytkownikowi)
    
    Zwraca True jeśli okno istnieje i można z nim pracować, False w przeciwnym razie.
    """
    try:
        # Sprawdź czy okno nadal istnieje
        if not win.exists(timeout=1):
            return False
        
        # Jeśli włączona jest opcja minimalizacji przeszkadzania i nie wymuszamy fokusu
        if PBI_DESKTOP_MINIMIZE_INTERRUPTION and not force_focus:
            return True
            
        # Jeśli nie wymuszamy fokusu, tylko sprawdzamy istnienie okna
        if not force_focus:
            return True
            
        # Jeśli force_focus=True, ZAWSZE ustawiamy fokus (skróty tego wymagają)
        win.set_focus()
        time.sleep(0.1)
        return True
    except Exception:
        try:
            if not win.exists(timeout=1):
                return False
            if force_focus:
                # Jeśli force_focus=True, ZAWSZE próbujemy ustawić fokus
                win.wrapper_object().set_focus()
                time.sleep(0.1)
            return True
        except Exception:
            return False


def _send_keys_to_window(win, keys: str) -> bool:
    """Wysyła skróty klawiszowe do okna (zawsze przez standardową metodę)."""
    try:
        # Skróty klawiszowe wymagają fokusu, więc używamy standardowej metody pywinauto
        from pywinauto.keyboard import send_keys
        send_keys(keys, pause=0.05)
        return True
        
    except Exception:
        return False


def _find_pbi_desktop_exe() -> Optional[str]:
    candidates = [
        PBI_DESKTOP_EXE.strip() if PBI_DESKTOP_EXE else "",
        r"C:\\Program Files\\Microsoft Power BI Desktop\\bin\\PBIDesktop.exe",
        r"C:\Program Files\WindowsApps\Microsoft.MicrosoftPowerBIDesktop_2.146.1026.0_x64__8wekyb3d8bbwe\bin\PBIDesktop.exe",
    ]
    for path in candidates:
        if not path:
            continue
        # Globbing dla WindowsApps może nie działać – sprawdzamy bez niego
        if os.path.isfile(path):
            return path
    return None


def _connect_to_pbi_window(max_wait_seconds: int = 90):
    """Próbuje połączyć się z oknem Power BI Desktop powtarzając próby w czasie.

    Zwraca krotkę (app, win) lub (None, None) przy niepowodzeniu.
    """
    try:
        from pywinauto import Application  # type: ignore
    except Exception:
        return None, None

    deadline = time.time() + max_wait_seconds
    last_error = None
    while time.time() < deadline:
        try:
            app = Application(backend="uia").connect(title_re=".*Power BI Desktop.*", timeout=5)
            win = app.top_window()
            if win and win.exists():
                if _focus_window(win):
                    return app, win
        except Exception as e:
            last_error = e
            time.sleep(2)
    if last_error:
        print(f"[PowerBI Desktop] Nie udało się połączyć z oknem PBIDesktop: {last_error}")
    return None, None


def _is_refresh_in_progress(win) -> bool:
    """Heurystycznie sprawdza, czy trwa odświeżanie w PBIDesktop.

    Szuka kontrolek ProgressBar/ProgressRing oraz tekstów zawierających
    frazy typu "Odświeżanie"/"Refreshing".
    """
    try:
        for c in win.descendants():
            try:
                info = getattr(c, "element_info", None)
                ctrl_type = getattr(info, "control_type", "") if info else ""
                if ctrl_type in ("ProgressBar", "ProgressRing"):
                    return True
                text = (c.window_text() or "")
                name = getattr(info, "name", "") if info else ""
                test = (text + " " + name).lower()
                if any(x in test for x in ["odświeżanie", "odswiezanie", "refreshing", "refresh in progress"]):
                    return True
            except Exception:
                continue
    except Exception:
        pass
    return False


def _is_refresh_dialog_open(app, win) -> bool:
    """Sprawdza, czy widoczne jest okno dialogowe „Odśwież/Refresh”."""
    try:
        import re
        patterns = [re.compile(r".*Odśwież.*", re.IGNORECASE), re.compile(r".*Odswiez.*", re.IGNORECASE), re.compile(r".*Refresh.*", re.IGNORECASE)]
        # top-level window
        for rx in patterns:
            try:
                if app.window(title_re=rx).exists(timeout=0.5):
                    return True
            except Exception:
                pass
        # child of main window
        for rx in patterns:
            try:
                if win.child_window(title_re=rx, control_type="Window").exists():
                    return True
            except Exception:
                pass
        # „Anuluj/Cancel” przycisk jako wskaźnik dialogu
        try:
            if app.window(title_re=r".*(Odśwież|Odswiez|Refresh).*", found_index=0).child_window(title_re=r".*(Anuluj|Cancel).*", control_type="Button").exists():
                return True
        except Exception:
            pass
    except Exception:
        pass
    return False


def _wait_for_refresh_completion(app, win, timeout_seconds: int, stable_seconds: int = 8) -> bool:
    """Czeka aż zniknie dialog „Odśwież” lub ustanie aktywność (fallback)."""
    deadline = time.time() + max(0, int(timeout_seconds))
    stable_until = None
    saw_dialog_once = False
    while time.time() < deadline:
        if not _focus_window(win, force_focus=False):  # Nie przeszkadzamy użytkownikowi podczas oczekiwania
            print("[PowerBI Desktop] Okno PowerBI zostało zamknięte podczas oczekiwania na odświeżenie.")
            return True
        if _is_refresh_dialog_open(app, win):
            saw_dialog_once = True
            stable_until = None
            time.sleep(1.5)
            continue

        # jeśli wcześniej widzieliśmy dialog i zniknął → koniec
        if saw_dialog_once:
            print("[PowerBI Desktop] Dialog Odśwież zniknął – uznaję zakończenie odświeżania.")
            return True

        # fallback: brak dialogu – użyj heurystyki aktywności
        in_progress = _is_refresh_in_progress(win)
        if not in_progress:
            if stable_until is None:
                stable_until = time.time() + stable_seconds
            if time.time() >= stable_until:
                print("[PowerBI Desktop] Wykryto zakończenie odświeżania (heurystyka fallback).")
                return True
        else:
            stable_until = None
        time.sleep(1.5)
    print("[PowerBI Desktop] Nie wykryto końca odświeżania przed limitem czasu – kontynuuję.")
    return False


def _try_auto_refresh_with_pywinauto(timeout_seconds: int) -> None:
    """Próbuje wywołać Refresh w PBI Desktop przez pywinauto (jeśli dostępne)."""
    try:
        from pywinauto import Application  # type: ignore
    except Exception:
        print("[PowerBI Desktop] pywinauto nie jest zainstalowane – pomijam auto-refresh.")
        return

    try:
        # Daj PBIDesktop czas na wyświetlenie głównego okna
        connect_budget = max(30, min(120, timeout_seconds // 2))
        app, win = _connect_to_pbi_window(connect_budget)
        if not app or not win:
            print("[PowerBI Desktop] Auto-refresh nie powiódł się: brak połączenia z oknem PBIDesktop.")
            return
        # Odczekaj chwilę po otwarciu, zanim spróbujemy kliknąć Odśwież
        pre = max(0, int(PBI_DESKTOP_PRE_REFRESH_SEC))
        if pre:
            print(f"[PowerBI Desktop] Odczekuję {pre}s przed próbą kliknięcia Odśwież...")
            time.sleep(pre)
        # Uruchom odświeżanie WYŁĄCZNIE skrótem Alt, H, R – do 3 prób
        try:
            from pywinauto.keyboard import send_keys  # type: ignore
        except Exception:
            print("[PowerBI Desktop] Brak możliwości wysłania skrótów klawiaturowych.")
            return
        started = False
        for attempt in range(1, 4):
            try:
                if not _focus_window(win, force_focus=True):  # Tutaj potrzebujemy fokusu do wysłania skrótów
                    print(f"[PowerBI Desktop] Okno zostało zamknięte podczas próby {attempt}/3 - przerywam.")
                    break
                send_keys("{VK_MENU}", pause=0.05)
                time.sleep(0.3)
                send_keys("h", pause=0.05)
                time.sleep(0.3)
                send_keys("r", pause=0.05)
                print(f"[PowerBI Desktop] Wysłano Alt,H,R (próba {attempt}/3)")
                time.sleep(1.0)
                if _is_refresh_dialog_open(app, win):
                    print("[PowerBI Desktop] Wykryto okno 'Odśwież' – odświeżanie rozpoczęte.")
                    started = True
                    break
            except Exception as e:
                print(f"[PowerBI Desktop] Próba {attempt}/3 nie powiodła się: {e}")
                time.sleep(1.0)
        if not started:
            print("[PowerBI Desktop] Nie wykryto okna 'Odśwież' po 3 próbach – przechodzę do oczekiwania heurystycznego.")

        # Czekamy na faktyczne zakończenie odświeżania (heurystyka)
        _wait_for_refresh_completion(app, win, timeout_seconds)

        # Po odświeżeniu: zapis i zamknięcie (opcjonalnie)
        if PBI_DESKTOP_SAVE_AND_CLOSE:
            try:
                # Sprawdź czy okno nadal istnieje przed próbą zamknięcia
                if not win.exists(timeout=1):
                    print("[PowerBI Desktop] Okno już zostało zamknięte - pomijam zapis i zamknięcie.")
                    return
                
                print("[PowerBI Desktop] Rozpoczynam zamykanie: Alt+F4 → czekaj 3s → Enter")
                
                # Metoda: Alt+F4, czekaj 3 sekundy, naciśnij Enter
                
                # Krok 1: Ustaw fokus i wyślij Alt+F4
                if not _focus_window(win, force_focus=True):
                    print("[PowerBI Desktop] Okno zostało zamknięte przed Alt+F4.")
                    return
                
                if not _send_keys_to_window(win, "%{F4}"):
                    print("[PowerBI Desktop] Nie udało się wysłać Alt+F4")
                    return
                print("[PowerBI Desktop] Wysłano Alt+F4")
                
                # Krok 2: Czekaj 3 sekundy
                print("[PowerBI Desktop] Czekam 3 sekundy...")
                time.sleep(3.0)
                
                # Krok 3: Ponownie ustaw fokus i wyślij Enter
                if not win.exists(timeout=1):
                    print("[PowerBI Desktop] Okno zostało zamknięte podczas oczekiwania.")
                    return
                    
                if not _focus_window(win, force_focus=True):
                    print("[PowerBI Desktop] Okno zostało zamknięte przed Enter.")
                    return
                
                if not _send_keys_to_window(win, "{ENTER}"):
                    print("[PowerBI Desktop] Nie udało się wysłać Enter")
                    return
                print("[PowerBI Desktop] Wysłano Enter")
                
                # Sprawdź czy okno zostało zamknięte
                time.sleep(1.0)
                if not win.exists(timeout=2):
                    print("[PowerBI Desktop] ✅ Okno zostało pomyślnie zamknięte.")
                else:
                    print("[PowerBI Desktop] ⚠️ Okno nadal istnieje - może wymagać dodatkowej interakcji.")
                    
            except Exception as e:
                print(f"[PowerBI Desktop] Błąd podczas zamykania: {e}")
    except Exception as e:
        print(f"[PowerBI Desktop] Auto-refresh nie powiódł się: {e}")
        traceback.print_exc()


def open_pbix_and_wait() -> None:
    """Otwiera lokalny plik PBIX i czeka określony czas.

    To jedynie pomocnicze otwarcie, nie gwarantuje automatycznego refreshu danych w PBIX.
    Zalecamy docelowo używać odświeżenia datasetu w Power BI Service.
    """
    pbix = (PBI_PBIX_PATH or "").strip()
    if not pbix:
        print("[PowerBI Desktop] Pomijam – brak PBI_PBIX_PATH.")
        return

    if not os.path.exists(pbix):
        print(f"[PowerBI Desktop] Ścieżka PBIX nie istnieje: {pbix}")
        return

    exe = _find_pbi_desktop_exe()
    if not exe:
        print("[PowerBI Desktop] Nie znaleziono PBIDesktop.exe – próbuję otworzyć PBIX domyślną aplikacją...")
        try:
            os.startfile(pbix)  # type: ignore[attr-defined]
            wait_seconds = max(60, PBI_DESKTOP_TIMEOUT_MIN * 60)
            if PBI_DESKTOP_AUTO_REFRESH:
                print(f"[PowerBI Desktop] Próba automatycznego odświeżenia przez pywinauto (czas: {wait_seconds}s)...")
                _try_auto_refresh_with_pywinauto(wait_seconds)
            else:
                print(f"[PowerBI Desktop] Czekam {wait_seconds} s na odświeżenie/załadowanie...")
                time.sleep(wait_seconds)
        except Exception as e:
            print(f"[PowerBI Desktop] Błąd uruchamiania PBIX przez domyślną aplikację: {e}")
        return

    print(f"[PowerBI Desktop] Otwieranie PBIX: {pbix}")
    try:
        subprocess.Popen([exe, pbix], shell=False)
        wait_seconds = max(60, PBI_DESKTOP_TIMEOUT_MIN * 60)
        if PBI_DESKTOP_AUTO_REFRESH:
            print(f"[PowerBI Desktop] Próba automatycznego odświeżenia przez pywinauto (czas: {wait_seconds}s)...")
            _try_auto_refresh_with_pywinauto(wait_seconds)
        else:
            print(f"[PowerBI Desktop] Czekam {wait_seconds} s na odświeżenie/załadowanie...")
            time.sleep(wait_seconds)
    except Exception as e:
        print(f"[PowerBI Desktop] Błąd uruchamiania PBIX: {e}")


__all__ = [
    "open_pbix_and_wait",
]


