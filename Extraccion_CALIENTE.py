
AUTORUN_HARD_J_BLOCK = True

def _autorun_can_exit(j_value, j_threshold):
    try:
        jv = int(j_value)
        jt = int(j_threshold)
    except Exception:
        print("AUTORUN_J_INVALID_VALUES", flush=True)
        return False
    if jv < jt:
        print(f"AUTORUN_BLOCKED_BY_J (J={jv} < {jt})", flush=True)
        return False
    print(f"AUTORUN_ALLOWED_BY_J (J={jv} >= {jt})", flush=True)
    return True

# -*- coding: utf-8 -*-
# extraccion_data_caliente_apuesta.py
# Caliente.mx  Chrome real (perfil persistente)
# v3.2 APUESTA  Flujo estable intacto + CAPTURA EN VIVO a Excel (xlwings)
#               + KeepAlive 1 min (ficha 20  1625) con pausas humanas,
#               doble clic suave y prevencin de apuesta inmediata al arrancar.

import os, re, time, random, sys, json, shutil, subprocess, csv
from typing import Optional, Tuple
from dotenv import load_dotenv
import urllib.request, urllib.parse

def withdraw_calculo_once(sheet):
    """
    Lee saldo desde WITHDRAW_SALDO_CELL, calcula monto con _calc_withdraw_amount,
    escribe en WITHDRAW_MONTO_CELL y devuelve (saldo, monto).

    Además:
      - Si saldo está entre WITHDRAW_SALDO_MIN_CRITICO y WITHDRAW_SALDO_MIN_ALERTA → alerta amarilla.
      - Si saldo <= WITHDRAW_SALDO_MIN_CRITICO → alerta roja (mínimo crítico).
    """
    try:
        saldo = float(sheet.range(WITHDRAW_SALDO_CELL).value or 0)
        monto = _calc_withdraw_amount(saldo)
        sheet.range(WITHDRAW_MONTO_CELL).value = monto
        print(f"💸 Retiro (cálculo): saldo={saldo:.0f} monto={int(monto)} -> {WITHDRAW_MONTO_CELL}")
        if WITHDRAW_SALDO_MIN_CRITICO < saldo <= WITHDRAW_SALDO_MIN_ALERTA:
            print(f"ALERTA_MIN_RANGO (cálculo): saldo={saldo:.2f} entre {WITHDRAW_SALDO_MIN_CRITICO} y {WITHDRAW_SALDO_MIN_ALERTA}")
            try:
                _send_telegram_alert(f"⚠️ Saldo bajo 🟡\n• Origen: Bot Maestro\n• Saldo actual: {saldo:.2f}")
            except Exception as _te:
                print("Telegram alerta mínima (cálculo):", _te)
        elif saldo <= WITHDRAW_SALDO_MIN_CRITICO:
            print(f"ALERTA_MIN_CRITICO (cálculo): saldo={saldo:.2f} <= {WITHDRAW_SALDO_MIN_CRITICO}")
            try:
                _send_telegram_alert(f"🚨 Saldo en mínimo 🙀\n• Origen: Bot Maestro\n• Saldo actual: {saldo:.2f}")
            except Exception as _te:
                print("Telegram alerta crítica (cálculo):", _te)
        return saldo, int(monto)
    except Exception as e:
        print("💸 Retiro (cálculo) error:", e)
        return 0, 0




from playwright.sync_api import sync_playwright, Page, BrowserContext
from playwright._impl._errors import TargetClosedError
from playwright.sync_api import TimeoutError as PWTimeoutError, Error as PWError



def _get_site_page(game_page: Page) -> Page:
    """
    Devuelve una pestaña 'de sitio' ya existente (ventana madre).
    NO abre nuevas ventanas.
    """
    # 1) Intentar usar la BASE_SITE_PAGE guardada
    try:
        base = globals().get("BASE_SITE_PAGE")
    except Exception:
        base = None
    if base is not None:
        try:
            _ = base.context  # fuerza acceso; si está cerrada lanza excepción
            try:
                base.bring_to_front()
            except Exception:
                pass
            return base
        except Exception:
            pass

    # 2) Buscar en el contexto una pestaña de caliente.mx distinta al popup del juego
    try:
        ctx = game_page.context
    except Exception:
        return game_page
    try:
        for p0 in ctx.pages:
            try:
                if p0 is game_page:
                    continue
                u = (p0.url or "").lower()
            except Exception:
                continue
            if "caliente.mx" in u and not any(k in u for k in ("/game", "/table", "/tables", "/andar", "baccarat", "evolution")):
                try:
                    p0.bring_to_front()
                except Exception:
                    pass
                # actualizar BASE_SITE_PAGE por si cambió
                try:
                    globals()["BASE_SITE_PAGE"] = p0
                except Exception:
                    pass
                return p0
    except Exception:
        pass

    # 3) Último recurso: usar la misma pestaña del juego
    return game_page

# === ASYNCIO_QUIETO ===
try:
    import asyncio, sys
    def _as_quiet_exception_handler(loop, context):
        msg = context.get("message", "")
        exc = context.get("exception")
        if isinstance(exc, (BrokenPipeError, ConnectionResetError)):
            return
        if "Future exception was never retrieved" in str(msg):
            return
        try:
            loop.default_exception_handler(context)
        except Exception:
            pass
    class _QuietPolicy(asyncio.DefaultEventLoopPolicy):
        def new_event_loop(self):
            loop = super().new_event_loop()
            try: loop.set_exception_handler(_as_quiet_exception_handler)
            except Exception: pass
            try: loop.set_debug(False)
            except Exception: pass
            return loop
    asyncio.set_event_loop_policy(_QuietPolicy())
except Exception:
    pass

# Excel en vivo
import xlwings as xw

# Motor Markov (M2/M3) en Python
import markov_engine as me


# Anclas del libro original (para no perder el foco en snapshots)
ORIG_BOOK_PATH = None
ORIG_BOOK_NAME = None
BASE_SITE_PAGE = None
_TAIL_ROW = None  # última fila con dato en la columna de resultados

# ================= Cargar .env =================
ENV_PATH = os.path.join(os.getcwd(), ".env_CALIENTE")
load_dotenv(ENV_PATH)

# ================= .env (arranque Caliente) =================
LOGIN_URL  = os.getenv("LOGIN_URL", "https://www.caliente.mx/casino-envivo").strip()
EMAIL      = os.getenv("CASINO_EMAIL", "").strip()
PASSWORD   = os.getenv("CASINO_PASSWORD", "").strip()

KILL_CHROME_ON_START = os.getenv("KILL_CHROME_ON_START", "false").lower() == "true"
USER_DATA_DIR        = os.getenv("CHROME_USER_DATA_DIR", os.path.join(os.getcwd(), "chrome_caliente_session"))

SLOW_MO_MS         = int(os.getenv("SLOW_MO_MS", "120"))
CLICK_TIMEOUT_MS   = int(os.getenv("CLICK_TIMEOUT_MS", "12000"))
PAGE_READY_WAIT_MS = int(os.getenv("PAGE_READY_WAIT_MS", "1800"))

USER_LABEL = os.getenv("SEL_LOGIN_USER_LABEL", "Usuario")
PASS_LABEL = os.getenv("SEL_LOGIN_PASS_LABEL", "Contrasea")
SUBMIT_TXT = os.getenv("SEL_LOGIN_SUBMIT", "Acceder")
DONE_REGEX = os.getenv("SEL_LOGIN_DONE_REGEX", r"Mi\s*Cuenta|Saldo|Cajero|Bienvenido")

OPEN_INSPECTOR_AT_END = os.getenv("OPEN_INSPECTOR_AT_END", "false").lower() == "true"
GUARDAR_Y_LIMPIAR = os.getenv("GUARDAR_Y_LIMPIAR","off").strip().lower() in ("on","true","1")

# Pausas / lobby / mesa (SIN CAMBIOS)
PAUSE_AFTER_OPEN_POPUP_MS = int(os.getenv("PAUSE_AFTER_OPEN_POPUP_MS", "1200"))
PAUSE_BEFORE_LOBBY_MS     = int(os.getenv("PAUSE_BEFORE_LOBBY_MS", "1200"))
PAUSE_AFTER_LOBBY_MS      = int(os.getenv("PAUSE_AFTER_LOBBY_MS", "1600"))
PAUSE_BEFORE_CATEGORY_MS  = int(os.getenv("PAUSE_BEFORE_CATEGORY_MS", "1100"))
PAUSE_AFTER_CATEGORY_MS   = int(os.getenv("PAUSE_AFTER_CATEGORY_MS", "1500"))
PAUSE_BEFORE_TABLE_MS     = int(os.getenv("PAUSE_BEFORE_TABLE_MS", "1300"))
PAUSE_AFTER_TABLE_MS      = int(os.getenv("PAUSE_AFTER_TABLE_MS", "1800"))
PAUSE_BEFORE_RESULTS_MS   = int(os.getenv("PAUSE_BEFORE_RESULTS_MS", "1200"))
PAUSE_AFTER_RESULTS_MS    = int(os.getenv("PAUSE_AFTER_RESULTS_MS", "1300"))

# Popup (opcional)
RESIZE_POPUP           = os.getenv("RESIZE_POPUP", "true").lower() == "true"
POPUP_RESIZE_MODE      = os.getenv("POPUP_RESIZE_MODE", "element").strip()
POPUP_ELEMENT_SELECTOR = os.getenv("POPUP_ELEMENT_SELECTOR", "#main-video-player-108561").strip()
POPUP_EXTRA_W          = int(os.getenv("POPUP_EXTRA_W", "24"))
POPUP_EXTRA_H          = int(os.getenv("POPUP_EXTRA_H", "120"))
POPUP_MIN_W            = int(os.getenv("POPUP_MIN_W", "900"))
POPUP_MIN_H            = int(os.getenv("POPUP_MIN_H", "600"))
POPUP_MAX_W            = int(os.getenv("POPUP_MAX_W", "1920"))
POPUP_MAX_H            = int(os.getenv("POPUP_MAX_H", "1200"))
POPUP_FORCE_ALIGN      = os.getenv("POPUP_FORCE_ALIGN", "").strip().lower()
POPUP_FORCE_DX         = int(os.getenv("POPUP_FORCE_DX", "0") or "0")
POPUP_SHRINK_DX        = int(os.getenv("POPUP_SHRINK_DX", "0") or "0")

# ===== CAPTURA EN VIVO (igual que antes)
EXCEL_MACHOTE_PATH = os.getenv("EXCEL_MACHOTE_PATH", "").strip('"')
EXCEL_MACHOTE_PATH = os.getenv("EXCEL_MACHOTE_PATH", "").strip('"')
SHEET_NAME  = os.getenv("EXCEL_SHEET_NAME", "Machote Juego").strip('"')
COL_LETTER  = os.getenv("EXCEL_COLUMN", "G")
START_ROW   = int(os.getenv("EXCEL_START_ROW", "3"))
EXCEL_SCAN_BACK = int(os.getenv("EXCEL_SCAN_BACK", "30"))
EXCEL_SCAN_FORWARD = int(os.getenv("EXCEL_SCAN_FORWARD", "20"))

IFRAME_SELECTOR        = os.getenv("IFRAME_SELECTOR", "#game-frame iframe")
SEL_RESULTS_TOGGLE     = os.getenv("SELECTOR_RESULTS_TOGGLE", "li:nth-child(4) .sidebar-icon-svg")
SEL_RESULT_LIST        = os.getenv("SELECTOR_RESULT_LIST", ".andarbahar-history-item__cards-label--qxqyg")

READ_PERIOD_BASE = float(os.getenv("READ_PERIOD", "1.2"))
READ_JITTER      = float(os.getenv("READ_PERIOD_JITTER", "0.5"))

# ===== KEEPALIVE (NUEVO  configurable)
KEEPALIVE_ENABLED = os.getenv("KEEPALIVE_ENABLED", "true").lower() == "true"
KEEPALIVE_MINUTES = float(os.getenv("KEEPALIVE_MINUTES", "1"))
KEEPALIVE_HUMAN_DELAY_MS = int(os.getenv("KEEPALIVE_HUMAN_DELAY_MS", "650"))
KEEPALIVE_MAX_RETRIES = int(os.getenv("KEEPALIVE_MAX_RETRIES", "3"))
KEEPALIVE_DOUBLE_CLICK = os.getenv("KEEPALIVE_DOUBLE_CLICK", "true").lower() == "true"
KEEPALIVE_SECOND_CLICK_DELAY_MS = int(os.getenv("KEEPALIVE_SECOND_CLICK_DELAY_MS", "220"))
CHIP_DOUBLE_CLICK = os.getenv("CHIP_DOUBLE_CLICK", "true").lower() == "true"
CHIP_SECOND_CLICK_DELAY_MS = int(os.getenv("CHIP_SECOND_CLICK_DELAY_MS", "140"))
TIMER_SELECTOR = os.getenv("TIMER_SELECTOR", ".round-timers").strip()
TIMER_VISIBLE_TIMEOUT_MS = int(os.getenv("TIMER_VISIBLE_TIMEOUT_MS", "15000"))
TIMER_DELAY_AFTER_VISIBLE_MS = int(os.getenv("TIMER_DELAY_AFTER_VISIBLE_MS", "4000"))
TIMER_RETRY_INTERVAL_MS = int(os.getenv("TIMER_RETRY_INTERVAL_MS", "1000"))

# ===== PREDICCIN (por Excel: G[r]  lee I[r+1]) =====
PRED_ENABLED = os.getenv("PRED_ENABLED", "true").lower() == "true"
PRED_SIGNAL_COL = os.getenv("PRED_SIGNAL_COL", "I").strip()
PRED_LOOKAHEAD_ROWS = int(os.getenv("PRED_LOOKAHEAD_ROWS", "1"))
PRED_DEBOUNCE_MS = int(os.getenv("PRED_DEBOUNCE_MS", "400"))

PRED_USE_TIMER_GATE = os.getenv("PRED_USE_TIMER_GATE", "true").lower() == "true"
PRED_TIMER_DELAY_AFTER_VISIBLE_MS = int(os.getenv("PRED_TIMER_DELAY_AFTER_VISIBLE_MS", "1200"))
PRED_MAX_RETRIES = int(os.getenv("PRED_MAX_RETRIES", "3"))

PRED_ZONE_36_40_CLICKS = int(os.getenv("PRED_ZONE_36_40_CLICKS", "1"))
PRED_ZONE_41_49_CLICKS = int(os.getenv("PRED_ZONE_41_49_CLICKS", "1"))

PRED_CHIP_DEFAULT = os.getenv("PRED_CHIP_DEFAULT", "200").strip()
PRED_CHIP_DOUBLE_CLICK = os.getenv("PRED_CHIP_DOUBLE_CLICK", "false").lower() == "true"
PRED_CHIP_SECOND_CLICK_DELAY_MS = int(os.getenv("PRED_CHIP_SECOND_CLICK_DELAY_MS", "150"))

# Locators de fichas declarados en .env
PRED_CHIP200_LOCATOR1 = os.getenv("PRED_CHIP200_LOCATOR1", "role:img|text:200|use")
PRED_CHIP200_LOCATOR2 = os.getenv("PRED_CHIP200_LOCATOR2", "text:200")
PRED_CHIP500_LOCATOR1 = os.getenv("PRED_CHIP500_LOCATOR1", "role:img|text:500|use")
PRED_CHIP500_LOCATOR2 = os.getenv("PRED_CHIP500_LOCATOR2", "text:500")
PRED_CHIP2000_LOCATOR1 = os.getenv("PRED_CHIP2000_LOCATOR1", "role:img|text:2,000|use")
PRED_CHIP2000_LOCATOR2 = os.getenv("PRED_CHIP2000_LOCATOR2", "text:2,000")
PRED_CHIP2000_LOCATOR1_ALT = (PRED_CHIP2000_LOCATOR1 or "").replace("2,000","2000").replace("2000","2000")
PRED_CHIP2000_LOCATOR2_ALT = (PRED_CHIP2000_LOCATOR2 or "").replace("2,000","2000").replace("2000","2000")
PRED_CHIP2000_LOCATOR1_ALT2 = (PRED_CHIP2000_LOCATOR1 or "").replace("2000","2,000")
PRED_CHIP2000_LOCATOR2_ALT2 = (PRED_CHIP2000_LOCATOR2 or "").replace("2000","2,000")
PRED_CHIP20_LOCATOR1 = os.getenv("PRED_CHIP20_LOCATOR1", "role:img|text:20|use")
PRED_CHIP20_LOCATOR2 = os.getenv("PRED_CHIP20_LOCATOR2", "text:20")


PRED_CHIP100_LOCATOR1 = os.getenv("PRED_CHIP100_LOCATOR1", "role:img|text:100|use")
PRED_CHIP100_LOCATOR2 = os.getenv("PRED_CHIP100_LOCATOR2", "text:100")

# Zonas 3640 y 4149
PRED_ZONE_36_40_PRIMARY = os.getenv("PRED_ZONE_36_40_PRIMARY", ".andarbahar-bet-place--EaTbX.andarbahar-bet-place_card-bet-36-to-40--m2TUA > .andarbahar-bet-place__chip--f2EEx").strip()
PRED_ZONE_36_40_BY_TEXT = os.getenv("PRED_ZONE_36_40_BY_TEXT", "36-40").strip()
PRED_ZONE_36_40_TEXT_NTH = int(os.getenv("PRED_ZONE_36_40_TEXT_NTH", "3"))

PRED_ZONE_41_49_PRIMARY = os.getenv("PRED_ZONE_41_49_PRIMARY", ".andarbahar-bet-place--EaTbX.andarbahar-bet-place_card-bet-41-to-49--dokVv > .andarbahar-bet-place__chip--f2EEx").strip()
PRED_ZONE_41_49_BY_TEXT = os.getenv("PRED_ZONE_41_49_BY_TEXT", "41-49").strip()
PRED_ZONE_41_49_TEXT_NTH = int(os.getenv("PRED_ZONE_41_49_TEXT_NTH", "3"))

KA_DEBOUNCE_ATTEMPT_MS = int(os.getenv("KA_DEBOUNCE_ATTEMPT_MS", "3000"))
KA_LOG_MODE = os.getenv("KA_LOG_MODE","compact").strip().lower()
KA_BUS_FILE = os.getenv("KA_BUS_FILE", "KA_BUS_MAESTRO.txt").strip()

# Watchdog "sin número nuevo" (configurable por .env)
WATCHDOG_ENABLED = os.getenv("WATCHDOG_ENABLED", "true").lower() == "true"
try:
    WATCHDOG_NO_RESULT_SECONDS = int(os.getenv("WATCHDOG_NO_RESULT_SECONDS", "300").strip())
except Exception:
    WATCHDOG_NO_RESULT_SECONDS = 300

# ===== MARKOV (M2/M3) =====
MARKOV_ENABLED = os.getenv("MARKOV_ENABLED", "off").strip().lower() in ("on","true","1")
MARKOV_HISTORY_MAX = int(os.getenv("MARKOV_HISTORY_MAX", "50") or "50")
MARKOV_J_COL = os.getenv("MARKOV_J_COL", "J").strip().upper()
MARKOV_J_OFFSET = int(os.getenv("MARKOV_J_OFFSET", "0") or "0")
MARKOV_WRITE_TO_SHEET = os.getenv("MARKOV_WRITE_TO_SHEET", "on").strip().lower() in ("on","true","1")
MARKOV_COL_M2 = os.getenv("MARKOV_COL_M2", "E").strip().upper()
MARKOV_COL_M3 = os.getenv("MARKOV_COL_M3", "F").strip().upper()


MARKOV_VISTA_M2_SHEET = os.getenv("MARKOV_VISTA_M2_SHEET", "VISTA M2").strip()
MARKOV_VISTA_M3_SHEET = os.getenv("MARKOV_VISTA_M3_SHEET", "VISTA M3").strip()
# Estado interno Markov
_MARKOV_CFG_M2 = None
_MARKOV_CFG_M3 = None
_MARKOV_HIST_G = []
_MARKOV_MODELOS_READY = False  # modelos cargados una sola vez




# ================= RETIRO (solo cálculo por ahora; sin clics) =================
# Withdraw siempre activo; control fino por CLICK/DAEMON/TEST_MODE
WITHDRAW_ENABLED    = True
WITHDRAW_TEST_MODE  = (os.getenv("WITHDRAW_TEST_MODE","on").strip().lower() in ("on","true","1"))

WITHDRAW_SALDO_CELL = os.getenv("WITHDRAW_SALDO_CELL","A1").strip()
WITHDRAW_MONTO_CELL = os.getenv("WITHDRAW_MONTO_CELL","B1").strip()

def _env_as_int(k, dv):
    try: return int((os.getenv(k, str(dv)) or str(dv)).replace(",","").replace("_","").strip())
    except Exception: return int(dv)

WITHDRAW_SALDO_MINIMO = _env_as_int("WITHDRAW_SALDO_MINIMO", 15000)
WITHDRAW_SALDO_MAXIMO = _env_as_int("WITHDRAW_SALDO_MAXIMO", 20000)
WITHDRAW_MIN_PESOS    = _env_as_int("WITHDRAW_MIN_PESOS", 100)
WITHDRAW_SALDO_MIN_ALERTA = _env_as_int("WITHDRAW_SALDO_MIN_ALERTA", 2000)
WITHDRAW_SALDO_MIN_CRITICO  = _env_as_int("WITHDRAW_SALDO_MIN_CRITICO", 1500)
WITHDRAW_COOLDOWN_MS  = _env_as_int("WITHDRAW_COOLDOWN_MS", 30000)

# --- Retiro: control del daemon (desde .env) ---
WITHDRAW_DAEMON = (os.getenv("WITHDRAW_DAEMON","off").strip().lower() in ("on","true","1"))
try:
    WITHDRAW_POLL_SECONDS = int((os.getenv("WITHDRAW_POLL_SECONDS","5") or "5").strip())
except Exception:
    WITHDRAW_POLL_SECONDS = 5

# Paso 2 (clics) — variables ya preparadas pero NO se usan todavía
WITHDRAW_CLICK_ENABLED       = (os.getenv("WITHDRAW_CLICK_ENABLED","off").strip().lower() in ("on","true","1"))
WITHDRAW_STEP_MAX            = max(1, min(7, _env_as_int("WITHDRAW_STEP_MAX", 1)))
WITHDRAW_FOCUS_BACK_TO_GAME  = (os.getenv("WITHDRAW_FOCUS_BACK_TO_GAME","on").strip().lower() in ("on","true","1"))
WITHDRAW_SEL_MI_CUENTA       = os.getenv("WITHDRAW_SEL_MI_CUENTA", "role:link|text:Mi Cuenta").strip()
WITHDRAW_SEL_RETIRAR_LINK    = os.getenv("WITHDRAW_SEL_RETIRAR_LINK", "role:link|text:Retirar").strip()
WITHDRAW_SEL_INPUT_CANTIDAD  = os.getenv("WITHDRAW_SEL_INPUT_CANTIDAD", "role:textbox|text:Cantidad").strip()
WITHDRAW_SEL_BTN_RETIRAR     = os.getenv("WITHDRAW_SEL_BTN_RETIRAR", "role:button|text:Retirar").strip()
WITHDRAW_SEL_POP_RETIRAR     = os.getenv("WITHDRAW_SEL_POP_RETIRAR", "css:#view24528 >> text:Retirar").strip()
WITHDRAW_SEL_POP_ACEPTAR     = os.getenv("WITHDRAW_SEL_POP_ACEPTAR", "text:Aceptar").strip()
WITHDRAW_SEL_POP_CLOSE       = os.getenv("WITHDRAW_SEL_POP_CLOSE", ".micon-close-btn").strip()

# Estado interno
_LAST_WITHDRAW_TS = 0
_LAST_ALERT_SALDO = None
_WD_STOP = False


USE_TIMER_GATE = os.getenv("USE_TIMER_GATE", "true").lower() == "true"


KEEPALIVE_READY_DELAY_MS = int(os.getenv("KEEPALIVE_READY_DELAY_MS", "4000"))
KA_TABLE_CONTAINER = os.getenv("KA_TABLE_CONTAINER", ".andarbahar-digital-table--bOhmx").strip()
KA_SECTOR_PRIMARY  = os.getenv("KA_SECTOR_PRIMARY", ".andarbahar-bet-place--EaTbX.andarbahar-bet-place_card-bet-16-to-25--aoWQB > .andarbahar-bet-place__chip--f2EEx").strip()
try:
    KA_SECTOR_BY_TEXT_INDEX = int(os.getenv("KA_SECTOR_BY_TEXT_INDEX", "3"))
except Exception:
    KA_SECTOR_BY_TEXT_INDEX = 3

# ================= Utils =================
FOCUS_STEAL = os.getenv("FOCUS_STEAL","off").strip().lower() in ("on","true","1")
def _maybe_front(pg):
    if not FOCUS_STEAL:
        return
    try:
        pg.bring_to_front()
    except Exception:
        pass

def log(m): print(m, flush=True)
def clamp(v, lo, hi): return max(lo, min(hi, v))
def human_read_period() -> float: return max(0.25, READ_PERIOD_BASE + random.uniform(-READ_JITTER, READ_JITTER))
def msleep(ms: int): time.sleep(max(0, ms)/1000.0)


_ODAL_LAST_PRINT = {"ts": 0.0, "txt": ""}

def _odal_deposito_watch(page):
    try:
        import time as _t, re as _re
        loc = page.locator("div.default-modal-html--V4HAV").first
        if not loc:
            return False
        try:
            if not loc.is_visible(timeout=150):
                return False
        except Exception:
            return False
        try:
            txt = (loc.inner_text(timeout=300) or "").strip()
        except Exception:
            txt = ""
        if not txt:
            return False
        if not _re.search(r"dep[oó]sito\\s+ha\\s+sido\\s+aprobado", txt, _re.I):
            return False
        now = _t.time()
        prev_txt = _ODAL_LAST_PRINT.get("txt","")
        prev_ts = float(_ODAL_LAST_PRINT.get("ts",0.0) or 0.0)
        if txt != prev_txt or (now - prev_ts) > 8.0:
            _ODAL_LAST_PRINT["txt"] = txt
            _ODAL_LAST_PRINT["ts"] = now
            print("ODAL_DEPOSITO_TXT:", txt, flush=True)
        closed = False
        try:
            btn = page.locator(".micon-close-btn").first
            if btn and btn.is_visible(timeout=150):
                btn.click(timeout=800)
                closed = True
        except Exception:
            pass
        if not closed:
            for sel in (
                'button:has-text("Aceptar")',
                'button:has-text("Entendido")',
                'button:has-text("Cerrar")',
                'button[aria-label*="cerrar" i]',
                'button[aria-label*="close" i]',
            ):
                try:
                    b = page.locator(sel).first
                    if b and b.is_visible(timeout=150):
                        b.click(timeout=900)
                        closed = True
                        break
                except Exception:
                    continue
        if not closed:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
        return True
    except Exception:
        return False


# =============== SO helpers (SIN CAMBIOS) ===============
def graceful_quit_chrome():
    try: subprocess.run(["osascript", "-e", 'tell application "Google Chrome" to quit'], check=False)
    except Exception: pass

def hard_kill_chrome():
    try:
        subprocess.run('pkill -f "Google Chrome"', shell=True, check=False)
        subprocess.run('pkill -f "Google Chrome Helper"', shell=True, check=False)
    except Exception: pass
    log(" 🧹 Chrome cerrado a la fuerza.")

def unlock_profile(user_data_dir: str):
    for rel in ("SingletonLock", "SingletonCookie", "SingletonSocket"):
        p = os.path.join(user_data_dir, rel)
        try:
            if os.path.exists(p): os.remove(p)
        except Exception: pass

def fix_restore_bubble(user_data_dir: str):
    default_dir = os.path.join(user_data_dir, "Default")
    prefs_path  = os.path.join(default_dir, "Preferences")
    os.makedirs(default_dir, exist_ok=True)
    prefs = {}
    if os.path.exists(prefs_path):
        try:
            with open(prefs_path, "r", encoding="utf-8") as f: prefs = json.load(f)
        except Exception:
            try: shutil.copy2(prefs_path, prefs_path + ".bak")
            except Exception: pass
            prefs = {}
    prefs.setdefault("profile", {})
    prefs["profile"]["exit_type"] = "Normal"
    prefs["profile"]["exited_cleanly"] = True
    prefs.setdefault("session", {})
    prefs["session"]["restore_on_startup"] = 0
    try:
        with open(prefs_path, "w", encoding="utf-8") as f: json.dump(prefs, f, ensure_ascii=False, indent=2)
    except Exception: pass

# =============== Playwright (arranque) ===============
def mk_context(play) -> BrowserContext:
    ctx = play.chromium.launch_persistent_context(
        USER_DATA_DIR,
        channel="chrome",
        headless=False,
        slow_mo=SLOW_MO_MS,
        viewport=None,
        args=[
            "--no-first-run","--no-default-browser-check",
            "--disable-blink-features=AutomationControlled",
            "--disable-dev-shm-usage","--disable-session-crashed-bubble",
            "--restore-last-session=false",
        ],
        ignore_default_args=["--enable-automation"],
    )
    ctx.add_init_script("""
        Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
        window.chrome = window.chrome || { runtime: {} };
        const oq = navigator.permissions && navigator.permissions.query;
        if (oq) navigator.permissions.query = (p)=>(
          p.name==='notifications' ? Promise.resolve({state: Notification.permission}) : oq(p)
        );
    """)
    return ctx

# -------- Anti-popups / navegacin (SIN CAMBIOS) --------
def _is_game_like_url(u: str) -> bool:
    if not u: return False
    u = u.lower()
    return any(pat in u for pat in ("/game", "/table", "/tables", "/andar", "baccarat", "live-casino", "evolution"))

def arm_anti_popups(ctx: BrowserContext):
    state = {"armed": True}
    def on_page(p: Page):
        try: p.wait_for_load_state("domcontentloaded", timeout=3000)
        except Exception: pass
        try: url = p.url or ""
        except Exception: url = ""
        if state["armed"]:
            if url.startswith("about:blank") or url.startswith("chrome://newtab") or _is_game_like_url(url):
                try: p.close(); print(f"    Popup no solicitado cerrado: {url}")
                except Exception: pass
    ctx.on("page", on_page)
    return state

def is_trash_url(url: str) -> bool:
    u = (url or "").lower()
    return (u == "" or u.startswith("about:blank") or u.startswith("chrome://newtab"))

def choose_base_page(ctx: BrowserContext) -> Page:
    pages = ctx.pages
    if not pages: return ctx.new_page()
    for p in pages:
        try:
            if "caliente.mx" in (p.url or "").lower(): return p
        except Exception: continue
    for p in reversed(pages):
        try:
            if not is_trash_url(p.url): return p
        except Exception: continue
    return pages[0]

def close_trash_after_delay(ctx: BrowserContext, delay_ms: int):
    time.sleep(max(0, delay_ms) / 1000.0)
    for p in list(ctx.pages):
        try:
            if is_trash_url(p.url): p.close()
        except Exception: pass


def close_others_keep(ctx, keep):
    if isinstance(keep, (list, tuple, set)):
        keep_set = set(keep)
    else:
        keep_set = {keep}
    for p in list(ctx.pages):
        if p in keep_set:
            continue
        try:
            p.close()
        except Exception:
            pass

def wait_site_ready(page: Page):
    page.wait_for_load_state("domcontentloaded", timeout=7000)
    page.wait_for_load_state("networkidle", timeout=7000)
    time.sleep(PAGE_READY_WAIT_MS/1000.0)

def close_cookie_banner(page: Page):
    for sel in ('button:has-text("Aceptar")','button:has-text("Acepto")','button:has-text("Entendido")','[id*="cookie"] button','button[aria-label*="cerrar"]'):
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=600):
                btn.click(); log("    Cookies cerradas."); return
        except Exception: pass

def close_main_banner_popup(page: Page):
    try:
        selectors = [
            ".fn-popup-container.showPopup .micon-close-btn",
            ".popup-container.fn-popup-container.showPopup .micon-close-btn",
            ".micon-close-btn",
            "button[aria-label*=\"cerrar\"]",
            "button:has-text(\"Cerrar\")",
            "button:has-text(\"CERRAR\")",
        ]
        for sel in selectors:
            try:
                btn = page.locator(sel).first
                if btn.is_visible(timeout=600):
                    btn.click(timeout=800)
                    log("    Popup principal cerrado.")
                    time.sleep(0.1)
                    return
            except Exception:
                continue
    except Exception:
        pass

def is_logged_in(page: Page) -> bool:
    try: return page.locator(re.compile(DONE_REGEX, re.I)).first.is_visible(timeout=900)
    except Exception: return False

def find_login_inputs(page: Page):
    user_box = pass_box = None
    for pat in (fr"{USER_LABEL}\s*:?\s*$", fr"^{USER_LABEL}\s*:?\s*"):
        try:
            lb = re.compile(pat, re.I)
            user_box = page.get_by_role("textbox", name=lb).first
            user_box.wait_for(state="visible", timeout=1200); break
        except Exception: user_box = None
    for pat in (fr"{PASS_LABEL}\s*:?\s*$", fr"^{PASS_LABEL}\s*:?\s*"):
        try:
            lb = re.compile(pat, re.I)
            pass_box = page.get_by_role("textbox", name=lb).first
            pass_box.wait_for(state="visible", timeout=1200); break
        except Exception: pass_box = None
    return user_box, pass_box

def auto_login_non_blocking(page: Page):
    if is_logged_in(page):
        log(" 🔒 Sesión ya activa."); return
    close_cookie_banner(page)
    user_box, pass_box = find_login_inputs(page)
    if not (user_box and pass_box):
        log(" ❗ Login no confirmado; continúo con lo visible."); return
    try:
        user_box.fill(EMAIL, timeout=1500); time.sleep(0.1)
        pass_box.fill(PASSWORD, timeout=1500)
        try:
            rec = page.get_by_label(re.compile(r"Recordarme|Recu[e]rdame", re.I)).first
            if rec.is_visible(timeout=600): rec.check(timeout=600)
        except Exception: pass
        page.get_by_role("button", name=re.compile(SUBMIT_TXT, re.I)).first.click(timeout=CLICK_TIMEOUT_MS)
    except Exception: pass
    t0 = time.time()
    while (time.time() - t0) < 2.0:
        if is_logged_in(page): log(" ✅ Sesión iniciada."); break
        time.sleep(0.2)
    if not is_logged_in(page): log(" ❗ Login no confirmado; continúo con lo visible.")

def click_baccarat(page: Page):
    log('4) 🎯 Click en “Baccarat”…')
    wait_site_ready(page)
    page.get_by_role("link", name="Baccarat", exact=True).first.click(timeout=CLICK_TIMEOUT_MS)
    log('   ✅ Navegación hacia "Baccarat" lanzada.')
    page.wait_for_load_state("networkidle", timeout=5000); time.sleep(0.3)


def _odal_close_now(game_page, txt=None):
    try:
        try:
            btn = game_page.locator(".default-modal-layout__close-button, .micon-close-btn, button[aria-label*=Cerrar], button:has-text(\"Cerrar\"), button:has-text(\"Aceptar\")").first
            if btn.is_visible(timeout=200):
                btn.click(timeout=800)
                return True
        except Exception:
            pass
        try:
            game_page.keyboard.press("Escape")
            return True
        except Exception:
            pass
    except Exception:
        pass
    return False

def _odal_deposito_watch_once(game_page, state):
    try:
        body = game_page.locator("div.default-modal-layout__body--reeEI div.default-modal-html--V4HAV").first
        try:
            if not body.is_visible(timeout=120):
                state["armed"] = True
                return False
        except Exception:
            state["armed"] = True
            return False
        try:
            txt = (body.inner_text(timeout=400) or "").strip()
        except Exception:
            txt = ""
        if not txt:
            return False
        if state.get("armed", True):
            state["armed"] = False
            if txt != state.get("last_txt"):
                state["last_txt"] = txt
            try:
                print("ODAL_DEPOSITO_TXT:", txt, flush=True)
            except Exception:
                pass
        try:
            return _odal_close_now(game_page, txt)
        except Exception:
            return False
    except Exception:
        return False
def click_caliente_baccarat_popup(context: BrowserContext, page: Page) -> Page:
    log('5) 🎯 Click en “Caliente Baccarat”…')
    with context.expect_page(timeout=CLICK_TIMEOUT_MS) as new_page_info:
        page.locator("span", has_text="Caliente Baccarat").first.click(timeout=CLICK_TIMEOUT_MS)
    game = new_page_info.value
    try:
        game.wait_for_load_state("domcontentloaded", timeout=6000)
        game.wait_for_load_state("networkidle", timeout=4000)
    except Exception: pass
    try: game.bring_to_front()
    except Exception: pass
    log("   ✅ Juego abierto en ventana/pestaña nueva (conservada).")

    return game

def resize_popup_to_video(game_page: Page):
    """
    Ajusta la ventana del juego usando los parámetros de .env:
      - POPUP_ELEMENT_SELECTOR (si POPUP_RESIZE_MODE == "element")
      - POPUP_EXTRA_W / POPUP_EXTRA_H
      - POPUP_MIN_*/POPUP_MAX_*
      - POPUP_SHRINK_DX
      - POPUP_FORCE_ALIGN / POPUP_FORCE_DX
    """
    if not RESIZE_POPUP:
        return
    try:
        # Tamaño base
        base_w = POPUP_MIN_W
        base_h = POPUP_MIN_H
        if POPUP_RESIZE_MODE == "element":
            try:
                game_page.locator(POPUP_ELEMENT_SELECTOR).first.wait_for(
                    state="visible", timeout=8000
                )
            except Exception:
                log("    No apareció el elemento de video para medir tamaño; uso mínimos.")
            else:
                rect = game_page.evaluate(
                    """
                    (sel) => {
                        const el = document.querySelector(sel);
                        if (!el) return null;
                        const r = el.getBoundingClientRect();
                        return { w: Math.round(r.width), h: Math.round(r.height) };
                    }
                    """,
                    POPUP_ELEMENT_SELECTOR,
                )
                if rect and rect.get("w") and rect.get("h"):
                    base_w = rect["w"]
                    base_h = rect["h"]
                else:
                    log("    No pude obtener dimensiones del video; uso mínimos.")

        # Calcular ancho/alto finales
        w = clamp(base_w + POPUP_EXTRA_W, POPUP_MIN_W, POPUP_MAX_W)
        h = clamp(base_h + POPUP_EXTRA_H, POPUP_MIN_H, POPUP_MAX_H)

        # Recorte extra de ancho
        if POPUP_SHRINK_DX:
            w = clamp(w - POPUP_SHRINK_DX, POPUP_MIN_W, POPUP_MAX_W)

        # Primer intento: resizeTo dentro de la ventana
        try:
            game_page.evaluate(
                "(w, h) => { try { window.resizeTo(w, h); } catch(e) {} }",
                int(w),
                int(h),
            )
        except Exception:
            pass

        # Segundo intento: CDP → setWindowBounds (tamaño + alineación)
        try:
            client = game_page.context.new_cdp_session(game_page)
            info = client.send("Browser.getWindowForTarget")
            win_id = info.get("windowId")
            if win_id:
                bounds = {
                    "windowState": "normal",
                    "width": int(w),
                    "height": int(h),
                }
                # Alinear a la izquierda/derecha si se pide
                if POPUP_FORCE_ALIGN in ("left", "right"):
                    try:
                        screen_w = game_page.evaluate(
                            "() => (window.screen && (window.screen.availWidth || window.screen.width)) || 0"
                        ) or 0
                    except Exception:
                        screen_w = 0
                    if POPUP_FORCE_ALIGN == "left":
                        left = int(POPUP_FORCE_DX)
                    else:
                        left = max(0, int(screen_w) - int(w) + int(POPUP_FORCE_DX))
                    bounds["left"] = left
                    bounds["top"] = 0
                client.send(
                    "Browser.setWindowBounds",
                    {"windowId": win_id, "bounds": bounds},
                )
        except Exception as e:
            log(f"    (CDP setWindowBounds falló: {e})")

        log(f"   🪟 Popup ajustado a ~{int(w)}x{int(h)} según el video/.env.")
    except Exception as e:
        log(f"   ❌ resize_popup_to_video error: {e}")


def click_lobby(game_page: Page):
    log("6) 🧭 Ir al Lobby…")
    time.sleep(PAUSE_BEFORE_LOBBY_MS/1000)
    btn = game_page.locator(".sidebar__bottom-buttons > .sidebar-buttons > .sidebar-buttons__item > .sidebar-icon-svg > use").first
    try: btn.click(timeout=CLICK_TIMEOUT_MS)
    except Exception:
        try: btn.hover(timeout=1000); time.sleep(0.15); btn.click(timeout=CLICK_TIMEOUT_MS)
        except Exception:
            try:
                game_page.evaluate("""sel=>{
                  const el=document.querySelector(sel);
                  if(el){ el.closest('svg, use').dispatchEvent(new MouseEvent('click',{bubbles:true})); return true;}
                  return false;}""", "div.sidebar__bottom-buttons svg use")
            except Exception: pass
    time.sleep(PAUSE_AFTER_LOBBY_MS/1000)
    log("   ✅ Lobby abierto (espera suave).")

def click_category_baccarat(game_page: Page):
    log("7) 🗂️ Categoría Baccarat…")
    time.sleep(PAUSE_BEFORE_CATEGORY_MS/1000)
    cat = game_page.locator("div:nth-child(4) > .game-category--uR_Ot > .game-category__icon--dt35L").first
    try: cat.click(timeout=CLICK_TIMEOUT_MS)
    except Exception:
        try: cat.hover(timeout=1000); time.sleep(0.15); cat.click(timeout=CLICK_TIMEOUT_MS)
        except Exception:
            game_page.evaluate("""()=>{const el=document.querySelector('div:nth-child(4) .game-category__icon--dt35L'); if(el){el.click(); return true;} return false;}""")
    time.sleep(PAUSE_AFTER_CATEGORY_MS/1000)
    log("   ✅ Entré a la categoría Baccarat.")

def click_table_andar_bahar(game_page: Page):
    log("8) 🎯 Abrir mesa Andar/Bahar…")
    time.sleep(PAUSE_BEFORE_TABLE_MS/1000)
    patterns = [r"Andar\s*Bahar", r"andar\s*bahar"]
    for pat in patterns:
        try:
            loc = game_page.get_by_text(re.compile(pat, re.I)).first
            if loc.is_visible(timeout=1200):
                loc.click(timeout=CLICK_TIMEOUT_MS)
                time.sleep(PAUSE_AFTER_TABLE_MS/1000)
                log("   ✅ Mesa Andar/Bahar abierta (por texto directo).")
                return
        except Exception:
            pass
    for idx in range(18, 31):
        sel = f"div:nth-child({idx}) > .table--VDlGr > .table__aspect-ratio-placeholder--wAYhB > .table__body--UIG5w > .table__body-clipped--y2kcT > .table__main-content--NSkLf"
        try:
            box = game_page.locator(sel).first
            txt = box.inner_text(timeout=500)
            if re.search(r"Andar\s*Bahar", txt, re.I):
                try:
                    box.locator(".table-logo--ZiS2f").first.click(timeout=CLICK_TIMEOUT_MS)
                except Exception:
                    box.click(timeout=CLICK_TIMEOUT_MS)
                time.sleep(PAUSE_AFTER_TABLE_MS/1000)
                log(f"   ✅ Mesa Andar/Bahar abierta (scan idx={idx}).")
                return
        except Exception:
            continue
    try:
        game_page.locator("text=Andar Bahar").first.click(timeout=CLICK_TIMEOUT_MS)
        time.sleep(PAUSE_AFTER_TABLE_MS/1000)
        log("   ✅ Mesa Andar/Bahar abierta (fallback).")
        return
    except Exception:
        pass
    log("   ❌ No se pudo abrir la mesa Andar/Bahar.")
def click_results_button(game_page: Page):
    log("9)  Abrir 'Tabla de Resultados'")
    time.sleep(PAUSE_BEFORE_RESULTS_MS/1000)
    sel = f"{SEL_RESULTS_TOGGLE} > use"
    btn = game_page.locator(sel).first
    ok = False
    try: btn.click(timeout=CLICK_TIMEOUT_MS); ok = True
    except Exception:
        try: btn.hover(timeout=1000); time.sleep(0.15); btn.click(timeout=CLICK_TIMEOUT_MS); ok = True
        except Exception:
            try:
                game_page.evaluate("""(s)=>{
                  const use = document.querySelector(s);
                  if(!use) return false;
                  const el = use.closest('li') || use;
                  el.dispatchEvent(new MouseEvent('click',{bubbles:true}));
                  return true;}""", sel)
                ok = True
            except Exception: ok = False
    time.sleep(PAUSE_AFTER_RESULTS_MS/1000)
    log("   " + (" 'Tabla de Resultados' abierta (click OK)." if ok else " No se pudo abrir la 'Tabla de Resultados'."))

# ===================== CAPTURA EN VIVO =====================
RE_NUM = re.compile(r"\d{1,2}")


def _find_sheet_case_insensitive(book, target_name):
    target = (target_name or "").strip()
    if not target:
        return None
    for sh in book.sheets:
        try:
            name = str(sh.name).strip()
        except Exception:
            continue
        if name.lower() == target.lower():
            return sh
    return None

def open_excel():
    app = xw.apps.active or xw.App(visible=True)
    book = None
    target = (EXCEL_MACHOTE_PATH or "").strip()
    if target:
        try:
            norm_target = str(target).lower()
        except Exception:
            norm_target = str(target).lower()
        try:
            for b in app.books:
                try:
                    if str(getattr(b, "fullname", "")).lower() == norm_target:
                        book = b
                        break
                except Exception:
                    continue
        except Exception:
            pass
        if book is None:
            try:
                book = app.books.open(target)
            except Exception as e:
                print("EXCEL_MACHOTE_PATH: no pude abrir el libro indicado:", e)
                book = None
    if book is None:
        book = app.books.active
    sheet = _find_sheet_case_insensitive(book, SHEET_NAME)
    if sheet is None:
        raise KeyError(f"No se encontró la hoja '{SHEET_NAME}' en el libro activo.")
    try:
        sheet.range(f"{COL_LETTER}:{COL_LETTER}").api.HorizontalAlignment = -4108
    except Exception:
        pass
    global ORIG_BOOK_PATH, ORIG_BOOK_NAME
    try:
        ORIG_BOOK_PATH = book.fullname
    except Exception:
        ORIG_BOOK_PATH = None
    ORIG_BOOK_NAME = book.name
    return book, sheet
def next_empty_row(sheet, col, start_row):
    """Devuelve la siguiente fila vacía en la columna `col` usando:
      - Un primer escaneo completo (desde start_row) sólo la primera vez.
      - Luego, una ventana deslizante alrededor de la última fila con dato:
            [TAIL_ROW - EXCEL_SCAN_BACK ... TAIL_ROW + EXCEL_SCAN_FORWARD]
    """
    global _TAIL_ROW

    # 1) Si todavía no sabemos dónde acaba la lista, escaneo completo UNA vez.
    if _TAIL_ROW is None:
        r = start_row
        last_non_empty = None
        while True:
            KA_FIRST_PENDING_CHECK = True
            
            v = sheet.range(f"{col}{r}").value
            if v in (None, ""):
                break
            last_non_empty = r
            r += 1

        if last_non_empty is None:
            # Columna vacía desde start_row
            _TAIL_ROW = start_row - 1
            return start_row

        _TAIL_ROW = last_non_empty
        return last_non_empty + 1

    # 2) Ya tenemos un _TAIL_ROW aproximado → usar ventana deslizante
    lo = max(start_row, _TAIL_ROW - EXCEL_SCAN_BACK)
    hi = _TAIL_ROW + EXCEL_SCAN_FORWARD

    last_non_empty = None

    # Buscar de ABAJO hacia ARRIBA dentro de la ventana
    for r in range(hi, lo - 1, -1):
        v = sheet.range(f"{col}{r}").value
        if v not in (None, ""):
            last_non_empty = r
            break

    if last_non_empty is None:
        # Ventana vacía (por ejemplo, se borraron filas mientras corría).
        # Rehacemos el escaneo completo para re-sincronizar.
        r = start_row
        last_non_empty = None
        while True:
            v = sheet.range(f"{col}{r}").value
            if v in (None, ""):
                break
            last_non_empty = r
            r += 1

        if last_non_empty is None:
            _TAIL_ROW = start_row - 1
            return start_row

        _TAIL_ROW = last_non_empty
        return last_non_empty + 1

    # Actualizar cola y devolver siguiente fila libre
    _TAIL_ROW = last_non_empty
    return last_non_empty + 1

def write_to_excel(sheet, number):
    r = next_empty_row(sheet, COL_LETTER, START_ROW)
    cell = sheet.range(f"{COL_LETTER}{r}")
    cell.value = number
    try:
        cell.api.HorizontalAlignment = -4108
    except Exception:
        pass
    return r

def _num(txt: str) -> Optional[int]:
    m = RE_NUM.search(txt or "")
    if not m: return None
    n = int(m.group())
    return n if 1 <= n <= 50 else None

def pick_game_frame(page: Page):
    try:
        for fr in page.frames:
            try:
                if fr.locator(SEL_RESULT_LIST).count() > 0:
                    return fr
            except Exception:
                continue
    except Exception:
        pass
    try:
        fl = page.frame_locator(IFRAME_SELECTOR)
        if fl: return fl
    except Exception:
        pass
    return page

def open_results_once(scoped) -> None:
    try:
        if scoped.locator(SEL_RESULT_LIST).first.is_visible(timeout=500):
            return
    except Exception:
        pass
    try:
        scoped.locator(SEL_RESULTS_TOGGLE).first.click(timeout=1200)
        time.sleep(0.25)
    except Exception:
        pass

def read_top_pair(scoped) -> Optional[Tuple[int, Optional[int]]]:
    try:
        items = scoped.locator(SEL_RESULT_LIST)
        count = items.count()
        if count == 0: return None
        try: t1 = _num(items.nth(0).inner_text(timeout=800).strip())
        except Exception: t1 = None
        if t1 is None: return None
        t2 = None
        if count >= 2:
            try: t2 = _num(items.nth(1).inner_text(timeout=800).strip())
            except Exception: t2 = None
        return (t1, t2)
    except Exception:
        return None

# ================== RETIRO: helpers de Excel (solo cálculo) ==================
def _read_number_from_cell(sheet, addr: str) -> float:
    """Lee número robusto (int/float/str con comas o %). Devuelve 0 si vacío/no numérico."""
    try:
        v = sheet.range(addr).value
    except Exception:
        return 0.0
    if v is None: 
        return 0.0
    if isinstance(v, (int, float)): 
        return float(v)
    if isinstance(v, str):
        t = v.strip().replace(",", "").replace("_", "").replace("%", "")
        try: 
            return float(t)
        except Exception: 
            return 0.0
    return 0.0

def _write_number_to_cell(sheet, addr: str, value: float):
    try:
        rng = sheet.range(addr)
        rng.value = float(value)
        try:
            rng.number_format = "0"
            rng.api.HorizontalAlignment = -4108
        except Exception:
            pass
    except Exception:
        pass

def _read_saldo_from_game(game_page: Page) -> float:
    """
    Lee el saldo en vivo desde el panel inferior de la mesa
    (locator ".account-panel__section") y devuelve un float.
    Si algo falla, devuelve 0.0.
    """
    try:
        sec = game_page.locator(".account-panel__section").first
        sec.wait_for(state="visible", timeout=5000)
        txt = sec.inner_text(timeout=2000)
    except Exception as e:
        print("Retiro: no pude leer panel de saldo:", e)
        return 0.0

    try:
        # Buscar patrones tipo "$ 7,401.45" dentro del texto
        matches = re.findall(r"\$\s*([\d.,]+)", txt)
        if not matches:
            return 0.0
        raw = matches[-1]
        num = raw.replace(",", "")
        return float(num)
    except Exception as e:
        print("Retiro: no pude parsear saldo:", e)
        return 0.0


def withdraw_from_game_once(game_page: Page):
    """
    Lee el saldo en vivo de la mesa y calcula el monto de retiro
    usando _calc_withdraw_amount. No escribe nada en Excel.
    Devuelve (saldo, monto).
    """
    saldo = _read_saldo_from_game(game_page)
    monto = _calc_withdraw_amount(saldo)
    try:
        print(f"💸 Retiro (en vivo): saldo={saldo:.2f} monto={int(monto)} (min={WITHDRAW_SALDO_MINIMO} max={WITHDRAW_SALDO_MAXIMO})")
    except Exception:
        print("💸 Retiro (en vivo): saldo=", saldo, "monto=", int(monto))
    global _LAST_ALERT_SALDO
    lvl_saldo = round(float(saldo), 2)
    if WITHDRAW_SALDO_MIN_CRITICO < saldo <= WITHDRAW_SALDO_MIN_ALERTA:
        if _LAST_ALERT_SALDO is None or abs(lvl_saldo - _LAST_ALERT_SALDO) >= 0.01:
            try:
                _send_telegram_alert(f"⚠️ Saldo bajo ��\n• Origen: Bot Maestro\n• Saldo actual: {saldo:.2f}")
            except Exception:
                pass
            _LAST_ALERT_SALDO = lvl_saldo
    elif saldo <= WITHDRAW_SALDO_MIN_CRITICO:
        if _LAST_ALERT_SALDO is None or abs(lvl_saldo - _LAST_ALERT_SALDO) >= 0.01:
            try:
                _send_telegram_alert(f"�� Saldo en mínimo 🙀\n• Origen: Bot Maestro\n• Saldo actual: {saldo:.2f}")
            except Exception:
                pass
            _LAST_ALERT_SALDO = lvl_saldo
    else:
        _LAST_ALERT_SALDO = None
    return saldo, int(monto)


def _calc_withdraw_amount(saldo: float) -> int:
    """
    Regla de retiro:
      - Si saldo <= WITHDRAW_SALDO_MINIMO → 0
      - Si WITHDRAW_SALDO_MINIMO < saldo <= WITHDRAW_SALDO_MAXIMO → 0
      - Si saldo > WITHDRAW_SALDO_MAXIMO → retiro = saldo - WITHDRAW_SALDO_MINIMO
      - Si retiro < WITHDRAW_MIN_PESOS → 0

    Así se mantiene una banda cómoda entre MIN y MAX y sólo retiramos
    cuando el saldo se pasa de MAX, dejando la cuenta en MIN.
    """
    try:
        mn = max(0, int(WITHDRAW_SALDO_MINIMO))
        mx = max(mn, int(WITHDRAW_SALDO_MAXIMO))
        mp = max(0, int(WITHDRAW_MIN_PESOS))
    except Exception:
        mn, mx, mp = 15000, 20000, 100

    try:
        s = float(saldo)
    except Exception:
        return 0

    # Hasta el mínimo o dentro de la banda MIN–MAX: no retiramos
    if s <= mn:
        return 0
    if s <= mx:
        return 0

    # Retirar todo lo que excede el mínimo
    amt = int(s - mn)
    if amt < mp:
        return 0
    return amt


def _withdraw_daemon(sheet):
    # Hilo en background:
    # - Cada WITHDRAW_POLL_SECONDS: lee saldo, calcula monto y lo escribe.
    # - No hace clics ni navega. No bloquea Playwright/KA/PRED.
    import time
    print(f"💸 Retiro-daemon: activo cada {WITHDRAW_POLL_SECONDS}s (solo Excel).")
    while True:
        try:
            if globals().get("_WD_STOP"): break
            withdraw_calculo_once(sheet)
        except Exception as _wde:
            print("Retiro-daemon error:", _wde)
        # Sleep fraccionado para poder detener rápido
        for _ in range(max(1, int(WITHDRAW_POLL_SECONDS))):
            if globals().get("_WD_STOP"): break
            time.sleep(1)
# ===================== KEEPALIVE =====================
def _hover_then_click(loc):
    """Click silencioso: sin hover, sin scrollIntoView.
    Intenta eventos JS; si falla, usa .click() normal.
    """
    try:
        ok = loc.evaluate("""(el)=>{ 
            try{
                el.dispatchEvent(new MouseEvent('pointerdown',{bubbles:true}));
                el.dispatchEvent(new MouseEvent('mousedown',{bubbles:true}));
                el.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
                el.dispatchEvent(new MouseEvent('click',{bubbles:true}));
                return true;
            }catch(e){return false;}
        }""")
        if ok:
            return True
    except Exception:
        pass
    try:
        loc.click(timeout=1500)
        return True
    except Exception:
        return False

def _find_chip20_candidates(game_page: Page):
    cands = []
    try: cands.append(game_page.get_by_role("img").filter(has_text=re.compile(r"^20$")).locator("use").first)
    except Exception: pass
    try: cands.append(game_page.get_by_text(re.compile(r"^20$"), exact=False).first)
    except Exception: pass
    try: cands.append(game_page.locator("[class*=chip]").filter(has_text=re.compile(r"^20$")).first)
    except Exception: pass
    return [c for c in cands if c]

def _click_chip20(game_page: Page) -> bool:
    ok_any = False
    for cand in _find_chip20_candidates(game_page):
        try:
            _hover_then_click(cand)
            if CHIP_DOUBLE_CLICK:
                msleep(CHIP_SECOND_CLICK_DELAY_MS)
                cand.click(timeout=1200)
            ok_any = True
            log(" 🎯 Ficha 20: click OK")
            break
        except Exception:
            continue
    if not ok_any:
        log(" No pude hacer click confiable sobre ficha 20.")
    return ok_any

def _click_sector_16_25(game_page: Page) -> bool:
    # 1) selector primario
    try:
        el = game_page.locator(KA_SECTOR_PRIMARY).first
        el.hover(timeout=1200)
        msleep(KEEPALIVE_SECOND_CLICK_DELAY_MS)
        el.click(timeout=1200)
        if KEEPALIVE_DOUBLE_CLICK:
            msleep(KEEPALIVE_SECOND_CLICK_DELAY_MS)
            el.click(timeout=1200)
        log(" 🎯 Sector 16–25 (selector primario): click OK")
        return True
    except Exception:
        pass
    # 2) respaldo por texto
    try:
        tbl = game_page.locator(KA_TABLE_CONTAINER).first
        box = tbl.locator("div").filter(has_text=re.compile(r"^16-25$")).nth(KA_SECTOR_BY_TEXT_INDEX)
        box.hover(timeout=1200)
        msleep(KEEPALIVE_SECOND_CLICK_DELAY_MS)
        box.click(timeout=1200)
        if KEEPALIVE_DOUBLE_CLICK:
            msleep(KEEPALIVE_SECOND_CLICK_DELAY_MS)
            box.click(timeout=1200)
        log(" Sector 1625 (por texto): click OK")
        return True
    except Exception:
        pass
    log(" No pude clickear sector 1625.")
    return False

# --- Timer gate (solo apostar cuando hay timer visible) ---
def _wait_timer(game_page: Page) -> bool:
    """
    Espera hasta que el timer sea visible, con tope de tiempo.
    - Reintenta cada TIMER_RETRY_INTERVAL_MS.
    - Loguea una sola vez al comienzo y luego cada ~10s.
    - Si el timer no aparece en TIMER_MAX_WAIT_SECONDS, abandona la apuesta.
    Devuelve True si el timer aparece, False si se agota el tiempo.
    """
    first_log = True
    last_log = 0
    import time as _t, os as _os
    # Límite máximo de espera configurable por .env (TIMER_MAX_WAIT_SECONDS); por defecto 90s
    try:
        max_wait = int((_os.getenv("TIMER_MAX_WAIT_SECONDS", "90") or "90").strip())
    except Exception:
        max_wait = 90
    max_wait = max(5, max_wait)

    start = _t.time()
    while True:
        try:
            loc = game_page.locator(TIMER_SELECTOR).first
            if loc.is_visible(timeout=500):
                return True
        except Exception:
            pass

        now = _t.time()
        # ¿Se agotó el tiempo máximo de espera?
        if (now - start) >= max_wait:
            log(f"⏱ Timer no apareció en {int(now - start)}s (límite={max_wait}s). Abandono esta apuesta.")
            return False

        if first_log:
            log(" 🕙 Timer aún no visible; esperando…")
            first_log = False
            last_log = now
        elif (now - last_log) >= 10:
            log("sigo esperando timer (cambio de dealer / pausa larga)")
            last_log = now

        _t.sleep(max(0.2, TIMER_RETRY_INTERVAL_MS/1000.0))


def _ka_bus_touch():
    try:
        base = KA_BUS_FILE or "KA_BUS_MAESTRO.txt"
        import os, json, time
        if os.path.isabs(base):
            path = base
        else:
            try:
                here = os.path.dirname(os.path.abspath(__file__))
            except Exception:
                here = os.getcwd()
            path = os.path.join(here, base)
        payload = {"event": "KEEPALIVE", "source": "MAESTRO", "ts": time.time()}
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        os.replace(tmp, path)
    except Exception:
        pass

def try_keepalive(game_page: Page) -> bool:
    try:
        _odal_deposito_watch(game_page)
    except Exception:
        pass
    log(" ⏳ KeepAlive: intentando apuesta (ficha 20 → 16–25)…")
    close_session_modals(game_page)
    log(" 🟡 KeepAlive armado: esperando timer para apostar…")

    if USE_TIMER_GATE:
        for attempt in range(KEEPALIVE_MAX_RETRIES):
            if not _wait_timer(game_page):
                log(f" Timer an no visible; espero {TIMER_DELAY_AFTER_VISIBLE_MS/1000:.1f}s antes de reintentar")
                time.sleep(TIMER_DELAY_AFTER_VISIBLE_MS/1000.0)
                continue
            log(f" 🟢 Timer visible. Esperando {TIMER_DELAY_AFTER_VISIBLE_MS/1000:.1f}s")
            time.sleep(TIMER_DELAY_AFTER_VISIBLE_MS/1000.0)
            break
        else:
            log(" ❌ KeepAlive: no se logró apostar en esta ventana, espero al próximo resultado.")
            return False
    else:
        time.sleep(KEEPALIVE_READY_DELAY_MS/1000.0)

    # 1) tomar ficha (cierra solo el panel de resultados)
    if not _click_chip20(game_page):
        return False
    msleep(max(250, KEEPALIVE_HUMAN_DELAY_MS))  # pausa humana

    # 2) click en sector 1625 (uno o doble suave)
    if not _click_sector_16_25(game_page):
        return False
    msleep(180 + random.uniform(0, 60))
    return True




def _mouse_neutral(game_page):
    try:
        game_page.mouse.move(30, 30)
        time.sleep(0.06)
    except Exception:
        pass





def _withdraw_click_flow(game_page, amount):
    import re, time
    try:
        # 0) Elegir pestaña de sitio (no crear ventana nueva)
        site_page = _get_site_page(game_page)
        try:
            site_page.bring_to_front()
        except Exception:
            pass

        # Asegurar que estamos en caliente.mx
        try:
            cur = (site_page.url or "").lower()
        except Exception:
            cur = ""
        if "caliente.mx" not in cur:
            try:
                site_page.goto("https://www.caliente.mx", timeout=20000)
            except Exception:
                pass

        # Paso 1: Cajero / Mi Cuenta (nuevo flujo)
        try:
            try:
                btn_cajero = site_page.locator("#application > div.page.fn-page.page--menu-children-contains > div.header.fn-header > div.fn-navigation-container.navigation-container.common-head > div.page-header.fn-header-container > div.main-header > div.main-header__common.main-header__common--desktop.common-top > div.common-top-controls > div.main-header__user-buttons > a").first
                btn_cajero.click(timeout=12000)
            except Exception:
                btn_mi_cuenta = site_page.get_by_role(
                    "link", name=re.compile(r"Mi\s*Cuenta", re.I)
                ).first
                btn_mi_cuenta.click(timeout=12000)
        except Exception as e:
            print("Retiro: no pude abrir 'Cajero/Mi Cuenta':", e)
            return False

        # Paso 2: Retirar (sección principal)
        try:
            try:
                link_retirar = site_page.locator("#main-content > div > div.desktop-cashier__header > ul > li:nth-child(2) > a").first
                link_retirar.click(timeout=12000)
            except Exception:
                link_retirar = site_page.get_by_role(
                    "link", name=re.compile(r"Retirar", re.I)
                ).first
                link_retirar.click(timeout=12000)
        except Exception as e:
            print("Retiro: no pude entrar a 'Retirar':", e)
            return False

        # Paso 3: Cantidad (escribir monto y Enter)
        tb = None
        try:
            tb = site_page.get_by_role(
                "textbox", name=re.compile(r"Cantidad", re.I)
            ).first
        except Exception:
            try:
                panel = site_page.locator("div").filter(
                    has_text=re.compile(r"Selecciona la cantidad a retirar", re.I)
                ).first
                tb = panel.get_by_role("textbox").first
            except Exception:
                tb = None

        if not tb:
            print("Retiro: no se encontró el textbox de cantidad.")
            return False

        try:
            tb.click(timeout=8000)
            tb.fill(str(int(amount)))
            try:
                tb.press("Enter")
            except Exception:
                pass
        except Exception as e:
            print("Retiro: no pude llenar cantidad:", e)
            return False

        # Paso 4: Botón Retirar del formulario (best-effort)
        try:
            btn_form = site_page.get_by_role(
                "button", name=re.compile(r"^Retirar$", re.I)
            ).first
            if btn_form.is_visible(timeout=1000):
                try:
                    btn_form.click(timeout=4000)
                    print("Retiro: botón 'Retirar' (formulario) clickeado.")
                except Exception as e:
                    print("Retiro: botón 'Retirar' (formulario) falló:", e)
            else:
                print("Retiro: botón 'Retirar' (formulario) no visible.")
        except Exception as e:
            print("Retiro: no encontré botón 'Retirar' (formulario):", e)

        # Paso 5: Modal "¿Estás seguro que deseas retirar?"
        try:
            modal = site_page.locator("div[id^='view']").filter(
                has_text=re.compile(r"¿Estás seguro que deseas retirar\?", re.I)
            ).first
            if modal.is_visible(timeout=8000):
                print("Retiro: modal de confirmación visible.")
                # Dentro del modal buscar el botón de texto "Retirar"
                try:
                    btn_conf = modal.get_by_text("Retirar", exact=True).first
                except Exception:
                    btn_conf = None

                if btn_conf and btn_conf.is_visible(timeout=2000):
                    try:
                        btn_conf.click(timeout=4000, force=True)
                        print("Retiro: botón 'Retirar' del modal clickeado (get_by_text, force=True).")
                        time.sleep(0.5)
                    except Exception as e:
                        print("Retiro: fallo al clickear 'Retirar' del modal:", e)
                else:
                    print("Retiro: botón 'Retirar' del modal no visible o no encontrado.")
            else:
                print("Retiro: modal de confirmación no visible.")
        except Exception as e:
            print("Retiro: error al manejar modal de confirmación:", e)

        # Paso adicional: manejar modal "Retiro Exitoso"
        try:
            # Buscar modal tipo viewXXX que contenga "Retiro Exitoso"
            modal_ok = site_page.locator("div[id^='view']").filter(
                has_text=re.compile(r"Retiro\s+Exitoso", re.I)
            ).first
            try:
                modal_ok.wait_for(state="visible", timeout=10000)
            except Exception:
                modal_ok = None

            if modal_ok and modal_ok.is_visible(timeout=1000):
                try:
                    # Botón "Aceptar" dentro del mismo modal
                    btn_ok = modal_ok.get_by_text("Aceptar", exact=True).first
                    btn_ok.click(timeout=4000, force=True)
                    print("Retiro: botón 'Aceptar' (Retiro Exitoso) clickeado.")
                    time.sleep(0.4)
                except Exception as e:
                    print("Retiro: fallo al clickear 'Aceptar' en Retiro Exitoso:", e)
            else:
                print("Retiro: modal 'Retiro Exitoso' no visible.")
        except Exception as e:
            print("Retiro: error al manejar modal 'Retiro Exitoso':", e)

        # Paso 6: cerrar panel de Retiro y volver a la mesa
        try:
            try:
                close_btn = site_page.locator(".micon-close-btn").first
            except Exception:
                close_btn = None

            if close_btn and close_btn.is_visible(timeout=1500):
                close_btn.click(timeout=4000)
                print("Retiro: panel de Retiro cerrado con la 'X'.")
                # Sincronización post-retiro (espera a que desaparezca overlay)
                try:
                    import time as _t
                    start_time = _t.time()
                    while _t.time() - start_time < 0.8:
                        try:
                            ov = site_page.locator(".popup-container.fn-popup-container.showPopup").first
                            if not ov.is_visible(timeout=300):
                                break
                        except Exception:
                            break
                        _t.sleep(0.1)
                    print("Retiro: overlay desapareció, flujo sincronizado.")
                except Exception:
                    print("Retiro: overlay no respondió, continuando con cierre.")
            else:
                print("Retiro: no encontré o no pude ver la 'X' para cerrar el panel.")
        except Exception as e:
            print("Retiro: error al intentar cerrar el panel de Retiro:", e)

        # Traer nuevamente al frente la mesa de Andar/Bahar
        try:
            game_page.bring_to_front()
            _mouse_neutral(game_page)
            print("Retiro: mesa de Andar/Bahar al frente de nuevo.")
        except Exception as e:
            print("Retiro: no pude traer al frente la mesa de juego:", e)

        try:
            from datetime import datetime
            import urllib.request, urllib.parse, os
            now_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            token = os.getenv("TELEGRAM_TOKEN","").strip()
            chat = os.getenv("TELEGRAM_CHAT_ID","").strip()
            msg = f"💸 Retiro ejecutado\n• Origen: Bot Maestro\n• Monto: {int(amount)}\n• Hora: {now_str}"
            if token and chat:
                url = f"https://api.telegram.org/bot{token}/sendMessage"
                data = urllib.parse.urlencode({"chat_id": chat, "text": msg}).encode()
                resp = urllib.request.urlopen(url, data=data, timeout=10)
                status = getattr(resp, "status", None)
                print(f"Telegram RETIRO: enviado (status={status}).")
            else:
                print(f"Telegram RETIRO: token/chat vacío token_present={bool(token)} chat_id={chat!r}")
        except Exception as e:
            print("Telegram RETIRO: error:", e)

        return True
    except Exception as e:
        print("Retiro: error general en flujo:", e)
        return False


def _parse_locator(page, spec):
    spec = (spec or "").strip()
    if not spec:
        return None
    try:
        if spec.startswith("role:"):
            parts = spec.split("|")
            role = parts[0].split(":",1)[1]
            loc = page.get_by_role(role)
            for sub in parts[1:]:
                if sub.startswith("text:"):
                    t = sub.split(":",1)[1]
                    loc = loc.filter(has_text=re.compile(rf"^{re.escape(t)}$", re.I))
                elif sub == "use":
                    loc = loc.locator("use")
            return loc.first
        elif spec.startswith("text:"):
            t = spec.split(":",1)[1]
            return page.get_by_text(re.compile(rf"^{re.escape(t)}$", re.I)).first
        else:
            return page.locator(spec).first
    except Exception:
        return None

def _click_once(loc):
    try:
        loc.click(timeout=1500)
        return True
    except Exception:
        return False



def _click_n_times(fn_click, times: int) -> bool:
    times = max(1, int(times) if isinstance(times, (int, float, str)) else 1)
    ok_any = False
    for _ in range(times):
        ok = fn_click()
        ok_any = ok_any or ok
        msleep(max(200, KEEPALIVE_HUMAN_DELAY_MS))  # pausa humana entre clics
    return ok_any
def _click_chip_by_default(game_page):
    spec = []
    # seleccionar set de locators segn PRED_CHIP_DEFAULT (incluye 20)
    if PRED_CHIP_DEFAULT == "20":
        spec = [PRED_CHIP20_LOCATOR1, PRED_CHIP20_LOCATOR2]
    elif PRED_CHIP_DEFAULT == "100":
        spec = [PRED_CHIP100_LOCATOR1, PRED_CHIP100_LOCATOR2]
    elif PRED_CHIP_DEFAULT == "200":
        spec = [PRED_CHIP200_LOCATOR1, PRED_CHIP200_LOCATOR2]
    elif PRED_CHIP_DEFAULT == "500":
        spec = [PRED_CHIP500_LOCATOR1, PRED_CHIP500_LOCATOR2]
    elif PRED_CHIP_DEFAULT == "2000":
        spec = [
            PRED_CHIP2000_LOCATOR1, PRED_CHIP2000_LOCATOR2,
            PRED_CHIP2000_LOCATOR1_ALT, PRED_CHIP2000_LOCATOR2_ALT,
            PRED_CHIP2000_LOCATOR1_ALT2, PRED_CHIP2000_LOCATOR2_ALT2,
        ]
    else:
        spec = [PRED_CHIP20_LOCATOR1, PRED_CHIP20_LOCATOR2]

    for s in spec:
        loc = _parse_locator(game_page, s)
        if not loc:
            continue
        # usar click silencioso (como KA) para evitar brincos y cerrar panel de resultados
        try:
            ok = _hover_then_click(loc)
        except Exception:
            ok = False
        if ok:
            if PRED_CHIP_DOUBLE_CLICK:
                msleep(PRED_CHIP_SECOND_CLICK_DELAY_MS)
                try:
                    loc.click(timeout=1200)
                except Exception:
                    pass
            # misma pausa humana que KA para asentar el layout
            msleep(max(180, KEEPALIVE_HUMAN_DELAY_MS))
            log(f"Ficha {PRED_CHIP_DEFAULT}: click OK")
            return True
    log(f"No se pudo clickear la ficha {PRED_CHIP_DEFAULT}.")
    return False


# --- Seleccin de ficha con confirmacin (doble clic a la ficha; NO apuesta) ---
def _select_chip_with_confirmation(game_page: Page) -> bool:
    ok = _click_chip_by_default(game_page)
    if not ok:
        return False
    # Confirmacin: segundo clic a la MISMA ficha para asegurar seleccin de denominacin
    try:
        msleep(120)
        _click_chip_by_default(game_page)
    except Exception:
        pass
    return True
def _click_zone_36_40(game_page):
    try:
        z = game_page.locator(PRED_ZONE_36_40_PRIMARY).first
        if _click_once(z):
            log("Zona 3640 (primario): click OK")
            return True
    except Exception:
        pass
    try:
        box = game_page.locator("div").filter(has_text=re.compile(rf"^{re.escape(PRED_ZONE_36_40_BY_TEXT)}$", re.I)).nth(PRED_ZONE_36_40_TEXT_NTH)
        if _click_once(box):
            log("Zona 3640 (texto): click OK")
            return True
    except Exception:
        pass
    log("No pude clickear zona 3640.")
    return False

def _click_zone_41_49(game_page):
    try:
        z = game_page.locator(PRED_ZONE_41_49_PRIMARY).first
        if _click_once(z):
            log("Zona 4149 (primario): click OK")
            return True
    except Exception:
        pass
    try:
        box = game_page.locator("div").filter(has_text=re.compile(rf"^{re.escape(PRED_ZONE_41_49_BY_TEXT)}$", re.I)).nth(PRED_ZONE_41_49_TEXT_NTH)
        if _click_once(box):
            log("Zona 4149 (texto): click OK")
            return True
    except Exception:
        pass
    log("No pude clickear zona 4149.")
    return False

def do_prediction_if_signal(sheet, game_page, wrote_row):
    try:
        _odal_deposito_watch(game_page)
    except Exception:
        pass
    """Si I[wrote_row + 1] tiene valor => apostar 1 ficha en 36-40 y 41-49.

    Versión optimizada: justo después de escribir en G[r], esperamos muy poco
    tiempo a que Excel recalcule y luego leemos I[r + PRED_LOOKAHEAD_ROWS].
    """
    try:
        r2 = wrote_row + PRED_LOOKAHEAD_ROWS

        # Pequeña ventana para que Excel termine de recalcular (lectura inversa rápida)
        sig = None
        deadline = time.time() + 0.35  # ~350 ms máximo
        while time.time() < deadline:
            sig = sheet.range(f"{PRED_SIGNAL_COL}{r2}").value
            if sig not in (None, ""):
                break
            time.sleep(0.05)

        has_signal = False
        if isinstance(sig, (int, float)):
            has_signal = True
        elif isinstance(sig, str):
            s = sig.strip().replace("%", "").replace(",", "")
            has_signal = s.isdigit()

        if not has_signal:
            return False

        if PRED_USE_TIMER_GATE:
            if not _wait_timer(game_page):
                log("Timer no visible para PRED; esperar a la próxima ronda.")
                return False
            time.sleep(max(0.2, PRED_TIMER_DELAY_AFTER_VISIBLE_MS/1000.0))

        # Selección de ficha con confirmación (doble clic a la ficha)
        if not _select_chip_with_confirmation(game_page):
            return False
        msleep(max(180, KEEPALIVE_HUMAN_DELAY_MS))

        # Apuesta 1: 36-40 (N veces según .env)
        ok36 = _click_n_times(lambda: _click_zone_36_40(game_page), PRED_ZONE_36_40_CLICKS)
        if not ok36:
            return False
        msleep(max(250, KEEPALIVE_HUMAN_DELAY_MS))

        # Apuesta 2: 41-49 (N veces según .env)
        ok41 = _click_n_times(lambda: _click_zone_41_49(game_page), PRED_ZONE_41_49_CLICKS)
        return ok36 and ok41
    except Exception as e:
        log(f"Predicción error (optimizada): {e}")
        return False



def _markov_load_cfg_from_excel(book, vista_name, label):
    """Lee configuración Markov desde una hoja de Excel (VISTA M2 / VISTA M3).
    Devuelve una lista de dicts (similar a CSV con encabezados) o None si algo falla.
    """
    try:
        if book is None:
            return None
        sh = _find_sheet_case_insensitive(book, vista_name)
        if sh is None:
            print(f"Markov {label}: no encontré hoja '{vista_name}' en el libro; usaré CSV.")
            return None
        used = sh.used_range
        vals = used.value
    except Exception as e:
        print(f"Markov {label}: error leyendo hoja '{vista_name}' desde Excel:", e)
        return None

    if vals is None:
        print(f"Markov {label}: hoja '{vista_name}' vacía; usaré CSV.")
        return None

    # Normalizar a lista de filas (2D)
    if not isinstance(vals, (list, tuple)):
        print(f"Markov {label}: formato inesperado en hoja '{vista_name}'; usaré CSV.")
        return None

    if vals and not isinstance(vals[0], (list, tuple)):
        rows = [list(vals)]
    else:
        rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in vals]

    header = None
    data_rows = []
    for row in rows:
        non_empty = [c for c in row if c not in (None, "")]
        if header is None:
            if not non_empty:
                continue
            header = [(str(c).strip() if c not in (None, "") else "") for c in row]
        else:
            if not non_empty:
                continue
            data_rows.append(row)

    if header is None or not data_rows:
        print(f"Markov {label}: hoja '{vista_name}' sin encabezados o sin datos útiles; usaré CSV.")
        return None

    cfg = []
    for row in data_rows:
        rec = {}
        for idx, key in enumerate(header):
            if not key:
                continue
            val = row[idx] if idx < len(row) else None
            rec[key] = val
        if any(v not in (None, "") for v in rec.values()):
            cfg.append(rec)

    if not cfg:
        print(f"Markov {label}: hoja '{vista_name}' sin filas útiles; usaré CSV.")
        return None

    print(f"Markov {label}: configuración tomada de Excel '{vista_name}' ({len(cfg)} filas).")
    return cfg


def _markov_load_cfg_for(label, sheet, vista_name, csv_loader_fn):
    """Carga configuración Markov:
       1) Intenta primero desde la hoja Excel vista_name.
       2) Si falla o viene vacía, cae al loader CSV original.
    """
    book = None
    try:
        book = getattr(sheet, "book", None)
    except Exception:
        book = None

    cfg = _markov_load_cfg_from_excel(book, vista_name, label)
    if cfg is not None:
        return cfg

    # Fallback: CSV original
    try:
        cfg_csv = csv_loader_fn()
        print(f"Markov {label}: configuración tomada de CSV (fallback).")
        return cfg_csv
    except Exception as e:
        print(f"Markov {label}: error al cargar configuración por CSV:", e)
        return None



def _markov_cfg_from_excel_sheet(book, vista_name, label):
    """
    Lee la configuración Markov (umbrales + filtro J) desde una hoja del MISMO Excel:
      - C5, D5, E5  -> uF, uN, uP
      - E1:F1       -> r1Min, r1Max
      - E2:F2       -> r2Min, r2Max
      - E3          -> modoJ

    Devuelve un me.ConfigMarkov o None si algo falla.
    """
    if book is None:
        print(f"Markov {label}: libro Excel no disponible; usaré CSV.")
        return None

    sh = _find_sheet_case_insensitive(book, vista_name)
    if sh is None:
        print(f"Markov {label}: no encontré hoja '{vista_name}' en el libro; usaré CSV.")
        return None

    try:
        # Conversor robusto igual que en markov_engine._to_float
        to_f = getattr(me, "_to_float", lambda v, default=0.0: default)

        r1Min = to_f(sh.range("E1").value, default=0.0)
        r1Max = to_f(sh.range("F1").value, default=0.0)
        r2Min = to_f(sh.range("E2").value, default=0.0)
        r2Max = to_f(sh.range("F2").value, default=0.0)

        # Normalizar rangos (por si el usuario pone Max/Min al revés)
        if r1Min > r1Max:
            r1Min, r1Max = r1Max, r1Min
        if r2Min > r2Max:
            r2Min, r2Max = r2Max, r2Min

        modoJ_raw = sh.range("E3").value
        try:
            modoJ = int(to_f(modoJ_raw, default=0.0))
        except Exception:
            modoJ = 0

        uF = to_f(sh.range("C5").value, default=0.0)
        uN = to_f(sh.range("D5").value, default=0.0)
        uP = to_f(sh.range("E5").value, default=0.0)

        # Normalizar probabilidad a 0..1 (acepta 0.6 o 60%)
        if uP > 1.0:
            uP = uP / 100.0
        if uP < 0.0:
            uP = 0.0
        if uP > 1.0:
            uP = 1.0

        cfg = me.ConfigMarkov(
            uF=uF,
            uN=uN,
            uP=uP,
            modoJ=modoJ,
            r1Min=r1Min, r1Max=r1Max,
            r2Min=r2Min, r2Max=r2Max,
        )

        try:
            print(f"Markov {label}: cfg Excel uF={cfg.uF} uN={cfg.uN} uP={cfg.uP} modoJ={cfg.modoJ} r1=[{cfg.r1Min},{cfg.r1Max}] r2=[{cfg.r2Min},{cfg.r2Max}]")
        except Exception:
            pass

        print(f"Markov {label}: configuración tomada de Excel '{vista_name}'.")
        return cfg
    except Exception as e:
        print(f"Markov {label}: error leyendo configuración en Excel '{vista_name}':", e)
        return None



def export_vistas_to_csv(book):
    import os, csv as _csv
    if book is None:
        print("CSV Vista: libro Excel no disponible; no exporto.")
        return
    base_dir = os.path.dirname(os.path.abspath(__file__))

    def _norm_rows(vals):
        if vals is None:
            return []
        rows = vals
        if not isinstance(rows, (list, tuple)):
            rows = [[rows]]
        elif rows and not isinstance(rows[0], (list, tuple)):
            rows = [list(rows)]
        else:
            rows = [list(r) if isinstance(r, (list, tuple)) else [r] for r in rows]
        return rows

    def _trim_rows(rows):
        last_idx = -1
        for i, row in enumerate(rows):
            if any(c not in (None, "") for c in row):
                last_idx = i
        if last_idx == -1:
            return []
        return rows[: last_idx + 1]

    vistas = [
        (MARKOV_VISTA_M2_SHEET, "VistaM2.csv"),
        (MARKOV_VISTA_M3_SHEET, "VistaM3.csv"),
    ]

    for vista_name, fname in vistas:
        sh = _find_sheet_case_insensitive(book, vista_name)
        if sh is None:
            print(f"CSV Vista: no encontré hoja '{vista_name}', omito.")
            continue
        try:
            used = sh.used_range
            vals = used.value
        except Exception as e:
            print(f"CSV Vista: error leyendo hoja '{vista_name}': {e}")
            continue

        rows = _norm_rows(vals)
        rows = _trim_rows(rows)

        if not rows:
            print(f"CSV Vista: hoja '{vista_name}' sin filas útiles, omito.")
            continue

        out_path = os.path.join(base_dir, fname)
        try:
            with open(out_path, "w", newline="", encoding="utf-8") as f:
                w = _csv.writer(f)
                for row in rows:
                    w.writerow(["" if c is None else c for c in row])
            print(f"CSV Vista: exporté hoja '{vista_name}' -> {fname} ({len(rows)} filas).")
        except Exception as e:
            print(f"CSV Vista: error al escribir {fname}: {e}")
def _markov_init_if_needed(sheet):

    """Inicializa modelos y configuración Markov.

    - MODELOS M2/M3 (tablas grandes) se cargan UNA sola vez desde CSV.
    - CONFIGURACIÓN (umbrales + filtro J) se lee en vivo desde las hojas
      VISTA M2 / VISTA M3 del MISMO Excel (y si falla, se usa CSV).
    - El historial G (columna G) se reconstruye solo si aún está vacío.
    """
    global _MARKOV_CFG_M2, _MARKOV_CFG_M3, _MARKOV_HIST_G, _MARKOV_MODELOS_READY

    if not MARKOV_ENABLED:
        return False

    # 1) Modelos: solo la primera vez (M2/M3 desde CSV)
    if not _MARKOV_MODELOS_READY:
        try:
            me.init_modelos_markov()
            _MARKOV_MODELOS_READY = True
        except Exception as e:
            print("Markov init: error al cargar modelos:", e)
            return False

    # 2) Configuración: primero Excel (VISTA M2/M3), si falla usamos CSV de respaldo.
    try:
        book = getattr(sheet, "book", None)

        cfg_m2 = _markov_cfg_from_excel_sheet(book, MARKOV_VISTA_M2_SHEET, "M2")
        cfg_m3 = _markov_cfg_from_excel_sheet(book, MARKOV_VISTA_M3_SHEET, "M3")

        # Fallback M2 → CSV
        if cfg_m2 is None:
            try:
                cfg_m2 = me.cargar_config_M2_desde_csv()
                print("Markov M2: configuración tomada de CSV (fallback).")
            except Exception as e:
                print("Markov M2: error al cargar configuración desde CSV:", e)
                cfg_m2 = None

        # Fallback M3 → CSV
        if cfg_m3 is None:
            try:
                cfg_m3 = me.cargar_config_M3_desde_csv()
                print("Markov M3: configuración tomada de CSV (fallback).")
            except Exception as e:
                print("Markov M3: error al cargar configuración desde CSV:", e)
                cfg_m3 = None

        _MARKOV_CFG_M2 = cfg_m2
        _MARKOV_CFG_M3 = cfg_m3

        if (_MARKOV_CFG_M2 is None) or (_MARKOV_CFG_M3 is None):
            print("Markov init: sin configuración válida (M2/M3).")
            return False

    except Exception as e:
        print("Markov init: error al cargar configuración (Excel/CSV):", e)
        _MARKOV_CFG_M2 = None
        _MARKOV_CFG_M3 = None
        return False

    # 3) Historial G: sólo si aún no está en memoria
    if _MARKOV_HIST_G:
        # Ya hay historial cargado, no lo volvemos a recorrer desde Excel.
        return True

    try:
        hist = []
        r = START_ROW
        while True:
            v = sheet.range(f"{COL_LETTER}{r}").value
            if v in (None, ""):
                break
            try:
                n = int(float(v))
            except Exception:
                n = None
            if n is not None:
                hist.append(n)
            r += 1

        if len(hist) > MARKOV_HISTORY_MAX:
            hist = hist[-MARKOV_HISTORY_MAX:]

        _MARKOV_HIST_G = hist
        print(f"Markov init OK (lab): historial G cargado (len={len(_MARKOV_HIST_G)})")
    except Exception as e:
        print("Markov init (lab): no se pudo reconstruir historial G:", e)
        _MARKOV_HIST_G = []

    # Log tamaños de modelos (opcional, informativo)
    try:
        n_m2 = len(getattr(me, "_MODELO_M2", {}) or {})
        n_m3 = len(getattr(me, "_MODELO_M3", {}) or {})
        print(f"Markov modelos: M2={n_m2} secuencias, M3={n_m3} secuencias.")
    except Exception:
        pass

    return True

def _markov_write_predictions(sheet, row_idx, pred_m2, pred_m3):
    """Escribe SOLO el resultado (res) de las predicciones M2/M3 en la hoja.

    - Controlado por MARKOV_WRITE_TO_SHEET (on/off).
    - MARKOV_COL_M2 / MARKOV_COL_M3 indican las columnas destino.
    - IMPORTANTE: escribe en la FILA SIGUIENTE (row_idx + 1),
      porque cada número G[r] predice la jugada r+1.
    """
    if not MARKOV_WRITE_TO_SHEET:
        return

    # La predicción de G[r] se escribe en la fila r+1
    row_next = row_idx + 1

    def _extract_result(pred):
        if pred in (None, ""):
            return None
        if isinstance(pred, dict):
            v = pred.get("res")
            if v is None:
                v = pred.get("resultado")
            if v in (None, ""):
                grp = str(pred.get("grupo", "")).strip()
                if grp.startswith("36"):
                    v = 36
                elif grp.startswith("41"):
                    v = 41
        else:
            v = pred
        try:
            v = int(float(v))
        except Exception:
            pass
        return v

    try:
        v2 = _extract_result(pred_m2)
        v3 = _extract_result(pred_m3)

        if v2 is not None:
            sheet.range(f"{MARKOV_COL_M2}{row_next}").value = v2
        if v3 is not None:
            sheet.range(f"{MARKOV_COL_M3}{row_next}").value = v3
    except Exception as e:
        print("Markov: error al escribir predicciones en Excel:", e)


def _markov_cleanup_deleted_tail_OLD(sheet):
    """
    Limpia las predicciones M2/M3 (columnas MARKOV_COL_M2 / MARKOV_COL_M3)
    cuando borras números al final de la columna G (COL_LETTER) en la hoja
    del Machote.

    Supone que los borrados son de abajo hacia arriba (cola).
    Solo mira una ventana:
      [START_ROW .. START_ROW + MARKOV_HISTORY_MAX + 10]
    """
    if not MARKOV_ENABLED:
        return
    try:
        lo = START_ROW
        hi = START_ROW + MARKOV_HISTORY_MAX + 10

        # Buscar la última fila con dato en G dentro de la ventana
        last_g_row = None
        for r in range(lo, hi + 1):
            v = sheet.range(f"{COL_LETTER}{r}").value
            if v in (None, ""):
                break
            last_g_row = r

        if last_g_row is None:
            # No hay datos en G en la ventana -> limpiar todo el rango E/F
            clear_from = lo
        else:
            # Limpiar predicciones desde la fila siguiente al último G válido
            clear_from = last_g_row + 1

        clear_to = hi + 1  # incluir una fila extra por seguridad

        if clear_from > clear_to:
            return

        rng = sheet.range(f"{MARKOV_COL_M2}{clear_from}:{MARKOV_COL_M3}{clear_to}")
        rng.clear_contents()
    except Exception:
        # silencioso: nunca rompe el BOT
        pass



def _markov_cleanup_deleted_tail(sheet):
    """Sincroniza Markov cuando borras números al final de G.

    Versión optimizada:
      - Usa next_empty_row(...) para localizar la cola real de G sin escanear toda la columna.
      - Limpia predicciones M2/M3 (MARKOV_COL_M2 / MARKOV_COL_M3) por debajo del último G válido,
        solo en una banda compacta.
      - Reconstruye el historial _MARKOV_HIST_G leyendo únicamente los últimos MARKOV_HISTORY_MAX
        valores de G (ventana móvil).
    """
    global _MARKOV_HIST_G
    if not MARKOV_ENABLED:
        return
    try:
        # Localizar la siguiente fila vacía en G usando la ventana deslizante
        next_row = next_empty_row(sheet, COL_LETTER, START_ROW)
        last_g_row = next_row - 1
        if last_g_row < START_ROW:
            last_g_row = None

        # 1) Limpiar E/F por debajo del último G válido
        if last_g_row is None:
            clear_from = START_ROW
        else:
            # No borrar la fila inmediatamente siguiente al último número G,
            # ahí vive la predicción para la próxima jugada.
            clear_from = last_g_row + 2

        # Limpiamos solo una banda razonable por debajo (no toda la columna)
        clear_to = clear_from + MARKOV_HISTORY_MAX + 10

        try:
            rng = sheet.range(f"{MARKOV_COL_M2}{clear_from}:{MARKOV_COL_M3}{clear_to}")
            rng.clear_contents()
        except Exception:
            pass

        # 2) Reconstruir historial usando solo los últimos MARKOV_HISTORY_MAX valores
        hist = []
        if last_g_row is not None:
            base_row = max(START_ROW, last_g_row - MARKOV_HISTORY_MAX + 1)
            for r in range(base_row, last_g_row + 1):
                v = sheet.range(f"{COL_LETTER}{r}").value
                if v in (None, ""):
                    continue
                try:
                    n = int(float(v))
                except Exception:
                    n = None
                if n is not None:
                    hist.append(n)

        # Por si acaso, recortamos a lo máximo permitido
        _MARKOV_HIST_G = hist[-MARKOV_HISTORY_MAX:]
    except Exception:
        # silencioso: nunca rompe el BOT
        pass



def _markov_on_new_number(sheet, wrote_row: int, top: int):
    """Se ejecuta cada vez que capturamos un número nuevo en G."""
    global _MARKOV_HIST_G

    if not MARKOV_ENABLED:
        return

    if not _markov_init_if_needed(sheet):
        return

    # Actualizar historial G en memoria
    try:
        _MARKOV_HIST_G.append(int(top))
    except Exception:
        return

    if len(_MARKOV_HIST_G) > MARKOV_HISTORY_MAX:
        _MARKOV_HIST_G = _MARKOV_HIST_G[-MARKOV_HISTORY_MAX:]

    # Leer J en la fila actual (MACHOTE JUEGO)
    j_val = None
    try:
        addr = f"{MARKOV_J_COL}{wrote_row + MARKOV_J_OFFSET}"
        raw = sheet.range(addr).value
        if raw not in (None, ""):
            s = str(raw).strip().replace("%", "").replace(",", "")
            try:
                j_val = float(s)
            except Exception:
                j_val = None
    except Exception:
        j_val = None

    # Obtener predicciones combinadas M2/M3
    try:
        res = me.obtener_predicciones_markov(
            g_historia=_MARKOV_HIST_G,
            j_val=j_val,
            cfg_m2=_MARKOV_CFG_M2,
            cfg_m3=_MARKOV_CFG_M3,
        )
    except Exception as e:
        print("Markov: error en obtener_predicciones_markov:", e)
        return

    sec2 = res.get("sec_M2")
    p2 = res.get("pred_M2")
    sec3 = res.get("sec_M3")
    p3 = res.get("pred_M3")

    # Escribir predicciones en la hoja (E/F por defecto)
    _markov_write_predictions(sheet, wrote_row, p2, p3)

    # Log compacto en consola (laboratorio)
    if p2 is None and p3 is None:
        print(f"🔮 Markov G={top} | M2 {sec2} → {p2} | M3 {sec3} → {p3} (sin candidato; revisar umbrales/config)")
    else:
        print(f"🔮 Markov G={top} | M2 {sec2} → {p2} | M3 {sec3} → {p3}")


def _disable_animations(game_page: Page):
    try:
        game_page.add_style_tag(content="""
            *{transition:none !important; animation:none !important; scroll-behavior:auto !important;}
            html,body{scroll-behavior:auto !important;}
        """)
    except Exception:
        try:
            game_page.evaluate("""
                (()=>{try{
                    const s=document.createElement('style');
                    s.textContent='*{transition:none!important;animation:none!important;scroll-behavior:auto!important} html,body{scroll-behavior:auto!important}';
                    document.head.appendChild(s);
                }catch(e){} })()
            """)
        except Exception:
            pass

def open_results_fast(game_page: Page):
    try:
        time.sleep(PAUSE_BEFORE_RESULTS_MS/1000.0)
    except Exception:
        pass
    _disable_animations(game_page)
    try:
        game_page.evaluate("""
            (sel)=>{
                const use=document.querySelector(sel)||null;
                const el=use?(use.closest('li')||use):null;
                if(el){
                    el.dispatchEvent(new MouseEvent('pointerdown',{bubbles:true}));
                    el.dispatchEvent(new MouseEvent('mousedown',{bubbles:true}));
                    el.dispatchEvent(new MouseEvent('mouseup',{bubbles:true}));
                    el.dispatchEvent(new MouseEvent('click',{bubbles:true}));
                    return true;
                }
                return false;
            }
        """, f"{SEL_RESULTS_TOGGLE} > use")
    except Exception:
        pass
    ok=False
    try:
        ok = bool(game_page.locator(SEL_RESULT_LIST).first.is_visible(timeout=1200))
    except Exception:
        ok=False
    if not ok:
        try:
            game_page.locator(f"{SEL_RESULTS_TOGGLE} > use").first.click(timeout=1500)
            ok = bool(game_page.locator(SEL_RESULT_LIST).first.is_visible(timeout=1500))
        except Exception:
            ok=False
    try:
        time.sleep(PAUSE_AFTER_RESULTS_MS/1000.0)
    except Exception:
        pass
    log("   ✅ 'Tabla de Resultados' abierta (rápida)." if ok else "    No se pudo abrir la 'Tabla de Resultados' (rpida).")


def _reengage_andar_bahar(context: BrowserContext, game_page: Page):
    try:
        try:
            closed = game_page.is_closed()
        except Exception:
            closed = False
        if not closed:
            return game_page, None
    except Exception:
        pass
    try:
        for p in context.pages:
            try:
                u = (p.url or "").lower()
            except Exception:
                continue
            if "caliente.mx" not in u:
                continue
            if "andar" not in u and "bahar" not in u:
                continue
            try:
                p.bring_to_front()
            except Exception:
                pass
            try:
                close_others_keep(context, [p])
            except Exception:
                pass
            try:
                open_results_fast(p)
            except Exception:
                pass
            try:
                scoped = pick_game_frame(p)
            except Exception:
                scoped = p
            try:
                log("♻️ Reenganche: mesa Andar/Bahar recuperada.")
            except Exception:
                pass
            return p, scoped
    except Exception:
        pass
    try:
        site_page = _get_site_page(game_page)
    except Exception:
        site_page = None
    if site_page is not None:
        try:
            site_page.bring_to_front()
        except Exception:
            pass
        try:
            click_baccarat(site_page)
        except Exception:
            pass
        new_game = None
        try:
            new_game = click_caliente_baccarat_popup(context, site_page)
        except Exception:
            new_game = None
        if new_game is not None:
            try:
                close_others_keep(context, [site_page, new_game])
            except Exception:
                pass
            try:
                time.sleep(PAUSE_AFTER_OPEN_POPUP_MS/1000.0)
            except Exception:
                pass
            try:
                resize_popup_to_video(new_game)
            except Exception:
                pass
            try:
                click_lobby(new_game)
                click_category_baccarat(new_game)
                click_table_andar_bahar(new_game)
                open_results_fast(new_game)
            except Exception:
                pass
            try:
                scoped = pick_game_frame(new_game)
            except Exception:
                scoped = new_game
            try:
                log("♻️ Reenganche: mesa Andar/Bahar reabierta desde cero.")
            except Exception:
                pass
            return new_game, scoped
    return game_page, None

def robust_run(play):

    context = None
    last_err = None
    for i in range(1, 3):
        try:
            # Espera para que la mesa habilite apuestas
            ctx = mk_context(play)
            if len(ctx.pages) > 3:
                log(f"    Ventanas iniciales: {len(ctx.pages)} (toleradas).")
            close_trash_after_delay(ctx, 1200)
            page = choose_base_page(ctx)
            globals()["BASE_SITE_PAGE"] = page
            log(f"1)  Abriendo: {LOGIN_URL}")
            page.goto(LOGIN_URL, wait_until="domcontentloaded")
            wait_site_ready(page)

            anti = arm_anti_popups(ctx)
            auto_login_non_blocking(page); time.sleep(PAGE_READY_WAIT_MS/2000.0)
            close_main_banner_popup(page)


            # --- Cerrar cualquier ventana/popup extra y dejar solo la ventana madre ---

            try:

                close_others_keep(ctx, page)

                close_trash_after_delay(ctx, 200)

                log("   🧼 Limpieza de pop-ups previa a Baccarat: solo queda la ventana madre.")

            except Exception:

                pass

            # Flujo a la mesa (SIN CAMBIOS)
            click_baccarat(page)
            anti["armed"] = False
            game_page = click_caliente_baccarat_popup(ctx, page)
            close_others_keep(ctx, [page, game_page])

            time.sleep(PAUSE_AFTER_OPEN_POPUP_MS/1000)
            resize_popup_to_video(game_page)
            click_lobby(game_page)
            click_category_baccarat(game_page)
            click_table_andar_bahar(game_page)
            open_results_fast(game_page)

            # Abrir Playwright Inspector si est activado en .env
            if OPEN_INSPECTOR_AT_END:
                try:
                    game_page.pause()
                except Exception:
                    pass
            return ctx, game_page
        except (TargetClosedError, PWTimeoutError, PWError, Exception) as e:
            last_err = e
            try:
                if ctx: ctx.close()
            except Exception: pass
            hard_kill_chrome(); unlock_profile(USER_DATA_DIR); time.sleep(1.0)
    raise last_err if last_err else RuntimeError("No se pudo abrir el navegador")

def _excel_click_dialogs():
    try:
        osa = '''
        tell application "System Events"
            if application process "Microsoft Excel" exists then
                tell application process "Microsoft Excel"
                    repeat 15 times
                        try
                            if exists (button "Conceder acceso" of window 1) then click button "Conceder acceso" of window 1
                        end try
                        try
                            if exists (button "Aceptar" of window 1) then click button "Aceptar" of window 1
                        end try
                        delay 0.2
                    end repeat
                end tell
            end if
        end tell
        '''
        import subprocess; subprocess.run(["osascript","-e",osa], check=False)
    except Exception: pass
def guardar_y_limpiar(sheet):
    import os, time, subprocess
    from datetime import datetime
    app  = sheet.book.app
    book = sheet.book

    def _get_hist_path(_book):
        try:
            n = _book.names["HIST_PATH_USER"]; v = n.refers_to
            if isinstance(v, str) and v.startswith("="): v = v[1:]
            v = (v or "").strip().strip('"')
            if v and os.path.exists(v): return v
        except Exception:
            pass
        osa = 'set f to choose file with prompt "Selecciona el HISTORIAL (.xlsm)"\nPOSIX path of f'
        p = subprocess.check_output(["osascript","-e",osa], text=True).strip()
        expr = f'="{p}"'
        try: _book.names.add(name="HIST_PATH_USER", refers_to=expr)
        except Exception:
            try: _book.names["HIST_PATH_USER"].delete()
            except Exception: pass
            _book.names.add(name="HIST_PATH_USER", refers_to=expr)
        return p

    def _used_last_row(ws):
        try: return max(3, ws.used_range.last_cell.row)
        except Exception: return 200

    # ===== 1) Snapshot al HISTORIAL =====
    hist_path = _get_hist_path(book)

    wb_hist = None
    for b in app.books:
        try:
            if os.path.samefile(b.fullname, hist_path):
                wb_hist = b; break
        except Exception:
            pass
    if wb_hist is None:
        wb_hist = app.books.open(hist_path, read_only=False)

    base = datetime.now().strftime("%d%m%Y_%H%M")
    name = base; k = 2
    try:
        existing = [s.name.lower() for s in wb_hist.sheets]
    except Exception:
        existing = []
    while name.lower() in existing:
        name = f"{base}_{k}"; k += 1
    snap = wb_hist.sheets.add(name=name, before=wb_hist.sheets[0])

    src_used = sheet.used_range
    src_used.copy(snap.range("A1"))
    dst_used = snap.used_range
    try: dst_used.value = dst_used.value
    except Exception: pass
    try: dst_used.columns.autofit()
    except Exception: pass
    try: dst_used.rows.autofit()
    except Exception: pass

    wb_hist.save(); time.sleep(0.2); wb_hist.close()

    try:
        sheet.book.activate()
        sheet.activate()
    except Exception:
        pass
    print(f"Snapshot OK → {os.path.basename(hist_path)} :: hoja '{name}'")

    # ===== 2) Limpieza del Machote =====
    try: app.api.ScreenUpdating = False
    except Exception: pass
    try: app.api.EnableEvents   = False
    except Exception: pass
    try: app.api.Calculation    = -4135   # Manual
    except Exception: pass

    lr = _used_last_row(sheet)
    BLOCK = 400

    # A3:J — limpiar datos + quitar relleno
    start = 3
    while start <= lr:
        end = min(lr, start + BLOCK - 1)
        rng = sheet.range(f"A{start}:J{end}")
        try: rng.clear_contents()
        except Exception: pass
        try: rng.color = None
        except Exception:
            try: rng.api.Interior.ColorIndex = -4142
            except Exception: pass
        start = end + 1

    # P3:Q — limpiar todo (contenidos + formatos)
    start = 3
    while start <= lr:
        end = min(lr, start + BLOCK - 1)
        try: sheet.range(f"P{start}:Q{end}").clear()
        except Exception: pass
        start = end + 1

    # Reset de cabeceras y A2
    for addr in ("I1","J1","J2"):
        r = sheet.range(addr)
        r.value = 0
        r.number_format = "0"
        try:
            r.api.HorizontalAlignment = -4108  # centro
            r.api.Font.Bold = True
            r.color = (146,208,80)
        except Exception: pass
    try: sheet.range("A2").clear_contents()
    except Exception: pass

    # Guardar y restaurar Excel
    try: book.save()
    except Exception: pass
    try: app.api.Calculation = -4105  # Automático
    except Exception: pass
    try: app.api.EnableEvents = True
    except Exception: pass
    try: app.api.ScreenUpdating = True
    except Exception: pass

    print("Limpieza OK: Machote reiniciado.")
# === Atexit seguro (Ctrl-C y AUTO_RUN) ===
import atexit

_GL_DONE = False

def _close_excel_after_gl(sheet):
    try:
        book = sheet.book
        app = book.app
    except Exception:
        return
    try:
        book.save()
    except Exception:
        pass
    try:
        book.close()
    except Exception:
        pass
    try:
        if not app.books:
            app.quit()
    except Exception:
        pass

def _gl_run_once(sheet):
    global _GL_DONE
    if _GL_DONE:
        return
    _GL_DONE = True
    try:
        guardar_y_limpiar(sheet)
    except Exception as e:
        print("GUARDAR_LIMPIAR: ERR inesperado:", e)
        try:
            if _is_excel_critical_error(e):
                _send_telegram_alert(f"🚨 😬🫤 🚨 Error Excel/HISTORIAL 🧐\n• Origen: Bot Maestro\n• Detalle: {e}")
        except Exception:
            pass
    try:
        _close_excel_after_gl(sheet)
    except Exception as e:
        print("CLOSE_EXCEL: error inesperado:", e)
    try:
        import time as _t
        _t.sleep(5)
    except Exception:
        pass

def _atexit_guardar_y_limpiar():
    try:
        auto_env = (os.getenv("AUTO_RUN") or os.getenv("AUTORUN","off")).strip().lower()
        do_gl = os.getenv("GUARDAR_Y_LIMPIAR","off").strip().lower() in ("on","1","true")
        if not (do_gl and auto_env in ("on","1","true")):
            return
    except Exception:
        return

    try:
        auto_env = (os.getenv("AUTO_RUN") or os.getenv("AUTORUN","off")).strip().lower()
        do_gl = os.getenv("GUARDAR_Y_LIMPIAR","off").strip().lower() in ("on","1","true")
        if not (do_gl and auto_env in ("on","1","true")):
            return
        import xlwings as xw
        app = xw.apps.active or xw.App(visible=True)
        target_sheet = None
        if ORIG_BOOK_PATH:
            for b in app.books:
                try:
                    if hasattr(b, "fullname") and os.path.samefile(b.fullname, ORIG_BOOK_PATH):
                        target_sheet = b.sheets[SHEET_NAME]
                        break
                except Exception:
                    continue
        if target_sheet is None and ORIG_BOOK_NAME:
            for b in app.books:
                try:
                    if b.name == ORIG_BOOK_NAME:
                        target_sheet = b.sheets[SHEET_NAME]
                        break
                except Exception:
                    continue
        if target_sheet is None:
            for b in app.books:
                try:
                    target_sheet = b.sheets[SHEET_NAME]
                    break
                except Exception:
                    continue
        if target_sheet is None:
            return
        _gl_run_once(target_sheet)
    except Exception as e:
        print("atexit_guardar_y_limpiar: ERR", e)
        try:
            if _is_excel_critical_error(e):
                _send_telegram_alert(f"🚨 😬🫤 🚨 Error Excel/HISTORIAL 🧐\n• Origen: Bot Maestro\n• Detalle: {e}")
        except Exception:
            pass

try:
    atexit.register(_atexit_guardar_y_limpiar)
except Exception:
    pass

# Cierre del daemon de retiro
def _atexit_stop_withdraw_daemon():
    try:
        globals()["_WD_STOP"] = True
    except Exception:
        pass

try:
    atexit.register(_atexit_stop_withdraw_daemon)
except Exception:
    pass


# === MUTE_ASYNCIO_BROKEN_PIPE ===
def _mute_asyncio_shutdown_noise():
    """Silencia solo el ruido de asyncio al apagar (BrokenPipe errno 32)."""
    try:
        import asyncio, logging, os, sys
        loop = asyncio.get_event_loop()
        def _handler(loop, context):
            exc = context.get("exception")
            msg = context.get("message", "")
            try:
                import errno
                err32 = getattr(errno, "EPIPE", 32)
            except Exception:
                err32 = 32
            is_broken = (
                (getattr(exc, "errno", None) == err32) or
                isinstance(exc, BrokenPipeError) or
                ("Broken pipe" in str(exc) if exc else False) or
                ("Broken pipe" in msg)
            )
            if is_broken:
                return  # ignorar
            try:
                loop.default_exception_handler(context)
            except Exception:
                pass
        loop.set_exception_handler(_handler)
        logging.getLogger("asyncio").setLevel(logging.ERROR)
    except Exception:
        pass


def _parse_run_window(s: str):
    """Pequeña utilidad para leer RUN_WINDOW_1=HH:MM-HH:MM."""
    try:
        if not s:
            return None
        s = s.strip()
        if not s:
            return None
        a, b = s.split("-", 1)
        h1, m1 = (int(x) for x in a.split(":", 1))
        h2, m2 = (int(x) for x in b.split(":", 1))
        return h1 * 60 + m1, h2 * 60 + m2
    except Exception:
        return None


def _is_inside_run_window() -> bool:
    """True si la hora local está dentro de algún RUN_WINDOW_X.

    - Si AUTO_RUN está apagado o no hay ventanas, devolvemos True (no restringe).
    """
    auto_env = (os.getenv("AUTO_RUN") or os.getenv("AUTORUN", "off")).strip().lower()
    if auto_env not in ("on", "1", "true"):
        return True

    from datetime import datetime
    now = datetime.now()
    mins = now.hour * 60 + now.minute

    windows = []
    for key in ("RUN_WINDOW_1", "RUN_WINDOW_2", "RUN_WINDOW_3", "RUN_WINDOW_4"):
        w = _parse_run_window(os.getenv(key, ""))
        if w:
            windows.append(w)

    if not windows:
        return True

    for start, end in windows:
        if start <= end:
            if start <= mins <= end:
                return True
        else:
            # Ventana que cruza medianoche (por si acaso)
            if mins >= start or mins <= end:
                return True
    return False





def _autorun_j_ready(sheet) -> bool:
    try:
        raw = os.getenv("AUTORUN_J_UMBRAL_Disparador", "").strip()
        if not raw:
            return True
        try:
            umbral = int(float(raw))
        except Exception:
            umbral = int(raw)
    except Exception:
        umbral = 0
    if umbral <= 0:
        return True
    try:
        next_row = next_empty_row(sheet, COL_LETTER, START_ROW)
        last_row = next_row - 1
        if last_row < START_ROW:
            return False
        cell = sheet.range(f"J{last_row}")
        val = cell.value
        if val is None or val == "":
            return False
        try:
            j_val = float(val)
        except Exception:
            try:
                j_val = float(str(val).strip())
            except Exception:
                return False
        return j_val > umbral
    except Exception as e:
        print("AUTO_RUN J_UMBRAL: error al leer J:", e)
        return True


def close_session_modals(game_page):
    try:
        btn = game_page.locator('button[data-automation-locator="popup.button.resolve"]').first
    except Exception as _e:
        print('MODAL_BLOCK_ERR', type(_e).__name__)
        return
    for _i in range(3):
        try:
            if btn.is_visible(timeout=300):
                btn.click(timeout=1200)
                try:
                    game_page.wait_for_timeout(250)
                except Exception:
                    pass
                print('MODAL_CERRADO', _i+1)
            else:
                if _i == 0:
                    print('MODAL_NO_VISIBLE')
                break
        except Exception as _se:
            print('MODAL_ERR', type(_se).__name__)
            try:
                game_page.wait_for_timeout(250)
            except Exception:
                pass

def main():
    _mute_asyncio_shutdown_noise()
    print(f" 📄 Usando variables desde {ENV_PATH}")

    if KILL_CHROME_ON_START:
        hard_kill_chrome(); time.sleep(0.4)

    os.makedirs(USER_DATA_DIR, exist_ok=True)
    unlock_profile(USER_DATA_DIR); fix_restore_bubble(USER_DATA_DIR)

    # Excel
    try:
        book, sheet = open_excel()
        print(f" ✅ Excel listo en hoja: {SHEET_NAME} (columna {COL_LETTER})")

        try:
            _send_telegram_alert("🔔 Prueba Telegram desde Bot Maestro (startup)")
        except Exception:
            print("Telegram test: error en startup, revisa token/chat_id.")


        # Exportar VISTAS M2/M3 a CSV en cada arranque
        try:
            export_vistas_to_csv(book)
        except Exception as _exv:
            print("CSV Vista: error al exportar VISTAS:", _exv)

        # ► Parche W3: iniciar daemon paralelo de retiro (sólo Excel)
        try:
            if WITHDRAW_DAEMON:
                import threading
                _t_wd = threading.Thread(target=_withdraw_daemon, args=(sheet,), daemon=True)
                _t_wd.start()
                print("💸 Retiro-daemon: iniciado.")
            else:
                print("💸 Retiro-daemon: desactivado por env.")
        except Exception as _w3e:
            print("Retiro-daemon no pudo iniciar:", _w3e)
    except KeyError as e:
        print(f" ❌ No encuentro la hoja '{SHEET_NAME}'. Abre el Excel correcto o cambia EXCEL_SHEET_NAME en .env_caliente_apuesta.")
        try:
            _send_telegram_alert(f"🚨 ��🫤 🚨 Excel/Machote no disponible 🧐\n• Origen: Bot Maestro\n• Detalle: {e}")
        except Exception:
            pass
        return

    with sync_playwright() as p:
        context, game_page = robust_run(p)

        print(" ℹ️ Panel 'Resultados': puede estar cerrado; igual se lee.")
        scoped = pick_game_frame(game_page)
        open_results_once(scoped)

        # Timestamps para KeepAlive
        last_result_ts = None
        last_keepalive_ts = None
        last_bet_ts = None
        keepalive_period_s = max(10, int(KEEPALIVE_MINUTES * 60))
        KA_FIRST_PENDING_BLOCK = True
        def _ka_try_first_pending(now_ts, last_bet_ts, last_keepalive_ts):
            nonlocal first_keepalive_pending, first_keepalive_done, first_keepalive_next_ts
            if not first_keepalive_pending or first_keepalive_done:
                return last_bet_ts, last_keepalive_ts
            if last_bet_ts is not None:
                first_keepalive_pending = False
                first_keepalive_done = True
                return last_bet_ts, last_keepalive_ts
            if now_ts < float(first_keepalive_next_ts or 0.0):
                return last_bet_ts, last_keepalive_ts
            print("KA_FIRST: intentando keepalive inicial (espera timer)", flush=True)
            ok = False
            try:
                ok = bool(try_keepalive(game_page))
            except Exception as _e:
                ok = False
            if ok:
                first_keepalive_pending = False
                first_keepalive_done = True
                last_keepalive_ts = now_ts
                last_bet_ts = now_ts
                print("PATCH_KA_FIRST_RUN_OK", flush=True)
                return last_bet_ts, last_keepalive_ts
            first_keepalive_next_ts = now_ts + float(ka_first_backoff_s)
            print("KA_FIRST: falló; reintento después", int(ka_first_backoff_s), "s", flush=True)
            return last_bet_ts, last_keepalive_ts

        ka_first_backoff_s = 25

        first_result_seen = False
        first_keepalive_done = False
        first_keepalive_pending = False
        first_keepalive_next_ts = 0.0
        # Bucle de captura en vivo (base intacta)
        last_pair: Optional[Tuple[int, Optional[int]]] = None
        last_change_ms = 0
        DEBOUNCE_MS = 400

        # Estado para compactar logs de KeepAlive
        ka_busy = False
        last_ka_attempt_ts = None

        ka_force_now = False
        try:
            while True:
                try:
                    _odal_deposito_watch(game_page)
                except Exception:
                    pass
                # Limpia predicciones M2/M3 si borraste números al final de G.
                try:
                    _markov_cleanup_deleted_tail(sheet)
                except Exception:
                    pass

                new_game_page, new_scoped = _reengage_andar_bahar(context, game_page)
                if new_scoped is not None and new_game_page is not game_page:
                    game_page = new_game_page
                    scoped = new_scoped
                    last_pair = None
                    last_result_ts = None
                    last_keepalive_ts = None
                    last_bet_ts = None
                    first_result_seen = False
                    first_keepalive_done = False
                    time.sleep(1.0)
                    continue

                pair = read_top_pair(scoped)
                now_ms = int(time.time() * 1000)

                if pair is not None:
                    if last_pair is None:
                        top, _ = pair
                        wrote_row = write_to_excel(sheet, top)
                        print(f" 🟢 Número capturado: {top}")
                        close_session_modals(game_page)
                        # ► Markov: evaluar predicción (si está habilitado)
                        try:
                            _markov_on_new_number(sheet, wrote_row, top)
                        except Exception as _me_e:
                            print("Markov (error silencioso):", _me_e)
                        last_pair = pair
                        last_change_ms = now_ms
                        last_result_ts = time.time()
                        if PRED_ENABLED:
                            try:
                                ret = do_prediction_if_signal(sheet, game_page, wrote_row)
                                if ret:
                                    last_bet_ts = time.time()
                            except Exception as _e:
                                print("Pred: error silencioso:", _e)
                        # ► Cálculo de retiro: correr solo después de capturar número
                        try:
                            if WITHDRAW_ENABLED:
                                saldo, monto = withdraw_from_game_once(game_page)
                                now_ms2 = int(time.time()*1000)
                                if WITHDRAW_CLICK_ENABLED and int(monto) >= int(WITHDRAW_MIN_PESOS) and (now_ms2 - globals().get("_LAST_WITHDRAW_TS", 0)) >= int(WITHDRAW_COOLDOWN_MS):
                                    ok = _withdraw_click_flow(game_page, int(monto))
                                    if ok:
                                        globals()["_LAST_WITHDRAW_TS"] = now_ms2
                        except Exception as _we:
                            print("Retiro post-número: error:", _we)
                        # Armado: a partir del primer resultado, empieza a correr el minuto.
                        # Evita que KeepAlive dispare inmediatamente.
                        if not first_result_seen:
                            first_result_seen = True
                            if not first_keepalive_done:
                                first_keepalive_pending = True
                                first_keepalive_next_ts = 0.0
                                print("PATCH_KA_FIRST_ARM_OK", flush=True)
                    elif pair != last_pair:

                        if (now_ms - last_change_ms) >= DEBOUNCE_MS:

                            top, _ = pair

                            wrote_row = write_to_excel(sheet, top)

                            print(f" 🟢 Número capturado: {top}")
                            close_session_modals(game_page)

                            # ► Markov: evaluar predicción (si está habilitado)

                            try:

                                _markov_on_new_number(sheet, wrote_row, top)

                            except Exception as _me_e:

                                print("Markov (error silencioso):", _me_e)


                            last_pair = pair

                            last_change_ms = now_ms

                            last_result_ts = time.time()

                            if PRED_ENABLED:

                                try:

                                    ret = do_prediction_if_signal(sheet, game_page, wrote_row)

                                    if ret:

                                        last_bet_ts = time.time()

                                except Exception as _e:

                                    print("Pred: error silencioso:", _e)
                            # ► Cálculo de retiro: correr solo después de capturar número

                            try:

                                if WITHDRAW_ENABLED:

                                    saldo, monto = withdraw_from_game_once(game_page)
                                    now_ms2 = int(time.time()*1000)
                                    if WITHDRAW_CLICK_ENABLED and int(monto) >= int(WITHDRAW_MIN_PESOS) and (now_ms2 - globals().get("_LAST_WITHDRAW_TS", 0)) >= int(WITHDRAW_COOLDOWN_MS):
                                        ok = _withdraw_click_flow(game_page, int(monto))
                                        if ok:
                                            globals()["_LAST_WITHDRAW_TS"] = now_ms2
                            except Exception as _we:

                                print("Retiro post-número: error:", _we)
                else:
                    # Sin cambio (pair None o igual): pausa humana y posible KeepAlive
                    pass
                # --- KeepAlive: scheduler basado en actividad (primer KA de prueba + cada 6 min sin apuestas) ---
                if KEEPALIVE_ENABLED and first_result_seen:
                    try:
                        tnow = time.time()
                        if first_keepalive_pending and (not first_keepalive_done):
                            try:
                                last_bet_ts, last_keepalive_ts = _ka_try_first_pending(tnow, last_bet_ts, last_keepalive_ts)
                            except Exception as _e:
                                pass

                        dues = False

                        if last_result_ts is not None and (tnow - last_result_ts) < (KA_DEBOUNCE_ATTEMPT_MS / 1000.0):
                            pass
                        else:
                            last_activity_ts = None
                            for _t in (last_bet_ts, last_keepalive_ts):
                                if _t is None:
                                    continue
                                if (last_activity_ts is None) or (_t > last_activity_ts):
                                    last_activity_ts = _t

                            base_ts = last_activity_ts if last_activity_ts is not None else last_result_ts

                            keepalive_due = (base_ts is not None and (tnow - base_ts) >= keepalive_period_s)
                            if keepalive_due:
                                try:
                                    if try_keepalive(game_page):
                                        last_keepalive_ts = tnow
                                        first_keepalive_done = True
                                        print("KeepAlive: ejecutado")
                                        _ka_bus_touch()
                                except Exception as _kae:
                                    print("KeepAlive: error:", _kae)
                    except Exception:
                        pass

                time.sleep(human_read_period())

                try:
                    auto_env = (os.getenv("AUTO_RUN") or os.getenv("AUTORUN", "off")).strip().lower()
                    if auto_env in ("on","1","true"):
                        if not _is_inside_run_window():
                            if _autorun_j_ready(sheet):
                                print("AUTO_RUN: fuera de ventana y J>umbral; guardo snapshot y limpio Machote, luego salgo.")
                                _gl_run_once(sheet)
                                return
                            else:
                                
                                try:
                                    _jr = sheet.range(f"J{next_empty_row(sheet, COL_LETTER, START_ROW)-1}").value
                                except Exception:
                                    _jr = None
                                print(f"AUTO_RUN: fuera de ventana pero J={_jr} <= umbral; no cierro todavía.")
                except Exception as _ar_e:
                    print("AUTO_RUN: error al evaluar ventana:", _ar_e)

                try:
                    if WATCHDOG_ENABLED and last_result_ts is not None:
                        idle = time.time() - last_result_ts
                        if idle >= max(60, WATCHDOG_NO_RESULT_SECONDS):
                            print("WATCHDOG_DIAG_START")
                            try:
                                import time as _t
                                _now = _t.time()
                                print("WATCHDOG_DIAG_NOW_LOCAL", _t.strftime("%Y-%m-%d %H:%M:%S", _t.localtime(_now)))
                                print("WATCHDOG_DIAG_NOW_TS", _now)
                                for _k in ("last_result_ts","last_bet_ts","last_keepalive_ts","last_bus_ts_seen","last_value","last_row"):
                                    _v = locals().get(_k, None)
                                    if isinstance(_v, (int,float)) and _v:
                                        print(f"WATCHDOG_DIAG {_k}={_v} age={int(_now-_v)}")
                                    else:
                                        print(f"WATCHDOG_DIAG {_k}={_v}")
                                try:
                                    print(f"WATCHDOG_DIAG idle={int(idle)} threshold={max(60, WATCHDOG_NO_RESULT_SECONDS)}")
                                except Exception as _e2:
                                    print("WATCHDOG_DIAG_IDLE_ERR", type(_e2).__name__)
                            except Exception as _e:
                                print("WATCHDOG_DIAG_ERROR", type(_e).__name__)
                            print("WATCHDOG_DIAG_END")
                            try:
                                import os as _os, time as _time
                                ts = _time.strftime('%Y%m%d_%H%M%S', _time.localtime())
                                shots_dir = _os.path.join(_os.getcwd(), 'WATCHDOG_SHOTS')
                                _os.makedirs(shots_dir, exist_ok=True)
                                shot_path = _os.path.join(shots_dir, 'WD_' + ts + '_idle' + str(int(idle)) + '.png')
                                try:
                                    game_page.screenshot(path=shot_path, full_page=True)
                                    print('WATCHDOG_SCREENSHOT_PATH', shot_path)
                                except Exception as _se:
                                    print('WATCHDOG_SCREENSHOT_ERR', type(_se).__name__)
                            except Exception as _e:
                                print('WATCHDOG_SCREENSHOT_BLOCK_ERR', type(_e).__name__)
                            print(f"WATCHDOG: {int(idle)}s sin número nuevo (límite={max(60, WATCHDOG_NO_RESULT_SECONDS)}s). Guardo y salgo para reiniciar.")
                            _gl_run_once(sheet)
                            return
                except Exception as _wd_e:
                    print("WATCHDOG: error al evaluar:", _wd_e)

        except Exception as e:
            print("Bucle principal: error no controlado:", e)

    # Fin de with sync_playwright()

    # Fin de main()
    return



def _is_excel_critical_error(err):
    try:
        s = str(err) or ""
    except Exception:
        s = ""
    s_low = s.lower()
    if "oserror: -600" in s_low or "application isn't running" in s_low:
        return True
    if "oserror: -50" in s_low or "parameter error" in s_low:
        return True
    if "no se encontró la hoja 'machote juego'" in s_low:
        return True
    if "historial juegos andar bahar.xlsm" in s_low:
        return True
    return False


def _send_telegram_alert(msg):
    try:
        token = os.getenv("TELEGRAM_TOKEN","").strip()
        chat  = os.getenv("TELEGRAM_CHAT_ID","").strip()
        if not token or not chat:
            print("Telegram: token o chat vacío; no se envía mensaje.")
            return
        url = f"https://api.telegram.org/bot{token}/sendMessage"
        data = urllib.parse.urlencode({"chat_id": chat, "text": msg}).encode()
        print("Telegram: intentando enviar alerta...")
        resp = urllib.request.urlopen(url, data=data, timeout=10)
        try:
            code = getattr(resp, "status", None)
        except Exception:
            code = None
        print(f"Telegram: respuesta OK (status={code}).")
    except Exception as e:
        print("Telegram: error al enviar alerta:", e)


if __name__ == "__main__":
    main()