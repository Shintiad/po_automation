"""
config/config.py
"""

import os
import sys
import configparser


def _get_base_dir():
    """
    Menentukan lokasi config.ini secara robust untuk semua mode:
    - PyInstaller --onedir  : folder tempat .exe berada
    - PyInstaller --onefile : folder tempat .exe berada  
    - Script Python biasa   : root project (satu level di atas config/)

    PyInstaller >= 6.0 memindahkan semua _internal ke subfolder,
    tapi sys.executable tetap menunjuk ke .exe di root folder distribusi.
    Kita tambahkan fallback bertingkat agar tidak pernah salah.
    """
    if getattr(sys, 'frozen', False):
        # Mode exe (--onedir maupun --onefile)
        # sys.executable = full path ke .exe itu sendiri
        # os.path.dirname-nya = folder yang sama dengan .exe
        candidate = os.path.dirname(os.path.abspath(sys.executable))

        # Fallback: kalau karena suatu alasan sys.executable tidak reliable,
        # coba juga dari sys.argv[0] (path .exe saat dipanggil user)
        if not os.path.isdir(candidate):
            candidate = os.path.dirname(os.path.abspath(sys.argv[0]))

        return candidate
    else:
        # Mode script: __file__ = .../config/config.py → naik 2 level ke root project
        return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


_base = _get_base_dir()
_ini_path = os.path.join(_base, 'config.ini')

_cfg = configparser.ConfigParser()

if os.path.exists(_ini_path):
    _cfg.read(_ini_path, encoding='utf-8')
    _config_loaded = True
else:
    _config_loaded = False

import builtins
_print = builtins.print
_print(f"[config] Base dir  : {_base}")
_print(f"[config] config.ini: {_ini_path}")
_print(f"[config] Loaded    : {_config_loaded}")

if not _config_loaded:
    import warnings
    warnings.warn(
        f"\n{'='*60}\n"
        f"config.ini TIDAK DITEMUKAN di:\n  {_ini_path}\n\n"
        f"Pastikan config.ini ada di folder yang SAMA dengan PO_Automation.exe\n"
        f"Folder yang dicari: {_base}\n"
        f"{'='*60}"
    )


def _get(section, key, fallback):
    return _cfg.get(section, key, fallback=fallback)

def _getfloat(section, key, fallback):
    return _cfg.getfloat(section, key, fallback=fallback)

def _getint(section, key, fallback):
    return _cfg.getint(section, key, fallback=fallback)


# ── SAP ───────────────────────────────────────────────────────────────────────
SAP_PURCH_ORG    = _get('SAP', 'purch_org',          'P100')
SAP_PURCH_GROUP  = _get('SAP', 'purch_group',         'P02')
SAP_PRINTER      = _get('SAP', 'printer',             'DocuCentre-IV 2060 - Atas')
MENU_PR_POSITION = _getint('SAP', 'menu_pr_position', 6)

# ── Excel ─────────────────────────────────────────────────────────────────────
EXCEL_PATH     = _get('EXCEL', 'path',           r'D:\UIPATH\PURCHASE ORDER DETAIL.xlsx')
SHEET_NAME     = _get('EXCEL', 'sheet_name',     'READY TO PO')
COL_VENDOR     = _get('EXCEL', 'col_vendor',     'Code Vendor')
COL_NO_ITEM    = _get('EXCEL', 'col_no_item',    'No Item')
COL_PR         = _get('EXCEL', 'col_pr',         'PR')
COL_MATERIAL   = _get('EXCEL', 'col_material',   'Code Material')
COL_DELIV_DATE = _get('EXCEL', 'col_deliv_date', 'Delivery Date')
COL_NET_PRICE  = _get('EXCEL', 'col_net_price',  'Price')
COL_NO_PO      = _get('EXCEL', 'col_no_po',      'No PO')

# ── Timing ────────────────────────────────────────────────────────────────────
SAP_DELAY_SHORT  = _getfloat('TIMING', 'delay_short',  0.5)
SAP_DELAY_MEDIUM = _getfloat('TIMING', 'delay_medium', 1.5)
SAP_DELAY_LONG   = _getfloat('TIMING', 'delay_long',   3.0)

# ── Log ───────────────────────────────────────────────────────────────────────
_log_path_raw = _get('LOG', 'path', r'logs\automation.log')
LOG_PATH = (
    os.path.join(_base, _log_path_raw)
    if not os.path.isabs(_log_path_raw)
    else _log_path_raw
)

_print(f"[config] EXCEL_PATH: {EXCEL_PATH}")
_print(f"[config] SAP_PRINTER: {SAP_PRINTER}")
_print(f"[config] LOG_PATH   : {LOG_PATH}")