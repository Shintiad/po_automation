"""
sap_po_printer.py

Dialog print yang muncul saat btn[86] ditekan adalah
Windows Common Print Dialog — BUKAN dialog SAP, sehingga
tidak bisa diakses via session.findById.

Dari gambar user:
  - Title window: "Print"
  - Printer Name sudah terisi "DocuCentre-IV 2060 - Atas" (default printer)
  - Tombol OK tersedia

Strategi handle dialog:
  1. pywin32  — EnumWindows cari hwnd, kirim CB_SELECTSTRING ke ComboBox,
                klik OK via SendMessage. Paling reliable.
  2. pyautogui — Tab navigasi ke field Name, Ctrl+A, ketik printer, Enter.
                Fallback jika pywin32 tidak ada.

Catatan: jika printer yang diinginkan sudah menjadi printer DEFAULT Windows,
dialog langsung OK tanpa perlu pilih — bisa set default printer dulu via
win32print.SetDefaultPrinter(SAP_PRINTER) di awal program.
"""

import time
import logging
from config.config import (
    SAP_DELAY_SHORT, SAP_DELAY_MEDIUM, SAP_DELAY_LONG,
    SAP_PRINTER
)

logger = logging.getLogger(__name__)


def _sleep(t):
    time.sleep(t)


# =============================================================================
#  STEP 15-17
# =============================================================================

def open_po_for_print(session, po_number):
    logger.info(f"Membuka PO {po_number} untuk print")

    session.findById("wnd[0]/tbar[1]/btn[17]").press()   # Shift+F5
    _sleep(SAP_DELAY_MEDIUM)

    po_field = "wnd[1]/usr/subSUB0:SAPLMEGUI:0003/ctxtMEPO_SELECT-EBELN"
    session.findById(po_field).text = str(po_number)
    session.findById(po_field).setFocus()
    _sleep(SAP_DELAY_SHORT)

    session.findById("wnd[1]/tbar[0]/btn[0]").press()   # Other Document
    _sleep(SAP_DELAY_LONG)

    session.findById("wnd[0]/tbar[1]/btn[20]").press()  # Print Preview (Shift+F8)
    _sleep(SAP_DELAY_LONG)
    logger.info("Print Preview terbuka")


# =============================================================================
#  STEP 18-19 — Handle Windows Print Dialog
# =============================================================================

def _set_default_printer(printer_name):
    """
    Set printer sebagai default Windows sebelum dialog terbuka.
    Jika default printer sudah benar, dialog langsung bisa diklik OK
    tanpa perlu memilih printer — lebih cepat dan lebih reliable.
    """
    try:
        import win32print
        current = win32print.GetDefaultPrinter()
        if current == printer_name:
            logger.info(f"Default printer sudah '{printer_name}' — tidak perlu set ulang")
            return True
        win32print.SetDefaultPrinter(printer_name)
        logger.info(f"Default printer diset ke '{printer_name}' (sebelumnya: '{current}')")
        return True
    except ImportError:
        logger.info("win32print tidak tersedia, skip set default printer")
        return False
    except Exception as e:
        logger.warning(f"Gagal set default printer: {e}")
        return False


def _find_print_dialog_hwnd(timeout_sec=5):
    """
    Cari hwnd window dialog Print Windows.
    Mencoba berbagai title yang mungkin muncul tergantung bahasa Windows.
    Return hwnd atau None jika tidak ditemukan.
    """
    import win32gui

    TITLES = {"Print", "Cetak", "Drucken", "Imprimer", "Stampa", "Imprimir"}
    deadline = time.time() + timeout_sec

    while time.time() < deadline:
        found = []

        def _cb(hwnd, _):
            title = win32gui.GetWindowText(hwnd)
            cls   = win32gui.GetClassName(hwnd)
            # Dialog Print bisa berupa #32770 (dialog box) atau class lain
            if title in TITLES:
                found.append((hwnd, title, cls))

        win32gui.EnumWindows(_cb, None)

        if found:
            hwnd, title, cls = found[0]
            logger.info(f"Dialog Print ditemukan: hwnd={hwnd} title='{title}' class='{cls}'")
            return hwnd
        _sleep(0.2)

    logger.warning(f"Dialog Print tidak ditemukan dalam {timeout_sec} detik")
    return None


def _handle_print_dialog_pywin32(printer_name):
    """
    Handle Windows Print Dialog via pywin32:
    1. Temukan hwnd dialog Print
    2. Pilih printer via CB_SELECTSTRING di ComboBox Name
    3. Klik OK

    Jika default printer sudah benar (di-set sebelumnya),
    step 2 tidak diperlukan — langsung klik OK.
    """
    import win32gui
    import win32con
    import win32api

    hwnd = _find_print_dialog_hwnd(timeout_sec=6)
    if not hwnd:
        return False

    # Cek apakah printer sudah benar via ComboBox
    # Common Print Dialog control IDs (Windows standard):
    #   0x0473 (1139) = ComboBox Name printer
    #   0x0001 (1)    = tombol OK
    COMBO_ID = 0x0473

    hwnd_combo = win32gui.GetDlgItem(hwnd, COMBO_ID)
    if hwnd_combo:
        # Baca teks yang sedang terpilih
        CB_GETLBTEXT    = 0x0148
        CB_GETCURSEL    = 0x0147
        CB_SELECTSTRING = 0x014D

        cur_sel = win32api.SendMessage(hwnd_combo, CB_GETCURSEL, 0, 0)
        logger.info(f"ComboBox printer current sel index: {cur_sel}")

        # Pilih printer yang diinginkan
        result = win32api.SendMessage(hwnd_combo, CB_SELECTSTRING, -1, printer_name)
        if result == -1:   # CB_ERR — printer tidak ada di list
            logger.warning(
                f"Printer '{printer_name}' tidak ditemukan di ComboBox "
                f"(mungkin belum terinstall) — lanjutkan dengan printer yang aktif"
            )
        else:
            logger.info(f"Printer '{printer_name}' dipilih di ComboBox (index={result})")
        _sleep(0.3)
    else:
        logger.info("ComboBox printer tidak ditemukan — printer default akan dipakai")

    # Klik OK (IDOK = 1)
    hwnd_ok = win32gui.GetDlgItem(hwnd, win32con.IDOK)
    if hwnd_ok:
        win32api.SendMessage(hwnd_ok, win32con.BM_CLICK, 0, 0)
        _sleep(0.5)
        logger.info("OK diklik via BM_CLICK")
        return True

    # Fallback: Enter ke dialog
    win32api.PostMessage(hwnd, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
    _sleep(0.3)
    logger.info("Enter dikirim ke dialog (fallback OK)")
    return True


def _handle_print_dialog_pyautogui(printer_name):
    """
    Fallback: pyautogui.
    Tunggu dialog, navigasi ke ComboBox printer, ketik nama, Enter.
    """
    import pyautogui

    logger.info(f"pyautogui fallback: printer='{printer_name}'")
    _sleep(1.5)  # tunggu dialog terbuka

    # Alt+N = shortcut ke field Name printer di Common Print Dialog
    pyautogui.hotkey("alt", "n")
    _sleep(0.4)
    pyautogui.hotkey("ctrl", "a")
    _sleep(0.1)
    pyautogui.typewrite(printer_name, interval=0.05)
    _sleep(0.4)
    pyautogui.press("enter")
    _sleep(0.5)
    logger.info("Dialog dikonfirmasi via pyautogui")


def _handle_print_dialog(printer_name):
    """Entry point pilih printer — pywin32 dulu, fallback pyautogui."""
    try:
        import win32gui  # noqa
        _handle_print_dialog_pywin32(printer_name)
    except ImportError:
        logger.info("pywin32 tidak tersedia, pakai pyautogui")
        _handle_print_dialog_pyautogui(printer_name)


# =============================================================================
#  PUBLIC — print_po
# =============================================================================

def print_po(session, po_number):
    """
    Step 15-19:
      15. Other Purchase Order (Shift+F5)
      16. Input No PO → Other Document
      17. Print Preview (Shift+F8)
      18. Klik Print (btn[86])
      19. Handle Windows Print Dialog → pilih printer → OK
    """
    logger.info(f"=== Print PO: {po_number} ===")

    # Set default printer dulu agar dialog langsung menampilkan printer yang benar
    _set_default_printer(SAP_PRINTER)

    # Step 15-17
    open_po_for_print(session, po_number)

    # Step 18 — Klik Print di toolbar Print Preview
    logger.info("Klik Print btn[86]")
    session.findById("wnd[0]/tbar[0]/btn[86]").press()
    _sleep(SAP_DELAY_MEDIUM)

    # Step 19 — Handle dialog Windows
    _handle_print_dialog(SAP_PRINTER)
    _sleep(SAP_DELAY_SHORT)

    logger.info(f"PO {po_number} dikirim ke printer '{SAP_PRINTER}'")