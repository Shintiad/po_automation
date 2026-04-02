"""
sap_po_printer.py
Proses print PO setelah berhasil disimpan.

Flow (sesuai dokumentasi):
  15. Klik Other Purchase Order (Shift+F5)
  16. Paste No PO ke field Pur. Order → klik Other Document
  17. Klik Print Preview (Shift+F8)
  18. Klik Print via btn[86]
  19. Popup print adalah dialog Windows NATIVE (tidak terekam VBS SAP)
      → Handle dengan pywin32 (SetDlgItemText + klik OK) atau
        fallback pyautogui (pilih printer dari dropdown → Enter)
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
#  STEP 15-17 — Buka PO & Print Preview
# =============================================================================

def open_po_for_print(session, po_number):
    """
    Step 15-17:
    - Shift+F5 → Other Purchase Order popup
    - Input No PO → Other Document (Enter)
    - Shift+F8 → Print Preview
    """
    logger.info(f"Membuka PO {po_number} untuk print")

    # Shift+F5 — Other Purchase Order
    session.findById("wnd[0]/tbar[1]/btn[17]").press()
    _sleep(SAP_DELAY_MEDIUM)

    # Input No PO
    po_field = "wnd[1]/usr/subSUB0:SAPLMEGUI:0003/ctxtMEPO_SELECT-EBELN"
    session.findById(po_field).text = str(po_number)
    session.findById(po_field).setFocus()
    _sleep(SAP_DELAY_SHORT)

    # Other Document (OK)
    session.findById("wnd[1]/tbar[0]/btn[0]").press()
    _sleep(SAP_DELAY_LONG)

    # Shift+F8 — Print Preview
    session.findById("wnd[0]/tbar[1]/btn[20]").press()
    _sleep(SAP_DELAY_LONG)

    logger.info("Print Preview terbuka")


# =============================================================================
#  STEP 18-19 — Klik Print → Handle dialog Windows native
# =============================================================================

def _handle_print_dialog_pywin32(printer_name):
    """
    Handle dialog print Windows native via pywin32.

    Popup print (gambar dari user) adalah Common Print Dialog Windows —
    tidak bisa diakses via SAP scripting.

    Strategi:
    1. Cari window bertitle "Print" (atau "Cetak") via win32gui
    2. Set teks ComboBox printer (control ID 0x0473 = 1139 pada Common Print Dialog)
    3. Klik tombol OK (IDOK = 1)
    """
    import win32gui
    import win32con
    import win32api
    import time as _t

    logger.info(f"Mencari dialog Print Windows untuk set printer: {printer_name}")

    # Cari window dialog Print — tunggu maksimal 5 detik
    hwnd_print = None
    for _ in range(20):
        def _find_print(hwnd, results):
            title = win32gui.GetWindowText(hwnd)
            if title in ("Print", "Cetak", "Drucken"):
                results.append(hwnd)
        results = []
        win32gui.EnumWindows(_find_print, results)
        if results:
            hwnd_print = results[0]
            break
        _t.sleep(0.25)

    if not hwnd_print:
        logger.warning("Dialog Print Windows tidak ditemukan — skip set printer")
        return False

    logger.info(f"Dialog Print ditemukan, hwnd={hwnd_print}")

    # Set nama printer di ComboBox (ID 0x0473 pada Common Print Dialog Windows)
    # Metode: kirim CB_SELECTSTRING untuk memilih dari list
    PRINTER_COMBO_ID = 0x0473
    hwnd_combo = win32gui.GetDlgItem(hwnd_print, PRINTER_COMBO_ID)
    if hwnd_combo:
        CB_SELECTSTRING = 0x014D
        win32api.SendMessage(hwnd_combo, CB_SELECTSTRING, -1, printer_name)
        _t.sleep(0.3)
        logger.info(f"Printer '{printer_name}' dipilih via CB_SELECTSTRING")
    else:
        logger.warning(f"ComboBox printer (ID {PRINTER_COMBO_ID}) tidak ditemukan")

    # Klik OK (IDOK = 1)
    hwnd_ok = win32gui.GetDlgItem(hwnd_print, win32con.IDOK)
    if hwnd_ok:
        win32api.PostMessage(hwnd_ok, win32con.WM_LBUTTONDOWN, 0, 0)
        _t.sleep(0.1)
        win32api.PostMessage(hwnd_ok, win32con.WM_LBUTTONUP, 0, 0)
        _t.sleep(0.3)
        logger.info("Tombol OK dialog Print diklik via pywin32")
        return True
    else:
        # Fallback: kirim Enter ke dialog
        win32api.PostMessage(hwnd_print, win32con.WM_KEYDOWN, win32con.VK_RETURN, 0)
        _t.sleep(0.3)
        logger.info("Enter dikirim ke dialog Print (OK fallback)")
        return True


def _handle_print_dialog_pyautogui(printer_name):
    """
    Fallback: handle dialog print via pyautogui jika pywin32 tidak tersedia.

    Langkah:
    1. Tunggu dialog muncul (Alt+P untuk fokus ke field printer Name)
    2. Ctrl+A → ketik nama printer
    3. Enter untuk OK
    """
    import pyautogui
    import time as _t

    logger.info(f"Fallback pyautogui: set printer '{printer_name}'")
    _t.sleep(1.0)   # tunggu dialog benar-benar terbuka

    # Alt+P biasanya pindah fokus ke combo Name printer di Common Print Dialog
    pyautogui.hotkey("alt", "p")
    _t.sleep(0.3)

    # Ketik nama printer (select all dulu)
    pyautogui.hotkey("ctrl", "a")
    _t.sleep(0.1)
    pyautogui.typewrite(printer_name, interval=0.04)
    _t.sleep(0.3)

    # Enter = OK
    pyautogui.press("enter")
    _t.sleep(0.5)
    logger.info("Dialog Print dikonfirmasi via pyautogui (Enter)")


def _select_printer_and_confirm():
    """
    Step 18-19:
    - btn[86] sudah ditekan sebelum fungsi ini dipanggil
    - Popup print adalah dialog Windows native → pakai pywin32 dulu,
      fallback ke pyautogui
    """
    try:
        import win32gui  # noqa — cek ketersediaan
        success = _handle_print_dialog_pywin32(SAP_PRINTER)
        if not success:
            _handle_print_dialog_pyautogui(SAP_PRINTER)
    except ImportError:
        logger.info("pywin32 tidak tersedia, pakai pyautogui fallback")
        _handle_print_dialog_pyautogui(SAP_PRINTER)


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
      19. Handle dialog Windows native → pilih printer → OK
    """
    logger.info(f"=== Print PO: {po_number} ===")

    # Step 15-17
    open_po_for_print(session, po_number)

    # Step 18 — Klik tombol Print di toolbar Print Preview
    logger.info("Klik Print (btn[86])")
    session.findById("wnd[0]/tbar[0]/btn[86]").press()
    _sleep(SAP_DELAY_MEDIUM)

    # Step 19 — Handle dialog Windows native
    _select_printer_and_confirm()
    _sleep(SAP_DELAY_SHORT)

    logger.info(f"PO {po_number} berhasil dikirim ke printer ({SAP_PRINTER})")