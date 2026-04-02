"""
sap_po_creator.py — SAP ME21N Purchase Order automation
"""

import re
import time
import logging
import pyperclip
from config.config import (
    SAP_PURCH_ORG, SAP_PURCH_GROUP,
    SAP_DELAY_SHORT, SAP_DELAY_MEDIUM, SAP_DELAY_LONG,
    MENU_PR_POSITION, COL_MATERIAL
)

logger = logging.getLogger(__name__)

# Path tabel Items — berbeda tergantung state header (0013/0016)
_TBL_ITEMS_OPEN   = (   # header TERBUKA  → subSUB0:SAPLMEGUI:0013
    "wnd[0]/usr/subSUB0:SAPLMEGUI:0013"
    "/subSUB2:SAPLMEVIEWS:1100"
    "/subSUB2:SAPLMEVIEWS:1200"
    "/subSUB1:SAPLMEGUI:1211"
    "/tblSAPLMEGUITC_1211"
)
_TBL_ITEMS_CLOSED = (   # header TERTUTUP → subSUB0:SAPLMEGUI:0016
    "wnd[0]/usr/subSUB0:SAPLMEGUI:0016"
    "/subSUB2:SAPLMEVIEWS:1100"
    "/subSUB2:SAPLMEVIEWS:1200"
    "/subSUB1:SAPLMEGUI:1211"
    "/tblSAPLMEGUITC_1211"
)

def _get_tbl_items(session):
    """Return path tabel Items sesuai state header saat ini."""
    try:
        session.findById(_SF_CLOSED)
        return _TBL_ITEMS_CLOSED   # header tertutup
    except Exception:
        return _TBL_ITEMS_OPEN     # header terbuka

_SF_CLOSED = (
    "wnd[0]/usr/subSUB0:SAPLMEGUI:0016/subSUB0:SAPLMEGUI:0030"
    "/subSUB1:SAPLMEGUI:1105/ctxtMEPO_TOPLINE-SUPERFIELD"
)
_SF_OPEN = (
    "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB0:SAPLMEGUI:0030"
    "/subSUB1:SAPLMEGUI:1105/ctxtMEPO_TOPLINE-SUPERFIELD"
)


def _sleep(t):
    time.sleep(t)


def _element_exists(session, element_id):
    try:
        session.findById(element_id)
        return True
    except Exception:
        return False


def _wait_for_element(session, element_id, retries=10, delay=None):
    delay = delay or SAP_DELAY_MEDIUM
    for _ in range(retries):
        if _element_exists(session, element_id):
            return True
        _sleep(delay)
    return False


def _wait_for_create_po_form(session, retries=15):
    """
    Tunggu hingga SAP kembali ke form Create PO setelah Execute.

    Deteksi menggunakan BEBERAPA indikator — cukup salah satu True:
      1. shell[0] Document Overview tersedia  ← paling reliable
      2. shell[1] Document Overview tersedia
      3. Field Supplier path 0016 (header tertutup)
      4. Field Supplier path 0013 (header terbuka)
      5. Tombol Save (btn[11]) tersedia  ← ada di semua state form PO

    Setelah PR pertama di-Adopt dan vendor diisi, header sudah terbuka
    dan field Supplier mungkin tidak lagi detectable via path lama —
    tapi shell[0]/shell[1] dan btn[11] selalu ada di form Create PO.
    """
    INDICATORS = [
        "wnd[0]/shellcont/shell/shellcont[1]/shell[0]",
        "wnd[0]/shellcont/shell/shellcont[1]/shell[1]",
        _SF_CLOSED,
        _SF_OPEN,
        "wnd[0]/tbar[0]/btn[11]",   # Save button — selalu ada di form PO
    ]
    for attempt in range(retries):
        for indicator in INDICATORS:
            if _element_exists(session, indicator):
                logger.info(f"Form Create PO siap via '{indicator.split('/')[-1]}' (attempt {attempt + 1})")
                return True
        _sleep(SAP_DELAY_MEDIUM)
    logger.error("Form Create PO tidak muncul setelah tunggu panjang")
    return False


# =============================================================================
#  STEP 3 — Buka ME21N
# =============================================================================

def open_me21n(session):
    logger.info("Membuka transaksi ME21N")
    session.findById("wnd[0]").maximize()
    session.findById("wnd[0]/tbar[0]/okcd").text = "/nME21N"
    session.findById("wnd[0]").sendVKey(0)
    _sleep(SAP_DELAY_LONG)

    try:
        session.findById("wnd[0]/tbar[1]/btn[8]")
        session.findById("wnd[0]/tbar[1]/btn[8]").press()
        _sleep(SAP_DELAY_SHORT)
        logger.info("Document Overview diaktifkan (btn[8] → ON)")
    except Exception:
        logger.info("Document Overview sudah ON")


# =============================================================================
#  HELPER — Pilih Purchase Requisitions dari SELECT menu
# =============================================================================

def _select_purchase_requisition_menu(session):
    """
    Buka SELECT context menu di Document Overview lalu pilih Purchase Requisitions.
    Setelah menu terpilih, tunggu halaman filter PR siap (field ctxtSP$00026-LOW).
    """
    SHELL0   = "wnd[0]/shellcont/shell/shellcont[1]/shell[0]"
    PR_FIELD = "wnd[0]/usr/ctxtSP$00026-LOW"

    if not _wait_for_element(session, SHELL0, retries=10, delay=SAP_DELAY_MEDIUM):
        raise RuntimeError("shell[0] Document Overview tidak tersedia")

    session.findById(SHELL0).pressContextButton("SELECT")
    _sleep(SAP_DELAY_MEDIUM)

    # Fallback: keyboard navigation via pyautogui
    import pyautogui
    session.findById(SHELL0).setFocus()
    _sleep(0.3)
    pyautogui.press("left")
    _sleep(0.3)
    pyautogui.press("space")
    _sleep(SAP_DELAY_MEDIUM)
    for _ in range(MENU_PR_POSITION):
        pyautogui.press("down")
        _sleep(0.05)
    pyautogui.press("enter")
    _sleep(SAP_DELAY_LONG)
    logger.info("Purchase Requisitions dipilih via keyboard")

    if not _wait_for_element(session, PR_FIELD, retries=10, delay=SAP_DELAY_MEDIUM):
        raise RuntimeError("Halaman filter PR tidak muncul")
    logger.info("Halaman filter PR siap")


def _set_pr_filters(session):
    """Centang Open only & Released only. Selalu dipanggil setiap buka halaman filter."""
    try:
        session.findById("wnd[0]/usr/chkP_QERLBA").selected = True
        session.findById("wnd[0]/usr/chkP_QFREIG").selected = True
        _sleep(SAP_DELAY_SHORT)
        logger.info("Filter Open only & Released only dicentang")
    except Exception as e:
        logger.warning(f"Gagal centang filter: {e}")


# =============================================================================
#  STEP 4-5 — Input PR + Execute  (buka SELECT + centang filter setiap kali)
# =============================================================================

def open_purchase_requisition(session, pr, items):
    """PR PERTAMA: SELECT → centang filter → input PR → Execute → tunggu form PO."""
    logger.info(f"[PR Pertama] PR={pr} | Items={items}")
    _select_purchase_requisition_menu(session)
    _set_pr_filters(session)                   # centang checkbox
    _input_pr_and_execute(session, pr, items)


def open_purchase_requisition_next(session, pr, items):
    """
    PR ke-2, ke-3, dst.
    SAP ada di form Create PO setelah Adopt — buka SELECT lagi,
    centang filter (SAP reset checkbox setiap buka halaman baru),
    lalu input PR + Execute.
    """
    logger.info(f"[PR Berikutnya] PR={pr} | Items={items}")
    _select_purchase_requisition_menu(session)
    _set_pr_filters(session)                   # centang ulang — SAP reset setiap kali
    _input_pr_and_execute(session, pr, items)


def _input_pr_and_execute(session, pr, items):
    """Input PR + Multiple Selection No Item + Execute + tunggu form Create PO siap."""
    pr_field = "wnd[0]/usr/ctxtSP$00026-LOW"
    session.findById(pr_field).text = str(pr)
    session.findById(pr_field).setFocus()
    _sleep(SAP_DELAY_SHORT)
    logger.info(f"PR diinput: {pr}")

    # Multiple Selection No Item
    session.findById("wnd[0]/usr/btn%_SP$00028_%_APP_%-VALU_PUSH").press()
    _sleep(SAP_DELAY_MEDIUM)
    session.findById("wnd[1]/tbar[0]/btn[16]").press()   # Delete All
    _sleep(SAP_DELAY_SHORT)
    pyperclip.copy("\r\n".join([str(i) for i in items]))
    session.findById("wnd[1]/tbar[0]/btn[24]").press()   # Upload Clipboard
    _sleep(SAP_DELAY_MEDIUM)
    session.findById("wnd[1]/tbar[0]/btn[8]").press()    # Confirm
    _sleep(SAP_DELAY_SHORT)

    # Execute → SAP kembali ke form Create PO
    session.findById("wnd[0]/tbar[1]/btn[8]").press()
    _sleep(SAP_DELAY_LONG)
    logger.info(f"Execute PR={pr}")

    # Tunggu form Create PO siap — tambahkan sleep ekstra karena SAP kadang lambat
    _sleep(SAP_DELAY_MEDIUM)
    if not _wait_for_create_po_form(session, retries=20):
        # Jika masih tidak terdeteksi, log warning tapi lanjutkan — SAP mungkin
        # sudah di form tapi indikator tidak terbaca. Adopt akan coba sendiri.
        logger.warning(f"_wait_for_create_po_form timeout PR={pr} — lanjutkan saja")
    else:
        logger.info("Form Create PO siap → siap Adopt")


# =============================================================================
#  STEP 6-8 — Input Vendor / Purch.Org / Purch.Group
# =============================================================================

def input_vendor_and_org(session, vendor):
    logger.info(f"Input Vendor={vendor} | Org={SAP_PURCH_ORG} | Group={SAP_PURCH_GROUP}")

    EKORG = (
        "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB1:SAPLMEVIEWS:1100"
        "/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1102"
        "/tabsHEADER_DETAIL/tabpTABHDT8/ssubTABSTRIPCONTROL2SUB:SAPLMEGUI:1221"
        "/ctxtMEPO1222-EKORG"
    )
    EKGRP = (
        "wnd[0]/usr/subSUB0:SAPLMEGUI:0013/subSUB1:SAPLMEVIEWS:1100"
        "/subSUB2:SAPLMEVIEWS:1200/subSUB1:SAPLMEGUI:1102"
        "/tabsHEADER_DETAIL/tabpTABHDT8/ssubTABSTRIPCONTROL2SUB:SAPLMEGUI:1221"
        "/ctxtMEPO1222-EKGRP"
    )

    if _element_exists(session, _SF_CLOSED):
        logger.info("Header: TERTUTUP (0016)")
        session.findById(_SF_CLOSED).text = str(vendor)
        session.findById(_SF_CLOSED).setFocus()
        session.findById("wnd[0]").sendVKey(0)
        _sleep(SAP_DELAY_MEDIUM)
        logger.info(f"Supplier '{vendor}' input via 0016 → header terbuka")
    else:
        logger.info("Header: TERBUKA (0013)")
        session.findById(_SF_OPEN).text = str(vendor)
        session.findById(_SF_OPEN).setFocus()
        session.findById("wnd[0]").sendVKey(0)
        _sleep(SAP_DELAY_MEDIUM)
        logger.info(f"Supplier '{vendor}' input via 0013")

    session.findById(EKORG).text = SAP_PURCH_ORG
    _sleep(SAP_DELAY_SHORT)
    session.findById(EKGRP).text = SAP_PURCH_GROUP
    session.findById(EKGRP).setFocus()
    session.findById("wnd[0]").sendVKey(0)
    _sleep(SAP_DELAY_MEDIUM)
    logger.info("Input Vendor & Org selesai")


# =============================================================================
#  STEP 9 — Adopt PR
# =============================================================================

def adopt_pr(session):
    """
    Adopt PR dari Document Overview.

    Setelah form Create PO siap, shell[1] berisi node PR yang baru di-load.
    Strategi: coba getNodeKeyByPath(0) untuk ambil key node pertama,
    fallback ke string kandidat jika method tidak tersedia.
    Kemudian klik COPY (Adopt) di shell[0].
    TANPA Collapse — dipanggil sekali setelah semua PR.
    """
    logger.info("Adopt PR dari Document Overview")

    SHELL1 = "wnd[0]/shellcont/shell/shellcont[1]/shell[1]"
    SHELL0 = "wnd[0]/shellcont/shell/shellcont[1]/shell[0]"

    # Pastikan shell[1] tersedia
    if not _wait_for_element(session, SHELL1, retries=10, delay=SAP_DELAY_MEDIUM):
        raise RuntimeError("shell[1] Document Overview tidak tersedia untuk Adopt")

    shell1 = session.findById(SHELL1)
    shell0 = session.findById(SHELL0)

    # Strategi 1: ambil key node pertama via getNodeKeyByPath
    row_key = None
    try:
        row_key = shell1.getNodeKeyByPath(0)
        logger.info(f"Node key via getNodeKeyByPath(0): '{row_key}'")
    except Exception as e:
        logger.info(f"getNodeKeyByPath tidak tersedia ({e}), coba TopNode")

    # Strategi 2: pakai TopNode property
    if not row_key:
        try:
            row_key = shell1.TopNode
            logger.info(f"Node key via TopNode: '{row_key}'")
        except Exception as e:
            logger.info(f"TopNode tidak tersedia ({e})")

    # Strategi 3: coba key kandidat umum
    if not row_key:
        candidates = [
            "          1", "         1", "        1",
            "       1",  "      1",  "     1",
            "    1", "   1", "  1", " 1", "1",
        ]
        for c in candidates:
            try:
                shell1.selectItem(c, "&Hierarchy")
                row_key = c
                logger.info(f"Node key ditemukan via kandidat: '{c}'")
                break
            except Exception:
                pass

    if not row_key:
        raise RuntimeError("Tidak bisa menentukan node key di Document Overview")

    # Select dan Adopt
    try:
        shell1.selectItem(row_key, "&Hierarchy")
        shell1.ensureVisibleHorizontalItem(row_key, "&Hierarchy")
        _sleep(SAP_DELAY_SHORT)
        shell0.pressButton("COPY")
        _sleep(SAP_DELAY_MEDIUM)
        logger.info(f"Adopt berhasil dengan key='{row_key}'")
    except Exception as e:
        raise RuntimeError(f"pressButton COPY gagal dengan key='{row_key}': {e}")

    logger.info("Adopt PR selesai (Collapse belum dilakukan)")


def collapse_item_details(session):
    # Deteksi state header SEBELUM collapse
    if _element_exists(session, _SF_CLOSED):
        header_state = "TERTUTUP"
    else:
        header_state = "TERBUKA"

    logger.info(f"Header {header_state} → Ctrl+F5 (sendVKey 29) Collapse Header")
    session.findById("wnd[0]").sendVKey(29)
    _sleep(SAP_DELAY_SHORT)

    logger.info(f"Header {header_state} → Ctrl+F7 (sendVKey 31) Collapse Item Detail")
    session.findById("wnd[0]").sendVKey(31)
    _sleep(SAP_DELAY_SHORT)

    # Re-deteksi setelah collapse — state bisa berubah
    tbl = _get_tbl_items(session)

    # Klik header kolom Material (elementAt(4)) sesuai VBS recording
    try:
        session.findById(tbl).columns.elementAt(4).selected = True
        logger.info(f"Header Material diklik via path ({tbl.split('subSUB0:')[1][:20]}...)")
        _sleep(SAP_DELAY_SHORT)
    except Exception as e:
        logger.warning(f"Gagal klik header Material: {e}")


# =============================================================================
#  STEP 10-11 — Input Deliv. Date & Net Price
# =============================================================================

def input_item_details(session, df_vp, get_item_detail_fn):
    logger.info("Input Delivery Date dan Net Price per item")
    total_rows = len(df_vp)
    logger.info(f"Total baris: {total_rows}")

    # Tentukan path tabel sesuai state header saat ini
    tbl = _get_tbl_items(session)
    logger.info(f"Path tabel: {'0013 (header terbuka)' if '0013' in tbl else '0016 (header tertutup)'}")

    for row_index in range(total_rows):
        eeind_id = f"{tbl}/ctxtMEPO1211-EEIND[9,{row_index}]"
        netpr_id = f"{tbl}/txtMEPO1211-NETPR[10,{row_index}]"

        if not _element_exists(session, eeind_id):
            logger.info(f"Baris SAP {row_index} tidak ada → selesai")
            break

        row_data = df_vp.iloc[row_index]
        material = str(row_data[COL_MATERIAL]).strip()

        if not material or material.lower() in ("nan", "none", ""):
            logger.info(f"Material kosong baris {row_index} → selesai")
            break

        deliv_date, net_price = get_item_detail_fn(df_vp, material)
        if deliv_date is None:
            logger.warning(f"Material '{material}' tidak ditemukan, skip baris {row_index}")
            continue

        deliv_date_sap = _format_date(str(deliv_date))
        net_price_sap  = _format_price(str(net_price))

        try:
            session.findById(eeind_id).text = deliv_date_sap
            session.findById(netpr_id).text = net_price_sap
            _sleep(0.1)
            logger.info(f"  ✓ Row {row_index} | {material} | {deliv_date_sap} | {net_price_sap}")
        except Exception as e:
            logger.error(f"  ✗ Gagal input baris {row_index} ({material}): {e}")

    logger.info("Input item details selesai")


def _format_date(date_str):
    date_str = str(date_str).strip()
    if re.match(r'\d{2}\.\d{2}\.\d{4}$', date_str):
        return date_str
    m = re.match(r'(\d{2})\.(\d{2})\.(\d{2})$', date_str)
    if m:
        return f"{m.group(1)}.{m.group(2)}.20{m.group(3)}"
    m = re.match(r'(\d{4})-(\d{2})-(\d{2})', date_str)
    if m:
        return f"{m.group(3)}.{m.group(2)}.{m.group(1)}"
    m = re.match(r'(\d{2})/(\d{2})/(\d{4})', date_str)
    if m:
        return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
    logger.warning(f"Format tanggal tidak dikenali: '{date_str}'")
    return date_str


def _format_price(price_str):
    price_str = price_str.strip().replace(",", "").replace(".", "")
    try:
        return f"{int(float(price_str)):,}".replace(",", ".") + " "
    except ValueError:
        logger.warning(f"Format harga tidak dikenali: '{price_str}'")
        return price_str + " "


# =============================================================================
#  STEP 12-13 — Save & Ambil No PO
# =============================================================================

def save_and_get_po_number(session):
    logger.info("Menyimpan PO (Ctrl+S)")
    session.findById("wnd[0]/tbar[0]/btn[11]").press()
    _sleep(SAP_DELAY_LONG)

    status_text = session.findById("wnd[0]/sbar").text
    logger.info(f"Status bar: '{status_text}'")

    match = re.search(r'\b(\d{10})\b', status_text)
    if match:
        logger.info(f"No PO: {match.group(1)}")
        return match.group(1)

    # Retry
    try:
        session.findById("wnd[0]").sendVKey(0)
        _sleep(SAP_DELAY_MEDIUM)
        status_text = session.findById("wnd[0]/sbar").text
        logger.info(f"Status bar (retry): '{status_text}'")
        match = re.search(r'\b(\d{10})\b', status_text)
        if match:
            return match.group(1)
    except Exception as e:
        logger.warning(f"Retry sbar gagal: {e}")

    logger.error(f"No PO tidak ditemukan: '{status_text}'")
    return None