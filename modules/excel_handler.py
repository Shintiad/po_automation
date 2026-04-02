"""
excel_handler.py

write_po_number — strategi:
  Gunakan xlwings (akses via COM, sangat cepat) jika tersedia.
  Fallback: openpyxl SATU PASS — baca data ke memory, ubah, tulis ulang.
  Tidak ada double load_workbook lagi.
"""

import pandas as pd
import logging
from config.config import (
    EXCEL_PATH, SHEET_NAME,
    COL_NO_PO, COL_VENDOR, COL_PR,
    COL_NO_ITEM, COL_MATERIAL,
    COL_DELIV_DATE, COL_NET_PRICE
)

logger = logging.getLogger(__name__)


def read_pending_po():
    logger.info(f"Membaca file Excel: {EXCEL_PATH}")
    df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME, dtype=str, header=1)
    df.columns = df.columns.str.strip()
    mask_kosong = df[COL_NO_PO].isna() | df[COL_NO_PO].str.strip().eq("")
    df_pending  = df[mask_kosong].copy()
    logger.info(f"Total baris: {len(df)} | Pending PO: {len(df_pending)}")
    return df, df_pending


def get_vendors(df_pending):
    return df_pending[COL_VENDOR].dropna().unique().tolist()


def get_pr_by_vendor(df_pending, vendor):
    df_v = df_pending[df_pending[COL_VENDOR] == vendor]
    return df_v[COL_PR].dropna().unique().tolist()


def get_items_by_pr(df_pending, vendor, pr):
    df_vp = df_pending[
        (df_pending[COL_VENDOR] == vendor) &
        (df_pending[COL_PR]     == pr)
    ].copy()
    items = df_vp[COL_NO_ITEM].dropna().unique().tolist()
    return items, df_vp


def get_item_detail(df_vp, material):
    row = df_vp[df_vp[COL_MATERIAL] == material]
    if row.empty:
        logger.warning(f"Material {material} tidak ditemukan di data.")
        return None, None
    deliv_date = str(row.iloc[0][COL_DELIV_DATE]).strip()
    net_price  = str(row.iloc[0][COL_NET_PRICE]).strip()
    return deliv_date, net_price


# =============================================================================
#  write_po_number — primary: xlwings (COM), fallback: openpyxl single pass
# =============================================================================

def write_po_number(vendor, po_number):
    """
    Tulis No PO ke semua baris Vendor yang cocok dan No PO masih kosong.
    Mencoba xlwings dulu (cepat ~0.5 detik), fallback openpyxl satu pass.
    """
    logger.info(f"Menulis No PO {po_number} untuk Vendor {vendor}")
    try:
        _write_po_xlwings(vendor, po_number)
    except ImportError:
        logger.info("xlwings tidak tersedia, pakai openpyxl single-pass")
        _write_po_openpyxl(vendor, po_number)
    except Exception as e:
        logger.warning(f"xlwings gagal ({e}), fallback openpyxl")
        _write_po_openpyxl(vendor, po_number)


def _write_po_xlwings(vendor, po_number):
    """
    Tulis via xlwings — akses file Excel/WPS via COM tanpa load ulang.
    Sangat cepat karena bekerja langsung di memory aplikasi.
    """
    import xlwings as xw

    # Cek apakah file sudah terbuka di Excel/WPS yang sedang running
    # Jika ya, pakai instance yang ada (lebih cepat, tidak buka baru)
    app = None
    wb  = None
    opened_new = False

    for running_app in xw.apps:
        for book in running_app.books:
            try:
                import os
                if os.path.normcase(book.fullname) == os.path.normcase(EXCEL_PATH):
                    app = running_app
                    wb  = book
                    logger.info("xlwings: pakai instance Excel/WPS yang sudah terbuka")
                    break
            except Exception:
                pass
        if wb:
            break

    if wb is None:
        app = xw.App(visible=False, add_book=False)
        wb  = app.books.open(EXCEL_PATH)
        opened_new = True
        logger.info("xlwings: buka instance baru (tidak ada yang running)")

    try:
        ws  = wb.sheets[SHEET_NAME]

        # Header di baris 2
        header = ws.range("2:2").value  # list nilai baris 2
        col_vendor_idx = header.index(COL_VENDOR)   # 0-based
        col_no_po_idx  = header.index(COL_NO_PO)

        # Data mulai baris 3 — ambil 2 kolom saja
        last_row = ws.range("A" + str(ws.cells.last_cell.row)).end("up").row
        if last_row < 3:
            logger.info("Tidak ada data mulai baris 3")
            return

        col_vendor_letter = _col_letter(col_vendor_idx + 1)
        col_no_po_letter  = _col_letter(col_no_po_idx  + 1)

        vendor_vals = ws.range(
            f"{col_vendor_letter}3:{col_vendor_letter}{last_row}"
        ).value
        no_po_vals  = ws.range(
            f"{col_no_po_letter}3:{col_no_po_letter}{last_row}"
        ).value

        # Normalisasi ke list jika hanya 1 baris
        if not isinstance(vendor_vals, list):
            vendor_vals = [vendor_vals]
        if not isinstance(no_po_vals, list):
            no_po_vals = [no_po_vals]

        updated = 0
        for i, (v, p) in enumerate(zip(vendor_vals, no_po_vals)):
            v_str = str(v).strip() if v is not None else ""
            p_str = str(p).strip() if p is not None else ""
            if v_str == str(vendor).strip() and p_str == "":
                excel_row = i + 3
                ws.range(f"{col_no_po_letter}{excel_row}").value = po_number
                updated += 1

        wb.save()
        logger.info(f"✓ xlwings: No PO {po_number} ditulis ke {updated} baris")
    finally:
        if opened_new:
            try:
                wb.close()
            except Exception:
                pass
            try:
                app.quit()
            except Exception:
                pass


def _col_letter(n):
    """Konversi kolom 1-based ke huruf Excel (1→A, 26→Z, 27→AA)."""
    result = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        result = chr(65 + r) + result
    return result


def _write_po_openpyxl(vendor, po_number):
    """
    Fallback: openpyxl SATU PASS.
    Baca semua data ke memory dengan read_only=True (cepat),
    cari baris target, lalu buka sekali lagi hanya untuk tulis sel.
    Total: 2 load tapi pass pertama sangat cepat karena read_only.
    """
    from openpyxl import load_workbook

    # Pass 1: read_only scan (tidak load style/formula)
    wb_ro = load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws_ro = wb_ro[SHEET_NAME]

    header_row = next(ws_ro.iter_rows(min_row=2, max_row=2, values_only=True))
    header = [str(h).strip() if h is not None else "" for h in header_row]

    try:
        col_v = header.index(COL_VENDOR)
        col_p = header.index(COL_NO_PO)
    except ValueError as e:
        wb_ro.close()
        raise ValueError(f"Kolom tidak ditemukan: {e}")

    rows_to_update = []
    for excel_row, row in enumerate(
            ws_ro.iter_rows(min_row=3, values_only=True), start=3):
        v = row[col_v]
        p = row[col_p]
        if (v is not None and str(v).strip() == str(vendor).strip() and
                (p is None or str(p).strip() == "")):
            rows_to_update.append(excel_row)

    wb_ro.close()

    if not rows_to_update:
        logger.info(f"Tidak ada baris kosong untuk Vendor {vendor}")
        return

    logger.info(f"Baris yang diupdate: {rows_to_update}")

    # Pass 2: tulis hanya sel target
    wb = load_workbook(EXCEL_PATH, data_only=True, keep_links=False)
    ws = wb[SHEET_NAME]
    col_no_po_excel = col_p + 1   # 1-based

    for r in rows_to_update:
        ws.cell(row=r, column=col_no_po_excel).value = po_number

    wb.save(EXCEL_PATH)
    wb.close()
    logger.info(f"✓ openpyxl: No PO {po_number} ditulis ke {len(rows_to_update)} baris")