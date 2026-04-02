"""
main.py
Automasi Create PO di SAP ME21N.

Flow per vendor (MULTI-PR yang benar):
  1.  Koneksi SAP
  2.  Baca Excel → filter No PO kosong
  3.  Loop per Code Vendor:
      a. Buka ME21N (sekali per vendor)
      b. PR pertama:
           → open_purchase_requisition  (SELECT, centang, input PR, Execute)
           → input_vendor_and_org       (Supplier / Org / Group — hanya PR pertama)
           → adopt_pr                   (Adopt TANPA Collapse)
      c. PR ke-2, ke-3, dst:
           → open_purchase_requisition_next (input PR, Execute)
           → adopt_pr                       (Adopt TANPA Collapse)
      d. Setelah SEMUA PR di-Adopt:
           → collapse_item_details      (Ctrl+F7 — SEKALI untuk semua PR)
           → input_item_details         (input Deliv Date & Net Price semua item)
      e. save_and_get_po_number
      f. write_po_number ke Excel
      g. print_po
"""

# ── Auto-minimize terminal (letakkan PALING ATAS, sebelum import lain) ────────
import sys
if getattr(sys, 'frozen', False):
    import ctypes
    kernel32 = ctypes.windll.kernel32
    user32   = ctypes.windll.user32
    # Sembunyikan console window sepenuhnya (SW_HIDE = 0)
    # Terminal tidak muncul di layar maupun taskbar
    hwnd = kernel32.GetConsoleWindow()
    if hwnd:
        user32.ShowWindow(hwnd, 0)  # SW_HIDE

# ── Import lainnya (setelah minimize) ─────────────────────────────────────────
import logging
import os
import pandas as pd
from config.config import LOG_PATH
from modules.sap_connector  import get_sap_session
from modules.excel_handler  import (
    read_pending_po,
    get_vendors,
    get_pr_by_vendor,
    get_items_by_pr,
    get_item_detail,
    write_po_number
)
from modules.sap_po_creator import (
    open_me21n,
    open_purchase_requisition,
    open_purchase_requisition_next,
    input_vendor_and_org,
    adopt_pr,
    collapse_item_details,
    input_item_details,
    save_and_get_po_number
)
from modules.sap_po_printer import print_po

# ── Setup logging ──────────────────────────────────────────────────────────────
os.makedirs("logs", exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s — %(message)s",
    handlers=[
        logging.FileHandler(LOG_PATH, encoding="utf-8"),
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger(__name__)


def _show_popup(title, message):
    """Tampilkan popup Windows di atas semua window."""
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        messagebox.showinfo(title, message)
        root.destroy()
    except Exception as e:
        logger.warning(f"Gagal tampilkan popup: {e}")


def main():
    print("=" * 55)
    print("   AUTOMASI CREATE PURCHASE ORDER — SAP ME21N")
    print("=" * 55)
    logger.info("===== AUTOMASI DIMULAI =====")

    # ── Step 1: Koneksi SAP ───────────────────────────────────────────────────
    session = get_sap_session()
    print("✓ Terhubung ke SAP\n")

    # ── Step 2: Baca Excel & filter pending PO ────────────────────────────────
    df, df_pending = read_pending_po()
    if df_pending.empty:
        print("✓ Tidak ada data pending PO. Automasi selesai.")
        logger.info("Tidak ada pending PO.")
        _show_popup("Automasi Selesai", "Tidak ada data pending PO.\nTidak ada yang perlu diproses.")
        return

    print(f"✓ Ditemukan {len(df_pending)} baris pending PO\n")

    # ── Step 3: Loop per Code Vendor ──────────────────────────────────────────
    vendors = get_vendors(df_pending)
    vendor_success = []   # list vendor berhasil
    vendor_failed  = {}   # {vendor: alasan} — dict agar bisa tampil di popup
    po_results     = {}   # {vendor: po_number}

    for vendor in vendors:
        print(f"{'─' * 55}")
        print(f"▶  Vendor: {vendor}")
        logger.info(f"===== VENDOR: {vendor} =====")

        pr_list = get_pr_by_vendor(df_pending, vendor)
        print(f"   PR list: {pr_list}")

        vendor_ok = True

        # ── 3a. Buka ME21N ────────────────────────────────────────────────────
        try:
            open_me21n(session)
            print("   [ME21N] ✓ Terbuka, Document Overview ON")
        except Exception as e:
            logger.error(f"ERROR open_me21n vendor={vendor}: {e}")
            print(f"   ✗ Gagal buka ME21N: {e}")
            vendor_failed[vendor] = "Gagal buka ME21N"
            continue

        # Kumpulkan semua df_vp seluruh PR dalam vendor ini
        df_all_pr = []

        # ── 3b-c. Loop per PR: Execute + Adopt (TANPA Collapse) ───────────────
        for pr_idx, pr in enumerate(pr_list):
            pr_label = f"PR {pr} ({pr_idx + 1}/{len(pr_list)})"
            print(f"\n   ▶ {pr_label}")
            logger.info(f"  -- {pr_label} --")

            items, df_vp = get_items_by_pr(df_pending, vendor, pr)
            print(f"     No Item: {items}")
            df_all_pr.append(df_vp)

            # Execute PR
            try:
                if pr_idx == 0:
                    print(f"     [1/2] Input PR (pertama) + Execute...")
                    open_purchase_requisition(session, pr, items)
                else:
                    print(f"     [1/2] Input PR (berikutnya) + Execute...")
                    open_purchase_requisition_next(session, pr, items)
                print(f"     [1/2] ✓")
            except Exception as e:
                logger.error(f"ERROR input PR={pr}: {e}")
                print(f"     ✗ Gagal input PR: {e}")
                vendor_ok = False
                break

            # Input Vendor & Org hanya untuk PR pertama
            if pr_idx == 0:
                try:
                    print(f"     [+] Input Vendor & Org...")
                    input_vendor_and_org(session, vendor)
                    print(f"     [+] ✓")
                except Exception as e:
                    logger.error(f"ERROR input_vendor_and_org PR={pr}: {e}")
                    print(f"     ✗ Gagal input Vendor: {e}")
                    vendor_ok = False
                    break

            # Adopt (TANPA Collapse)
            try:
                print(f"     [2/2] Adopt PR (tanpa Collapse)...")
                adopt_pr(session)
                print(f"     [2/2] ✓")
            except Exception as e:
                logger.error(f"ERROR adopt_pr PR={pr}: {e}")
                print(f"     ✗ Gagal Adopt PR: {e}")
                vendor_ok = False
                break

            print(f"     ✓ {pr_label} di-Adopt")
            logger.info(f"  {pr_label} di-Adopt")

        if not vendor_ok:
            print(f"\n   → Skip ke Vendor berikutnya (ada error)\n")
            logger.warning(f"Vendor {vendor} dilewati karena error")
            vendor_failed[vendor] = "Error saat proses PR"
            continue

        # ── 3d. Collapse SEKALI → input semua item ────────────────────────────
        print(f"\n   [Collapse] Collapse Item Details...")
        try:
            collapse_item_details(session)
            print(f"   [Collapse] ✓")
        except Exception as e:
            logger.error(f"ERROR collapse_item_details vendor={vendor}: {e}")
            print(f"   ✗ Gagal Collapse: {e}")
            vendor_failed[vendor] = "Gagal Collapse Item Details"
            continue

        df_combined = pd.concat(df_all_pr, ignore_index=True)
        logger.info(f"Total item semua PR untuk vendor {vendor}: {len(df_combined)}")

        print(f"   [Input] Input Deliv. Date & Net Price ({len(df_combined)} item)...")
        try:
            input_item_details(session, df_combined, get_item_detail)
            print(f"   [Input] ✓")
        except Exception as e:
            logger.error(f"ERROR input_item_details vendor={vendor}: {e}")
            print(f"   ✗ Gagal input item details: {e}")
            vendor_failed[vendor] = "Gagal input Deliv Date/Net Price"
            continue

        # ── 3e. Save → ambil No PO ────────────────────────────────────────────
        try:
            print(f"   [Save] Menyimpan PO...")
            po_number = save_and_get_po_number(session)
        except Exception as e:
            logger.error(f"ERROR save vendor={vendor}: {e}")
            print(f"   ✗ Gagal Save: {e}")
            vendor_failed[vendor] = "Gagal Save PO"
            continue

        if not po_number:
            print(f"   ✗ No PO tidak ditemukan untuk Vendor {vendor}")
            logger.error(f"No PO tidak ditemukan — Vendor: {vendor}")
            vendor_failed[vendor] = "No PO tidak ditemukan di status bar"
            continue

        print(f"   ✓ No PO: {po_number}")
        logger.info(f"No PO: {po_number}")

        # ── 3f. Tulis No PO ke Excel ──────────────────────────────────────────
        try:
            write_po_number(vendor, po_number)
            print(f"   ✓ No PO ditulis ke Excel")
        except Exception as e:
            logger.error(f"ERROR write_po_number vendor={vendor}: {e}")
            print(f"   ✗ Gagal tulis Excel: {e}")

        # ── 3g. Print PO ──────────────────────────────────────────────────────
        try:
            print(f"   [Print] Mencetak PO {po_number}...")
            print_po(session, po_number)
            print(f"   ✓ PO dikirim ke printer")
        except Exception as e:
            logger.error(f"ERROR print_po po={po_number}: {e}")
            print(f"   ✗ Gagal print: {e}")

        print(f"\n   ✓ Vendor {vendor} selesai\n")
        logger.info(f"===== VENDOR {vendor} SELESAI =====")
        vendor_success.append(vendor)
        po_results[vendor] = po_number

    # ── Selesai — tampilkan ringkasan di CMD dan popup ─────────────────────────
    print("=" * 55)
    print("   AUTOMASI SELESAI")
    print("=" * 55)
    logger.info("===== AUTOMASI SELESAI =====")

    # Susun pesan ringkasan — tampilkan No PO yang terbuat
    lines = ["✅ Proses Create PO selesai!\n"]
    if po_results:
        lines.append(f"No PO terbuat ({len(po_results)}):")
        for v, po in po_results.items():
            lines.append(f"  • {po}  (Vendor {v})")
    if vendor_failed:
        lines.append(f"\nGagal/Dilewati ({len(vendor_failed)} vendor):")
        for v, reason in vendor_failed.items():
            lines.append(f"  • Vendor {v}: {reason}")
    lines.append("\nSilakan cek file Excel dan SAP untuk hasilnya.")

    _show_popup("Automasi Selesai", "\n".join(lines))


if __name__ == "__main__":
    main()