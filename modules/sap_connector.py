"""
sap_connector.py
Mengelola koneksi ke SAP GUI.
SAP harus sudah login sebelum script dijalankan.
"""

import win32com.client
import logging

logger = logging.getLogger(__name__)


def get_sap_session():
    """
    Ambil session SAP yang sedang aktif.
    Return: session object SAP GUI
    """
    try:
        SapGuiAuto  = win32com.client.GetObject("SAPGUI")
        application = SapGuiAuto.GetScriptingEngine
        connection  = application.Children(0)
        session     = connection.Children(0)
        logger.info("Koneksi SAP berhasil.")
        return session
    except Exception as e:
        logger.error(f"Gagal konek ke SAP: {e}")
        raise ConnectionError(
            f"Gagal konek ke SAP. Pastikan SAP sudah login dan Scripting diaktifkan.\nDetail: {e}"
        )