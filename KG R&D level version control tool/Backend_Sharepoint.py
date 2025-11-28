"""
Backend-Sharepoint.py
Responsibilities:
- Fetch Excel files from SharePoint (recommended) or from a local folder (development fallback).
- Return a dict: {filename: pandas.ExcelFile}
- Provide a simple caching layer to avoid re-downloading repeatedly.
"""

import os
import io
from typing import Dict, Optional
import pandas as pd
from functools import lru_cache

# -------------------------
# CONFIG: DEVELOPMENT MODE
# -------------------------
# If you want to develop locally without SharePoint, set LOCAL_DEVELOPMENT=True
LOCAL_DEVELOPMENT = True
LOCAL_EXCEL_DIR = "./excel_backends"  # put manager edited files here for dev

# -------------------------
# SHARED: Download function
# -------------------------
def load_excel_files_from_local(folder: str = LOCAL_EXCEL_DIR) -> Dict[str, pd.ExcelFile]:
    """Load all .xlsx/.xls files from a local folder into pandas.ExcelFile objects."""
    files = {}
    if not os.path.isdir(folder):
        return files
    for fn in os.listdir(folder):
        if fn.lower().endswith((".xlsx", ".xls")):
            path = os.path.join(folder, fn)
            try:
                xf = pd.ExcelFile(path)
                files[fn] = xf
            except Exception as e:
                print(f"Failed to load {path}: {e}")
    return files

# -------------------------
# SHAREPOINT / GRAPH SAMPLE
# -------------------------
# NOTE: SharePoint authentication and environment differ between orgs.
# Below is a **sample** using MSAL + Microsoft Graph to download a file by driveId/itemId.
# You will likely need to adapt to your organization's auth method (app-only, delegated, username/password).
#
# pip install msal requests
#
# SAMPLE USAGE (pseudo):
#   token = get_graph_token(client_id, client_secret, tenant_id)
#   content = download_file_from_graph(drive_item_download_url, token)
#
# I intentionally keep this minimal — adapt to your tenant's recommended approach.
# -------------------------
import requests
import msal  # pip install msal

def get_graph_token(client_id: str, client_secret: str, tenant_id: str, scope: str="https://graph.microsoft.com/.default"):
    """
    Acquire app-only token using client credentials. Requires an app registration with appropriate Graph/SharePoint permissions.
    """
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    app = msal.ConfidentialClientApplication(client_id, authority=authority, client_credential=client_secret)
    result = app.acquire_token_for_client(scopes=[scope])
    if "access_token" in result:
        return result["access_token"]
    else:
        raise RuntimeError(f"Could not obtain token: {result}")

def download_file_from_graph(download_url: str, access_token: str) -> bytes:
    """
    download_url: a Microsoft Graph download URL, or you can call drive/items/{item-id}/content endpoint.
    """
    headers = {"Authorization": f"Bearer {access_token}"}
    resp = requests.get(download_url, headers=headers)
    resp.raise_for_status()
    return resp.content

# -------------------------
# HIGH LEVEL: fetch files
# -------------------------
@lru_cache(maxsize=1)
def fetch_excel_files_from_sharepoint_cached(
    sharepoint_config: Optional[dict] = None,
    local_fallback: bool = True,
) -> Dict[str, pd.ExcelFile]:
    """
    Return dict of {filename: pandas.ExcelFile}
    If LOCAL_DEVELOPMENT or local_fallback True and SharePoint isn't configured, load local files.
    sharepoint_config (example):
      {
        "client_id": "...",
        "client_secret": "...",
        "tenant_id": "...",
        "files": [
            # list of Graph download URLs OR dicts with site/drive/item info
            "https://graph.microsoft.com/v1.0/drives/<driveId>/items/<itemId>/content",
            ...
        ]
      }
    """
    if LOCAL_DEVELOPMENT:
        print("LOCAL_DEVELOPMENT: loading from local folder.")
        return load_excel_files_from_local(LOCAL_EXCEL_DIR)

    files = {}
    if not sharepoint_config:
        if local_fallback:
            return load_excel_files_from_local(LOCAL_EXCEL_DIR)
        return {}

    token = get_graph_token(sharepoint_config["client_id"], sharepoint_config["client_secret"], sharepoint_config["tenant_id"])
    for src in sharepoint_config.get("files", []):
        try:
            content = download_file_from_graph(src, token)
            xf = pd.ExcelFile(io.BytesIO(content))
            filename = src.split("/")[-1] or "sharepoint_file.xlsx"
            files[filename] = xf
        except Exception as e:
            print(f"Failed to download {src}: {e}")
    return files

# -------------------------
# HELPER: Read all workbooks into DataFrames (cache optional)
# -------------------------
def load_all_workbook_sheets(loaded_excelfiles: Dict[str, pd.ExcelFile]) -> Dict[str, Dict[str, pd.DataFrame]]:
    """
    Convert dict(filename -> ExcelFile) into dict(filename -> {sheetname -> DataFrame})
    """
    out = {}
    for fname, xf in loaded_excelfiles.items():
        sheets = {}
        try:
            for sheet in xf.sheet_names:
                df = xf.parse(sheet_name=sheet, dtype=str)  # load as strings to simplify searching
                sheets[sheet] = df
        except Exception as e:
            print(f"Error parsing {fname}: {e}")
        out[fname] = sheets
    return out

# Public API
def get_all_backend_workbooks(sharepoint_config: Optional[dict] = None, local_fallback: bool = True):
    excelfiles = fetch_excel_files_from_sharepoint_cached(sharepoint_config, local_fallback)
    return load_all_workbook_sheets(excelfiles)


# If run directly, show what would be loaded
if __name__ == "__main__":
    wb = get_all_backend_workbooks()
    print("Loaded workbooks:", list(wb.keys()))
