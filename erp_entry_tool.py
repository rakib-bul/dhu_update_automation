# -*- coding: utf-8 -*-
"""
ERP Excel -> Web Entry Tool (Sewing DHU + Sewing Reject Entry + Finishing Reject) (Tkinter GUI + Selenium)
----------------------------------------------------
pip install pandas openpyxl selenium

ফিচার:
  * Login (পাসওয়ার্ড কোডে হার্ডকোড নেই; GUI / ENV ERP_PASSWORD / Windows-এনক্রিপ্টেড erp_pass.dat থেকে নেয়)
  * Excel লোড, Sheet সিলেক্ট, তারিখ/Floor/Line/Buyer ফিল্টার, Preview
  * Mapping: erp_config.json ফাইলে (📁 ফোল্ডার বাটন)
  * Dry-run, Start / Pause / Stop, Progress bar, Live log
  * Resume: যে রো একবার সফল হয়েছে সেটা আবার এন্ট্রি হবে না (done_log.csv)
  * ১-৩টি Chrome ব্রাউজার সমান্তরালে (কাজ ভাগ হয়ে চলে)
  * Retry (শুধু ব্যর্থ রো), Excel যাচাই, LIVE/TEST ব্যাজ, রান শেষের সারসংক্ষেপ, প্রতিদিনের লগ ফাইল (logs/)
  * ব্যর্থ রো failed_rows.csv + সুন্দর failed_report.html এ সেভ হয়; 📄 Report বাটনে রঙিন রিপোর্ট
  * 🔄 Google Sheet Update বাটন: Excel এর VBA (Google Sheet → Excel) নিজে চালায় (pip install pywin32)
  * ⏰ অটো শিডিউল: প্রতিদিন নির্দিষ্ট সময়ে Google Update → DHU → Sewing Reject → Finishing Reject একটানা,
    ক্যাচ-আপ (PC বন্ধ থাকলে চালু হয়ে ধরে), রিট্রাই, lock, দৈনিক লগ; Task Scheduler এও বসানো যায় (--auto)
"""
import calendar
import csv
import datetime as dt
import json
import math
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
import tkinter.font as tkfont
import urllib.parse
import webbrowser
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

import pandas as pd
from erp_modules import excel as excel_helpers
from erp_modules import selenium_helpers
from erp_modules import storage as storage_helpers
from selenium import webdriver
from selenium.common.exceptions import (ElementClickInterceptedException,
                                        NoAlertPresentException,
                                        NoSuchElementException,
                                        WebDriverException)
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import Select

# EXE (PyInstaller) হলে config/log/report EXE এর পাশেই থাকবে, temp ফোল্ডারে নয়
APP_DIR = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) \
    else os.path.dirname(os.path.abspath(__file__))
# টুলের নিজের ডাটা ফাইল প্রোগ্রাম-ফোল্ডারে নয়, Windows user এর AppData তে থাকে
DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "DHU_Tool")
CONFIG_FILE = os.path.join(DATA_DIR, "erp_config.json")
DONE_LOG = os.path.join(DATA_DIR, "done_log.csv")
FAILED_FILE = os.path.join(DATA_DIR, "failed_rows.csv")
INSPECT_FILE = os.path.join(DATA_DIR, "inspect_dump.txt")
PASS_FILE = os.path.join(DATA_DIR, "erp_pass.dat")


def move_old_files():
    storage_helpers.move_old_files(APP_DIR, DATA_DIR)


# অফিসিয়াল হালকা রঙের তালিকা (পুরো UI এ এগুলোই ব্যবহার হয়)
UI = {"bg": "#F3F6F9", "navy": "#1E3A5F", "navy2": "#2C4A73", "slate": "#5B6B7F", "line": "#C9D3DF",
      "soft": "#E6ECF3", "green": "#2E7D5B", "red": "#A94442", "text": "#1F2937",
      "alp": "#E2E9F1", "alp2": "#CFDAE6"}

BY = {"id": By.ID, "name": By.NAME, "css": By.CSS_SELECTOR,
      "xpath": By.XPATH, "text": By.LINK_TEXT}

# ---------------------------------------------------------------------------
# Default config. ERP এন্ট্রি ফর্মের selector গুলো আপনার ফর্ম অনুযায়ী বদলাতে হবে
# ("Inspect Page" বাটন দিয়ে ID/Name দেখে নিন)।
# ---------------------------------------------------------------------------
DEFAULT_CONFIG = {
    "config_version": 23,
    "base_url": "http://10.70.20.23/erp/index.php?module_id=7",
    "username": "mahi.uddin",
    "menu_text": "Bundle Wise Sewing Output",
    "page_url": "",
    "login": {"user": None, "password": None},  # {"by":"id","value":".."} দিলে override
    "profiles": {
        "Sewing DHU": {
            "done_name": "Sewing Defects",   # আগের done_log এর সাথে মিল রাখতে
            "sheet": "SEWING DEFECTS DETAILS",
            "date_column": "DATE",
            "date_format": "%d-%m-%Y",
            "filter_columns": {"floor": "FLOOR", "line": "LINE", "buyer": "BUYER"},
            "defects_start_after": "TLS DEFECTS QTY.",
            "defects_end_before": "Column1",
            # Excel নাম -> ERP তে যে নামে আছে (মিলছে না এমন নামের জন্য)। যেমন {"Open Seam": "Open seam / Broken stitch"}
            "defect_alias": {},
            # ধাপগুলো উপর থেকে নিচে একে একে চলে।
            # action: select | dblclick | type | click | wait | defects | save | todo
            "steps": [
                {"note": "Company (Excel F কলাম = JOB NO. এর শুরুর অক্ষর দেখে)",
                 "action": "select", "by": "id", "value": "cbo_company_name",
                 "from_column": "JOB NO.",
                 "prefix_map": {"SGL": "Southern Garments Limited",
                                "RAL": "Renaissance Apparels Limited"}},
                {"note": "Source = In-house", "action": "select", "by": "xpath",
                 "value": "//select[option[normalize-space()='In-house']]", "text": "In-house"},
                {"note": "Working company", "action": "select", "by": "xpath",
                 "value": "//select[option[normalize-space()='--- Select ---']]",
                 "text": "Southern Garments Limited"},
                {"note": "Challan ঘরে ডাবল ক্লিক (সার্চ পপআপ খোলে)", "action": "dblclick",
                 "by": "id", "value": "txt_challan_no"},
                {"action": "wait", "seconds": 2},
                {"note": "PO (Excel G কলাম) পেস্ট", "action": "type", "by": "id",
                 "value": "txt_order_no", "popup": True, "from_column": "PO NO"},
                {"note": "Date (Excel DATE)", "action": "type", "by": "id",
                 "value": "txt_issue_date", "popup": True, "from_column": "DATE", "format": "%d-%m-%Y"},
                {"note": "Show বাটন", "action": "click", "by": "xpath",
                 "value": "//input[@type='button' and @value='Show']", "popup": True},
                {"action": "wait", "seconds": 2},
                {"note": "রেজাল্টের Search ঘরে Line লিখে ফিল্টার (Excel LINE)", "action": "type",
                 "by": "id", "value": "flt11_tbl_list_search", "popup": True,
                 "from_column": "LINE", "ensure_prefix": "Line ", "enter": True,
                 "optional": True, "timeout": 15},
                {"action": "wait", "seconds": 1.5},
                {"note": "রেজাল্টে PO মিলিয়ে ক্লিক ({PO NO} = Excel G কলাম)", "action": "click",
                 "by": "xpath", "popup": True,
                 "value": "//table[@id='tbl_list_search']//tr[td][.//*[normalize-space()='{PO NO}']]",
                 "timeout": 5,
                 # PO লেখা না মিললে: Line ফিল্টারের পর যে রো গুলো দেখা যাচ্ছে তার প্রথমটায় ক্লিক
                 "fallbacks": ["//table[@id='tbl_list_search']//tr[starts-with(@id,'search')]",
                               "//table[@id='tbl_list_search']//tr[@onclick]"],
                 "on_missing": "সার্চ রেজাল্টে এই PO পাওয়া যায়নি"},
                {"action": "wait", "seconds": 3},
                {"note": "Alter Qty ঘরে ডাবল ক্লিক (ডিফেক্ট পপআপ) — কোন সারি হবে তা নিশ্চিত করুন",
                 "action": "dblclick", "by": "xpath",
                 "value": "(//input[starts-with(@id,'alterQty_')])[1]"},
                {"action": "wait", "seconds": 2},
                {"note": "ডিফেক্ট সংখ্যা বসানো (নাম মিলিয়ে txtDefectQnty_N)", "action": "defects",
                 "on_missing_defect": "skip"},
                {"note": "Close বাটন", "action": "click", "by": "xpath", "popup": True,
                 "value": "//input[@id='main_close' and @value='Close']"},
                {"action": "wait", "seconds": 1},
                {"note": "Alter Qty ঘরে (যেখানে ডাবল ক্লিক করেছিলাম) ভেতরের সব ডিফেক্টের মোট পেস্ট",
                 "action": "paste_total"},
                {"note": "Update বাটনে ক্লিক (সবশেষে সেভ)", "action": "save", "by": "id",
                 "value": "update1", "wait": 2}
            ],
            # {col} = ডিফেক্টের নাম (Excel হেডার, শেষের সংখ্যা বাদ দিয়ে)
            "defect_input_xpath": "//tr[td[normalize-space()='{col}']]//input[@type='text']"
        },
        "Sewing Reject Entry": {
            "kind": "reject",
            "sheet": "REJECTION DETAILS N",
            "header_row": 6,                 # Excel এর কত নম্বর row এ হেডার
            "date_column": "DATE",
            "section_filter": "SEWING",      # শুধু এই Section এর রো (Bundle Wise SEWING Output পেজ)
            "reject_total_column": "REJECTION QTY",
            "size_code_col": 15,             # সাইজ কোড (A-E) এর কলাম = O (১-ভিত্তিক)
            "size_table_rows": [1, 5],       # উপরের সাইজ-টেবিল row 1-5
            # পপআপে বসানোর কারণের কলাম (F FABRIC HOLE ... OTHERS), TTL এর আগ পর্যন্ত
            "reasons_start": "F FABRIC HOLE",
            "reasons_end_before": "TTL (FOR CROSS CHECK)",
            "steps": [
                {"note": "Company (JOB এর শুরুর অক্ষর দেখে)",
                 "action": "select", "by": "id", "value": "cbo_company_name",
                 "from_column": "JOB",
                 "prefix_map": {"SGL": "Southern Garments Limited",
                                "RAL": "Renaissance Apparels Limited"}},
                {"note": "Source = In-house", "action": "select", "by": "xpath",
                 "value": "//select[option[normalize-space()='In-house']]", "text": "In-house"},
                {"note": "Working company", "action": "select", "by": "xpath",
                 "value": "//select[option[normalize-space()='--- Select ---']]",
                 "text": "Southern Garments Limited"},
                {"note": "Challan ঘরে ডাবল ক্লিক (সার্চ পপআপ খোলে)", "action": "dblclick",
                 "by": "id", "value": "txt_challan_no"},
                {"action": "wait", "seconds": 2},
                {"note": "PO (Excel PO NO) পেস্ট", "action": "type", "by": "id",
                 "value": "txt_order_no", "popup": True, "from_column": "PO NO"},
                {"note": "Date (Excel DATE)", "action": "type", "by": "id",
                 "value": "txt_issue_date", "popup": True, "from_column": "DATE", "format": "%d-%m-%Y"},
                {"note": "Show বাটন", "action": "click", "by": "xpath",
                 "value": "//input[@type='button' and @value='Show']", "popup": True},
                {"action": "wait", "seconds": 2},
                {"note": "রেজাল্টের Search ঘরে Line লিখে ফিল্টার (Excel LINE NO)", "action": "type",
                 "by": "id", "value": "flt11_tbl_list_search", "popup": True,
                 "from_column": "LINE NO", "ensure_prefix": "Line ", "enter": True,
                 "optional": True, "timeout": 15},
                {"action": "wait", "seconds": 1.5},
                {"note": "রেজাল্টে PO মিলিয়ে ক্লিক ({PO NO} = Excel PO NO)", "action": "click",
                 "by": "xpath", "popup": True,
                 "value": "//table[@id='tbl_list_search']//tr[td][.//*[normalize-space()='{PO NO}']]",
                 "timeout": 5,
                 # PO লেখা না মিললে: Line ফিল্টারের পর যে রো গুলো দেখা যাচ্ছে তার প্রথমটায় ক্লিক
                 "fallbacks": ["//table[@id='tbl_list_search']//tr[starts-with(@id,'search')]",
                               "//table[@id='tbl_list_search']//tr[@onclick]"],
                 "on_missing": "সার্চ রেজাল্টে এই PO পাওয়া যায়নি"},
                {"action": "wait", "seconds": 3},
                {"note": "প্রথম বান্ডেলের Reject ঘরে ডাবল ক্লিক (এন্ট্রি পপআপ খোলে)", "action": "dblclick",
                 "by": "xpath", "value": "(//table[@id='tbl_details']//input[starts-with(@id,'rejectQty_')])[1]"},
                {"action": "wait", "seconds": 2},
                {"note": "পপআপের Reject বক্সে মোট রিজেক্ট পরিমাণ বসানো", "action": "reject_popup"},
                {"note": "Close বাটন", "action": "click", "by": "xpath", "popup": True,
                 "value": "//input[@id='main_close' and @value='Close']",
                 "fallbacks": ["//input[@type='button' and @value='Close']"]},
                {"action": "wait", "seconds": 1},
                {"note": "Reject ঘরে (যেখানে ডাবল ক্লিক করেছিলাম) মোট পরিমাণ পেস্ট",
                 "action": "paste_total"},
                {"note": "Update বাটনে ক্লিক (সবশেষে সেভ)", "action": "save", "by": "id",
                 "value": "update1", "wait": 2}
            ]
        },
        "Finishing Reject": {
            "kind": "reject",
            "menu_text": "Poly Entry",           # এই কাজের পেজ (মেনুর নাম)
            "sheet": "REJECTION DETAILS N",
            "header_row": 6,
            "date_column": "DATE",
            "section_filter": "FINISHING",       # শুধু Excel এর C কলামে FINISHING
            "reject_total_column": "REJECTION QTY",
            "size_code_col": 15,
            "size_table_rows": [1, 5],
            "reasons_start": "F FABRIC HOLE",
            "reasons_end_before": "TTL (FOR CROSS CHECK)",
            "steps": [
                {"note": "Company (JOB এর শুরুর অক্ষর দেখে; ঘরটা disabled তাই JS দিয়ে)", "action": "select",
                 "by": "id", "value": "cbo_company_name", "js": True, "from_column": "JOB",
                 "prefix_map": {"SGL": "Southern Garments Limited",
                                "RAL": "Renaissance Apparels Limited"}},
                {"note": "Source = In-house", "action": "select", "by": "id",
                 "value": "cbo_source", "text": "In-house", "js": True},
                {"action": "wait", "seconds": 2},
                {"note": "Working company", "action": "select", "by": "id",
                 "value": "cbo_poly_company", "text": "Southern Garments Limited", "js": True},
                {"action": "wait", "seconds": 1.5},
                {"note": "Order No ঘরে ডাবল ক্লিক (সার্চ পপআপ খোলে)", "action": "dblclick",
                 "by": "id", "value": "txt_order_no"},
                {"action": "wait", "seconds": 2},
                {"note": "PO (Excel PO NO) পেস্ট", "action": "type", "by": "id",
                 "value": "txt_search_common", "popup": True, "from_column": "PO NO"},
                {"note": "Show বাটন (Date Range ছাড়া, শুধু PO)", "action": "click", "by": "id", "value": "btn_show", "popup": True},
                {"action": "wait", "seconds": 2},
                {"note": "পপআপের প্রথম রেজাল্ট ক্লিক → মূল তালিকায় তারিখ ফিল্টার (flt3_tbl_list_search) → প্রথম সারি ক্লিক → Update সক্রিয় যাচাই",
                 "action": "poly_pick", "date_filter_col": 3},
                {"action": "wait", "seconds": 1},
                {"note": "রিজেক্ট পরিমাণ (Excel REJECTION QTY) পেস্ট", "action": "type", "by": "id",
                 "value": "txt_reject_qnty", "from_column": "REJECTION QTY"},
                {"note": "Update বাটনে ক্লিক (সবশেষে সেভ)", "action": "save", "by": "id",
                 "value": "update1", "wait": 2}
            ]
        }
    }
}


def _dpapi(data, protect):
    """Windows DPAPI: যে Windows user এনক্রিপ্ট করেছে শুধু সে-ই খুলতে পারে"""
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(data, len(data))
    src, out = BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char))), BLOB()
    fn = ctypes.windll.crypt32.CryptProtectData if protect else ctypes.windll.crypt32.CryptUnprotectData
    if not fn(ctypes.byref(src), None, None, None, None, 1, ctypes.byref(out)):
        raise OSError("DPAPI failed")
    try:
        return ctypes.string_at(out.pbData, out.cbData)
    finally:
        free = ctypes.windll.kernel32.LocalFree
        free.argtypes = [ctypes.c_void_p]
        free(ctypes.cast(out.pbData, ctypes.c_void_p))


def load_password():
    return storage_helpers.load_password(PASS_FILE)


def save_password(pwd):
    return storage_helpers.save_password(PASS_FILE, pwd)


def load_config():
    return storage_helpers.load_config(CONFIG_FILE, DEFAULT_CONFIG)


def save_config(cfg):
    storage_helpers.save_config(CONFIG_FILE, cfg)


# ---------------------------------------------------------------------------
# Excel helpers
# ---------------------------------------------------------------------------
def clean_label(col):
    return excel_helpers.clean_label(col)


def fmt_val(v):
    return excel_helpers.fmt_val(v)


def load_sheet_reject(path, profile):
    return excel_helpers.load_sheet_reject(path, profile)
    """হেডার row 6; উপরের row 1-5 এ সাইজ-টেবিল (A-E); সাইজ কলামগুলোর হেডার নেই।
    প্রতি রো তে '_sizes' = {সাইজ: পরিমাণ} বানায় (সাইজ কোড দেখে সাইজের নাম বের করে)।"""
    raw = pd.read_excel(path, sheet_name=profile["sheet"], header=None)
    h = int(profile["header_row"]) - 1
    hdr = list(raw.iloc[h])
    code_c = int(profile["size_code_col"]) - 1
    first_def = next((i for i in range(code_c + 1, len(hdr)) if pd.notna(hdr[i])), len(hdr))
    r0, r1 = profile["size_table_rows"]
    table = {}
    for r in range(r0 - 1, r1):
        code = fmt_val(raw.iloc[r, code_c])
        if code:
            table[code] = [fmt_val(raw.iloc[r, c]) for c in range(code_c + 1, first_def)]
    cols = [str(c).strip() if pd.notna(c) else f"_c{i}" for i, c in enumerate(hdr)]
    df = raw.iloc[h + 1:].copy()
    df.columns = cols
    df["_xl_row"] = df.index + 1  # Excel এর আসল row নম্বর
    dcol = profile["date_column"]
    df[dcol] = pd.to_datetime(df[dcol], errors="coerce")
    df = df[df[dcol].notna()]
    sec = profile.get("section_filter")
    if sec:
        sc = "SECTION" if "SECTION" in df.columns else df.columns[2]  # C কলাম
        df = df[df[sc].astype(str).str.strip().str.upper() == sec.upper()]
    tot = profile.get("reject_total_column")
    if tot in df.columns:
        df = df[pd.to_numeric(df[tot], errors="coerce").fillna(0) > 0]
    sizes_all, codes = [], []
    for _, r in df.iterrows():
        code = fmt_val(r.iloc[code_c])
        labels = table.get(code)
        d = {}
        if labels:
            for k, c in enumerate(range(code_c + 1, first_def)):
                v = pd.to_numeric(r.iloc[c], errors="coerce")
                if pd.notna(v) and v != 0 and labels[k]:
                    d[labels[k]] = d.get(labels[k], 0) + int(v)
        sizes_all.append(d)
        codes.append(code)
    df["_sizes"] = sizes_all
    df["_size_code"] = codes
    # কারণ কলাম (F FABRIC HOLE ... OTHERS) -> {হেডার: পরিমাণ}
    cl = list(df.columns)
    rs, re_ = profile.get("reasons_start"), profile.get("reasons_end_before")
    rcols = []
    if rs in cl:
        rcols = cl[cl.index(rs):]
        if re_ in rcols:
            rcols = rcols[:rcols.index(re_)]
        rcols = [c for c in rcols if not str(c).startswith("_")]
    reasons_all = []
    for _, r in df.iterrows():
        d = {}
        for c in rcols:
            v = pd.to_numeric(r[c], errors="coerce")
            if pd.notna(v) and v != 0:
                d[str(c).strip()] = int(v)
        reasons_all.append(d)
    df["_reasons"] = reasons_all
    return df.reset_index(drop=True)


def load_sheet(path, profile):
    return excel_helpers.load_sheet(path, profile)
    if profile.get("kind") == "reject":
        return load_sheet_reject(path, profile)
    df = pd.read_excel(path, sheet_name=profile["sheet"])
    df.columns = [re.sub(r"\s+", " ", str(c)).strip() for c in df.columns]
    df = df.dropna(how="all").reset_index(drop=False).rename(columns={"index": "_xl_row"})
    df["_xl_row"] = df["_xl_row"] + 2  # Excel এর আসল row নম্বর
    dcol = profile["date_column"]
    df[dcol] = pd.to_datetime(df[dcol], errors="coerce")
    return df


def defect_columns(df, profile):
    return excel_helpers.defect_columns(df, profile)
    cols = [c for c in df.columns if c != "_xl_row"]
    start = profile["defects_start_after"].strip()
    if start not in cols:
        return []
    cols = cols[cols.index(start) + 1:]
    end = profile.get("defects_end_before", "").strip()
    if end in cols:  # Total/DHU/% ইত্যাদি হিসাব-করা কলাম বাদ
        cols = cols[:cols.index(end)]
    return cols


def row_defects(row, dcols):
    return excel_helpers.row_defects(row, dcols)
    """একই নামের কলাম (Down Stitch / Down Stitch3) যোগ করে dict দেয়"""
    out = {}
    for c in dcols:
        v = row[c]
        if pd.isna(v) or v == 0:
            continue
        try:
            n = float(v)
        except ValueError:
            continue
        out[clean_label(c)] = out.get(clean_label(c), 0) + n
    return {k: int(v) if float(v).is_integer() else v for k, v in out.items()}


def load_done():
    return storage_helpers.load_done(DONE_LOG)
    if not os.path.exists(DONE_LOG):
        return set()
    with open(DONE_LOG, encoding="utf-8") as f:
        return {line.strip().split(",")[0] for line in f if line.strip()}


def mark_done(key):
    return storage_helpers.mark_done(DONE_LOG, key)
    with open(DONE_LOG, "a", encoding="utf-8") as f:
        f.write(f"{key},{dt.datetime.now().isoformat(timespec='seconds')}\n")


# ---------------------------------------------------------------------------
# Selenium helpers (iframe সহ খোঁজে — ERP সাধারণত page_container iframe ব্যবহার করে)
# ---------------------------------------------------------------------------
def _search(drv, by, val, depth=0):
    return selenium_helpers.search(drv, by, val, depth)
    els = drv.find_elements(by, val)
    if els:
        return els[0]
    if depth >= 3:
        return None
    n = len(drv.find_elements(By.CSS_SELECTOR, "iframe,frame"))
    for i in range(n):
        try:
            drv.switch_to.frame(drv.find_elements(By.CSS_SELECTOR, "iframe,frame")[i])
            r = _search(drv, by, val, depth + 1)
            if r:
                return r
            drv.switch_to.parent_frame()
        except WebDriverException:
            try:
                drv.switch_to.parent_frame()
            except WebDriverException:
                pass
    return None


def _search_visible_in_frames(drv, by, val, depth=0):
    return selenium_helpers.search_visible_in_frames(drv, by, val, depth)
    """শুধু iframe গুলোতে (গভীর থেকে) দৃশ্যমান এলিমেন্ট খোঁজে — পপআপের জন্য"""
    if depth >= 3:
        return None
    n = len(drv.find_elements(By.CSS_SELECTOR, "iframe,frame"))
    for i in reversed(range(n)):  # সবচেয়ে নতুন (পপআপ) ফ্রেম আগে
        try:
            drv.switch_to.frame(drv.find_elements(By.CSS_SELECTOR, "iframe,frame")[i])
            deeper = _search_visible_in_frames(drv, by, val, depth + 1)
            if deeper is not None:
                return deeper
            for el in drv.find_elements(by, val):
                if el.is_displayed():
                    return el
            drv.switch_to.parent_frame()
        except WebDriverException:
            try:
                drv.switch_to.parent_frame()
            except WebDriverException:
                pass
    return None


def locate(drv, sel, timeout=None):
    return selenium_helpers.locate(drv, sel, timeout)
    """sel: {"by","value", "popup":true (পপআপ ফ্রেম আগে খোঁজো), "timeout":সেকেন্ড}"""
    by = BY[sel["by"]]
    timeout = timeout if timeout is not None else float(sel.get("timeout", 8))
    end = time.time() + timeout
    while time.time() < end:
        drv.switch_to.default_content()
        if sel.get("popup"):
            el = _search_visible_in_frames(drv, by, sel["value"])
            if el is not None:
                return el
            drv.switch_to.default_content()
        el = _search(drv, by, sel["value"])
        if el is not None and (not sel.get("popup") or el.is_displayed()):
            return el
        time.sleep(0.3)
    raise NoSuchElementException(sel.get("on_missing") or f"{sel['by']}={sel['value']}")


def set_text(drv, el, value):
    return selenium_helpers.set_text(drv, el, value)
    try:
        el.clear()
        el.send_keys(value)
    except WebDriverException:
        drv.execute_script("arguments[0].value=arguments[1];", el, value)
    drv.execute_script(
        "arguments[0].dispatchEvent(new Event('change',{bubbles:true}));"
        "arguments[0].dispatchEvent(new Event('blur',{bubbles:true}));", el)


def set_select(drv, el, value):
    return selenium_helpers.set_select(drv, el, value)
    s = Select(el)
    v = value.strip().lower()
    target = None
    for o in s.options:
        if o.text.strip().lower() == v:
            target = o
            break
    if target is None:
        for o in s.options:  # contains match
            if v in o.text.strip().lower():
                target = o
                break
    if target is None:
        raise NoSuchElementException(f"Dropdown এ '{value}' পাওয়া যায়নি")
    s.select_by_visible_text(target.text)
    drv.execute_script("arguments[0].dispatchEvent(new Event('change',{bubbles:true}));", el)
    time.sleep(0.8)  # onchange লোড হওয়ার সময়


def set_select_js(drv, st, value, wait=10):
    """ড্রপডাউন বাছা JS দিয়ে: disabled হলেও চলে, AJAX এ অপশন পুনরায় লোড হলে অপেক্ষা করে আবার খোঁজে,
    শেষে onchange ইভেন্ট পাঠায় (ERP এর fnc_loadvariable / load_drop_down চলার জন্য)।"""
    v = value.strip().lower()
    end, last = time.time() + wait, []
    while True:
        try:
            el = locate(drv, {**st, "timeout": 2})
            opts = drv.execute_script(
                "return Array.from(arguments[0].options).map(function(o){return [o.value,o.text.trim()];});", el)
            last = [t for _, t in opts]
            hit = next((val for val, t in opts if t.lower() == v), None)
            if hit is None:
                hit = next((val for val, t in opts if v and v in t.lower() and val not in ("0", "")), None)
            if hit is not None:
                drv.execute_script("var e=arguments[0]; e.value=arguments[1];"
                                   "e.dispatchEvent(new Event('change',{bubbles:true}));", el, hit)
                time.sleep(1.2)   # onchange এর AJAX লোড হওয়ার সময়
                return
        except (NoSuchElementException, WebDriverException):
            pass
        if time.time() > end:
            raise NoSuchElementException(f"Dropdown এ '{value}' পাওয়া যায়নি (আছে: {', '.join(last[:8]) or 'কিছুই না'})")
        time.sleep(0.5)


def accept_alert(drv):
    return selenium_helpers.accept_alert(drv)
    try:
        a = drv.switch_to.alert
        txt = a.text
        a.accept()
        return txt
    except NoAlertPresentException:
        return ""


def inspect_page(drv):
    """বর্তমান পেজ (সব iframe সহ) এর ইনপুট/সিলেক্ট/বাটন ডাম্প করে"""
    lines = []

    def dump(path):
        for el in drv.find_elements(By.CSS_SELECTOR, "input,select,textarea,button"):
            lines.append(f"[{path}] <{el.tag_name}> id={el.get_attribute('id')!r} "
                         f"name={el.get_attribute('name')!r} type={el.get_attribute('type')!r} "
                         f"value={(el.get_attribute('value') or '')[:25]!r}")
        n = len(drv.find_elements(By.CSS_SELECTOR, "iframe,frame"))
        for i in range(n):
            drv.switch_to.frame(drv.find_elements(By.CSS_SELECTOR, "iframe,frame")[i])
            dump(f"{path}/frame{i}")
            drv.switch_to.parent_frame()

    drv.switch_to.default_content()
    dump("main")
    drv.switch_to.default_content()
    with open(INSPECT_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return len(lines)


# ---------------------------------------------------------------------------
# GUI (এক স্ক্রিনের সহজ ইন্টারফেস)
# ---------------------------------------------------------------------------



# ---------------------------------------------------------------------------
# ভাষা: বাংলা (bn) / English (en) — EN চাপলে বাংলা লেখাগুলো ইংরেজিতে বদলে যায়
# ---------------------------------------------------------------------------
LANG = "bn"
_EXACT = {"বছর": "Year", "মাস": "Month", "দিন": "Day", "আজ": "Today", "পর্যন্ত": "To",
          "তারিখ": "Date", "ডাটা": "Data"}
_TR = [
    ("ERP Login (START চাপলেই নিজে Login হবে)", "ERP Login (auto-login on START)"),
    ("Excel ডাটা", "Excel Data"),
    ("এন্ট্রি শুরু", "Start Entry"),
    ("Excel বাছুন", "Choose Excel"), ("কোন কাজ", "Task"), ("তারিখ থেকে", "From date"),
    ("এই মাস", "This month"), ("গত মাস", "Last month"), ("গতকাল", "Yesterday"),
    ("সব তারিখ", "All dates"), ("কয়টা এন্ট্রি দিবে", "Entries to run"),
    ("(খালি = সব, যেমন 4 = প্রথম ৪টি)", "(blank = all, e.g. 4 = first 4)"),
    ("ডাটা লোড করুন", "Load Data"), ("ডাটা লোড হয়নি", "Data not loaded"),
    ("টেস্ট মোড (Save চাপবে না)", "Test mode (won't Save)"),
    ("Mapping এডিট", "Edit Mapping"), ("Done-log মুছুন", "Clear Done-log"), ("Browser বন্ধ", "Close Browser"),
    ("আগে Excel ফাইল বাছুন", "Choose an Excel file first"),
    ("আগে 'Login' চাপুন", "Press 'Login' first"), ("Password দিন", "Enter Password"),
    ("এই ফাইল এডিট করুন:", "Edit this file:"),
    ("ফাইল এডিট করে Save করার পর টুল আবার চালু করুন।", "After editing and saving, restart the tool."),
    ("Login ফর্ম পাওয়া যায়নি — হয়তো আগেই login আছে।", "Login form not found — probably already logged in."),
    ("Login সম্পন্ন।", "Login done."), ("Login ত্রুটি", "Login error"),
    ("পেজ খোলা হয়েছে।", "Page opened."), ("এন্ট্রি পেজ খোলা যায়নি", "Could not open entry page"),
    ("পেজ খোলা যায়নি", "Could not open page"),
    ("টি এলিমেন্ট", "elements"), ("টি ফিল্ড পাওয়া গেছে।", "fields found."), ("ফাইল:", "File:"),
    ("এই Excel এ কোনো পরিচিত শীট নেই।", "No known sheet in this Excel."), ("আছে:", "Found:"),
    ("শীট আছে → 'কোন কাজ' =", "sheet found → Task ="), ("করা হলো", "set"),
    ("'থেকে' তারিখ 'পর্যন্ত' এর পরে হয়ে গেছে", "'From' date is after 'To' date"),
    ("এন্ট্রি সংখ্যা", "Entry count"),
    ("সংখ্যা দিন (যেমন 4) অথবা সব এন্ট্রির জন্য খালি রাখুন", "Enter a number (e.g. 4) or leave blank for all"),
    ("মোট", "Total"), ("তারিখ অনুযায়ী", "By date"), ("বাকি", "Remaining"), ("এবার দিবে", "This run"),
    ("সব 'সম্পন্ন' রেকর্ড মুছবেন? (আবার এন্ট্রি হতে পারে)", "Delete all 'done' records? (rows may be entered again)"),
    ("নিশ্চিত?", "Sure?"),
    ("টি রো ERP তে সত্যিই Save হবে। চালিয়ে যাবেন?", "rows will really be Saved in ERP. Continue?"),
    ("আগে 'ডাটা লোড করুন' চাপুন (বা এন্ট্রি দেওয়ার মতো রো নেই)", "Press 'Load Data' first (or no rows to enter)"),
    ("Stop অনুরোধ করা হয়েছে…", "Stop requested…"), ("শুরু:", "Start:"), (" রো |", " rows |"),
    ("বন্ধ করা হয়েছে।", "Stopped."),
    ("Browser বন্ধ হয়ে গেছে — রান থামানো হলো। আবার Login করে শুরু করুন।",
     "Browser closed — run stopped. Login again and restart."),
    ("সম্পন্ন", "done"), ("→ পরের রো তে যাচ্ছি", "→ next row"), ("ব্যর্থ তালিকা নেই (সব সফল)", "No failed list (all OK)"), ("ব্যর্থ তালিকা", "Failed list"),
    ("শেষ। সফল:", "Done. Success:"), ("ব্যর্থ:", "failed:"), ("ব্যর্থ", "failed"), (" টি)", " rows)"),
    ("CSV সেভ হয়নি", "CSV not saved"),
    ("খোলা আছে, বন্ধ করে আবার চালান", "is open — close it and run again"),
    ("এই Sheet এর 'steps' সেট করা নেই (erp_config.json দেখুন)", "'steps' not set for this sheet (check erp_config.json)"),
    ("পরের ধাপ সেট করা নেই — LIVE এ Save সম্ভব নয়", "Next step not set — can't Save in LIVE"),
    ("এর প্রিফিক্স prefix_map এ নেই", "prefix not in prefix_map"), ("ফাঁকা", "is empty"),
    ("ঘর পাওয়া যায়নি — ফিল্টার ছাড়াই PO খোঁজা হচ্ছে", "box not found — searching PO without filter"),
    ("অজানা action", "Unknown action"),
    ("'save' ধাপ নেই — এন্ট্রি Save হয়নি", "No 'save' step — entry not saved"),
    ("ডিফেক্ট ঘর (txtDefectQnty_) পাওয়া যায়নি", "Defect box (txtDefectQnty_) not found"),
    ("Reject পপআপের এন্ট্রি বক্স পাওয়া যায়নি (ডাবল ক্লিকে পপআপ খোলেনি?)",
     "Reject popup entry box not found (popup did not open?)"),
    ("Excel এ রিজেক্ট পরিমাণ পাওয়া যায়নি", "Reject qty not found in Excel"),
    ("সার্চ রেজাল্টে এই PO পাওয়া যায়নি", "PO not found in search results"),
    ("ডিফেক্ট মেলেনি:", "Defect not matched:"), ("ERP ডিফেক্ট তালিকায় মেলেনি:", "Not in ERP defect list:"),
    ("বাদ দেওয়া হলো (বাকিগুলো বসানো হয়েছে)", "skipped (rest were filled)"),
    ("কলাম নেই", "column missing"), ("Excel এ", "Excel:"),
    ("টি রো করা হয়নি (ব্রাউজার সমস্যা)", "rows not processed (browser problem)"),
    ("বাটনে দেখুন", "button to view"), ("ব্রাউজার (একসাথে)", "Browsers (parallel)"),
]
_TR.extend([("✅ Excel যাচাই", "✅ Check Excel"), ("📁 ফোল্ডার", "📁 Folder"),
            ("আবার করার মতো ব্যর্থ রো নেই", "No failed rows to retry"),
            ("ব্যর্থ রো গুলো অন্য Excel ফাইলের — আগের ফাইলটি বাছুন",
             "Failed rows belong to a different Excel file — select that file"),
            ("যাচাই করার মতো রো নেই", "No rows to check"),
            ("আবার করার মতো রো নেই (সব সম্পন্ন?)", "No rows left to retry (all done?)")])
_TR.sort(key=lambda x: -len(x[0]))


_EXACT.update({"Browser বন্ধ করা হয়েছে।": "Browser closed.", "Sewing Company বাছুন": "Select a Sewing Company", "সঠিক ERP URL দিন (যেমন http://10.70.20.23/erp/)": "Enter a valid ERP URL (e.g. http://10.70.20.23/erp/)", "তারিখ": "Date", "▤ কাজের বিবরণ এখানে দেখা যাবে": "▤ Activity will appear here", "মোট": "Total", "সফল": "Success", "ব্যর্থ": "Failed", "বাকি": "Left", "মনে রাখো": "Remember", "পাসওয়ার্ড সেভ করা যায়নি": "Password not saved", "🙈 ব্রাউজার হাইড": "🙈 Hide browser", "👀 ডাটা প্রিভিউ": "👀 Data preview", "📊 হিস্টরি": "📊 History", "হিস্টরি": "History",
               "এখনো কোনো সম্পন্ন এন্ট্রি নেই": "No completed entries yet"})


def T(text):
    """বর্তমান ভাষা EN হলে বাংলা অংশ ইংরেজিতে বদলে দেয়"""
    if LANG != "en":
        return text
    if text in _EXACT:
        return _EXACT[text]
    for bn, en in _TR:
        if bn in text:
            text = text.replace(bn, en)
    return text


AUTO = {"on": False, "log": None, "notes": []}     # অটো রান চলার সময় on = পপআপ বন্ধ, লগে লেখা


def _auto_note(kind, title, msg):
    """অটো রানে পপআপ দেখানো হয় না (নইলে রাতের/ব্যাকগ্রাউন্ড রান আটকে যায়) — লগে লেখে ও নোট রাখে"""
    if not AUTO["on"]:
        return False
    AUTO["notes"].append((kind, str(title), str(msg)))
    first = str(msg).splitlines()[0] if str(msg) else str(title)
    if AUTO["log"]:
        AUTO["log"]("⚠ " + first)
    return True


class _MB:
    @staticmethod
    def showinfo(t, m):
        if _auto_note("showinfo", t, m):
            return None
        return messagebox.showinfo(T(t), T(m))

    @staticmethod
    def showwarning(t, m):
        if _auto_note("showwarning", t, m):
            return None
        return messagebox.showwarning(T(t), T(m))

    @staticmethod
    def showerror(t, m):
        if _auto_note("showerror", t, m):
            return None
        return messagebox.showerror(T(t), T(m))

    @staticmethod
    def askyesno(t, m):
        if AUTO["on"]:                # অটো রান = আগেই নিশ্চিত করা, তাই 'হ্যাঁ'
            AUTO["notes"].append(("askyesno", str(t), str(m)))
            return True
        return messagebox.askyesno(T(t), T(m))


def L(bn, en):
    return en if LANG == "en" else bn


# ফেইল রিপোর্ট: সমস্যার ধরন + সহজ ভাষায় 'কী করবেন'
_CATS = [
    ("po", r"PO পাওয়া যায়নি|NoSuchElement|সার্চ রেজাল্টে", "#F3DEDE",
     ("PO পাওয়া যায়নি", "PO not found"),
     ("ERP-তে ওই তারিখ/লাইনে PO আছে কিনা দেখুন; Excel-এর PO ও DATE মিলিয়ে নিন।",
      "Check the PO exists in ERP for that date/line; verify PO and DATE in Excel.")),
    ("popup", r"পপআপ|বক্স|ডিফেক্ট ঘর", "#F5EBD3",
     ("পপআপ/ঘর খোলেনি", "Popup / box missing"),
     ("এই বান্ডেলে Reject/Alter ঘর আছে কিনা দেখুন; হাতে এন্ট্রি দিন।",
      "Check the bundle has a Reject/Alter box; enter it manually.")),
    ("defect", r"^ডিফেক্ট মেলেনি", "#DCE6F2",
     ("ডিফেক্ট নাম মেলেনি", "Defect name not matched"),
     ("ERP তালিকায় নামটি নেই — হাতে বসান বা erp_config.json এ defect_alias দিন।",
      "Name not in ERP list — enter manually or add defect_alias in erp_config.json.")),
    ("excel", r"ফাঁকা|কলাম নেই|প্রিফিক্স|রিজেক্ট পরিমাণ", "#E6E1F0",
     ("Excel ডাটা সমস্যা", "Excel data problem"),
     ("Excel-এর ওই রো/কলামের মান ঠিক করে আবার চালান।", "Fix that Excel row/column value and run again.")),
    ("save", r"ERP alert", "#F3DCE2",
     ("ERP বার্তা", "ERP message"),
     ("ERP-র বার্তা পড়ুন (Already/Exceed ইত্যাদি) ও হাতে মিলিয়ে দেখুন।",
      "Read the ERP message (Already/Exceed etc.) and verify manually.")),
    ("browser", r"Browser|invalid session|imeout|window", "#E5E7EB",
     ("Browser/নেটওয়ার্ক", "Browser / network"),
     ("ব্রাউজার ধীর বা বন্ধ ছিল — আবার চালান।", "Browser was slow or closed — run again.")),
]
_OTHER = ("other", "#EEF0F2", ("অন্যান্য", "Other"),
          ("'কী হয়েছে' দেখে আবার চেষ্টা করুন।", "See 'What happened' and retry."))


def classify(err):
    """Error লেখা দেখে (key, ধরন, করণীয়) — বর্তমান ভাষায়"""
    i = 0 if LANG != "en" else 1
    for key, rx, _col, name, tip in _CATS:
        if re.search(rx, err):
            return key, name[i], tip[i]
    return _OTHER[0], _OTHER[2][i], _OTHER[3][i]


def clean_err(e):
    """Selenium এর লম্বা/টেকনিক্যাল লেখা ছেঁটে সহজ করে"""
    t = str(e).splitlines()[0] if str(e) else ""
    t = re.sub(r"^Message:\s*", "", t)
    t = t.split("; For documentation")[0].split("(Session info")[0].strip()
    return t[:160] or "unknown"


def type_color(name):
    for _k, _rx, col, nm, _tip in _CATS:
        if name in nm:
            return col
    return _OTHER[1]


def rget(row, *names):
    """রো থেকে প্রথম যে কলাম আছে তার মান (তারিখ হলে dd-mm-yyyy)"""
    for n in names:
        if n in row.index:
            v = row[n]
            if isinstance(v, pd.Timestamp):
                return v.strftime("%d-%m-%Y")
            return fmt_val(v)
    return ""


COL_ALIAS = {"LINE NO": ["LINE"], "LINE": ["LINE NO"], "JOB NO.": ["JOB", "JOB NO"],
             "JOB": ["JOB NO.", "JOB NO"], "PO NO": ["PO", "PO NO."]}


# ---------------------------------------------------------------------------
# ফেইল রিপোর্ট: রঙ/আইকন
# ---------------------------------------------------------------------------
_STRONG = {"po": "#B45454", "popup": "#B58A2A", "defect": "#4A6FA5", "excel": "#7A6AA8",
           "save": "#B05A6A", "browser": "#6B7280", "other": "#9CA3AF"}
_ICON = {"po": "🔍", "popup": "🪟", "defect": "🏷️", "excel": "📊", "save": "⚠️",
         "browser": "🌐", "other": "❓"}


def type_key(name):
    """সমস্যার ধরনের নাম (বাংলা/ইংরেজি) থেকে key"""
    for k, _rx, _c, nm, _t in _CATS:
        if name in nm:
            return k
    return "other"


def _lens(cx, cy, ang, r0, ln, wd, n=6):
    """আল্পনার পাপড়ি (দুই মাথা সরু) — polygon এর বিন্দু"""
    ca, sa = math.cos(ang), math.sin(ang)
    left, right = [], []
    for i in range(n + 1):
        t = i / n
        d = r0 + ln * t
        w = wd * math.sin(math.pi * t)
        x, y = cx + d * ca, cy + d * sa
        left.append((x - w * sa, y + w * ca))
        right.append((x + w * sa, y - w * ca))
    return [c for p in left + right[::-1] for c in p]


def _rosette(cv, cx, cy, s, col):
    """পদ্ম-আল্পনা: ৮ পাপড়ি + ভেতরের ছোট পাপড়ি + বৃত্ত + বিন্দুর বলয়"""
    for k in range(8):
        cv.create_polygon(_lens(cx, cy, k * math.pi / 4, 0.30 * s, 0.62 * s, 0.14 * s),
                          outline=col, fill="", smooth=True, tags="alp")
        cv.create_polygon(_lens(cx, cy, k * math.pi / 4 + math.pi / 8, 0.30 * s, 0.30 * s, 0.07 * s, 4),
                          outline=col, fill="", smooth=True, tags="alp")
    r = 0.22 * s
    cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, tags="alp")
    r = 0.07 * s
    cv.create_oval(cx - r, cy - r, cx + r, cy + r, outline=col, fill=col, tags="alp")
    for k in range(16):
        a = k * math.pi / 8
        x, y = cx + 0.82 * s * math.cos(a), cy + 0.82 * s * math.sin(a)
        cv.create_oval(x - 1.3, y - 1.3, x + 1.3, y + 1.3, outline=col, fill=col, tags="alp")


def _flower4(cv, cx, cy, s, col):
    for k in range(4):
        cv.create_polygon(_lens(cx, cy, k * math.pi / 2 + math.pi / 4, 0.25 * s, 0.75 * s, 0.22 * s, 5),
                          outline=col, fill="", smooth=True, tags="alp")
    cv.create_oval(cx - 1.5, cy - 1.5, cx + 1.5, cy + 1.5, outline=col, fill=col, tags="alp")


class AlponaBand(tk.Canvas):
    """আল্পনার পাড় (border): ছোট পদ্ম + হীরা + বিন্দু সারি ধরে বসে"""
    def __init__(self, master, bg, col, h=22):
        super().__init__(master, height=h, bg=bg, highlightthickness=0)
        self.col, self.h, self._id = col, h, None
        self.bind("<Configure>", self._sched)

    def _sched(self, _e=None):
        if self._id:
            self.after_cancel(self._id)
        self._id = self.after(120, self._draw)

    def _draw(self):
        self._id = None
        self.delete("all")
        w, h, col = self.winfo_width(), self.h, self.col
        cy, step = h / 2, 34
        self.create_line(0, 2, w, 2, fill=col)
        self.create_line(0, h - 2, w, h - 2, fill=col)
        x = step / 2
        while x < w + step:
            for k in range(6):
                self.create_polygon(_lens(x, cy, k * math.pi / 3, 2, 7, 2.6, 5), outline=col, fill="",
                                    smooth=True)
            self.create_oval(x - 1.5, cy - 1.5, x + 1.5, cy + 1.5, outline=col, fill=col)
            mx = x + step / 2
            self.create_polygon(mx, cy - 4, mx + 4, cy, mx, cy + 4, mx - 4, cy, outline=col, fill="")
            for dx in (-9, 9):
                self.create_oval(mx + dx - 1, cy - 1, mx + dx + 1, cy + 1, outline=col, fill=col)
            x += step


def _shade(color, step):
    """রং হালকা (+) বা গাঢ় (-) করা"""
    return "#%02x%02x%02x" % tuple(min(255, max(0, int(color[i:i + 2], 16) + step)) for i in (1, 3, 5))


def make_icon(root, size=32):
    """টাইটেল বার ও টাস্কবারের আইকন: সোনালি রিং, নীল গোল, তিনটা চার্ট-দণ্ড"""
    img = tk.PhotoImage(master=root, width=size, height=size)
    c = (size - 1) / 2
    bars = ((8, 12, 17), (14, 18, 12), (20, 24, 7))          # (বাম, ডান, উপর)
    for y in range(size):
        for x in range(size):
            r = math.hypot(x - c, y - c)
            if r > c + 0.3:
                continue                                      # বাইরের অংশ স্বচ্ছ
            color = "#E3C275" if r > c - 2.5 else "#1E3A5F"
            if any(a <= x < b and top <= y < 24 for a, b, top in bars):
                color = "#FFFFFF"
            img.put(color, (x, y))
    return img


def style_titlebar(win):
    """Windows 11 এ টাইটেল বারের রং; পুরনো Windows এ কিছু বদলায় না"""
    try:
        import ctypes
        from ctypes import wintypes
        user32 = ctypes.windll.user32
        user32.GetParent.argtypes, user32.GetParent.restype = [wintypes.HWND], wintypes.HWND
        win.update_idletasks()
        hwnd = user32.GetParent(win.winfo_id())
        setattr_ = ctypes.windll.dwmapi.DwmSetWindowAttribute
        setattr_.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
        # 35 = বারের রং, 36 = লেখার রং, 34 = বর্ডার; রং 0x00BBGGRR ক্রমে
        for attr, value in ((35, 0x005F3A1E), (36, 0x00FFFFFF), (34, 0x0075C2E3)):
            v = wintypes.DWORD(value)
            setattr_(hwnd, attr, ctypes.byref(v), ctypes.sizeof(v))
    except (AttributeError, OSError, ImportError):
        pass


class RoundButton(tk.Canvas):
    """হালকা গোল কোনা + থ্রিডি বাটন: নিচে ছায়া, চাপলে দেবে যায়"""
    DEPTH, RADIUS = 3, 7

    def __init__(self, master, text, command, bg, fg="white", font=("Nirmala UI", 9, "bold"), padx=9, pady=3):
        try:
            around = master.cget("bg")
        except tk.TclError:          # ttk.Frame (সাদা কার্ড)
            around = "white"
        super().__init__(master, bg=around, highlightthickness=0, bd=0, cursor="hand2", takefocus=1)
        self._text, self._cmd, self._face, self._fg, self._font = text, command, bg, fg, font
        self._padx, self._pady = padx, pady
        self._hover = self._down = self._focus = False
        self.bind("<Configure>", lambda e: self._draw())
        self.bind("<Enter>", lambda e: self._state(_hover=True))
        self.bind("<Leave>", lambda e: self._state(_hover=False, _down=False))
        self.bind("<FocusIn>", lambda e: self._state(_focus=True))
        self.bind("<FocusOut>", lambda e: self._state(_focus=False))
        self.bind("<ButtonPress-1>", lambda e: self._state(_down=True))
        self.bind("<ButtonRelease-1>", self._release)
        self.bind("<space>", lambda e: self._cmd())
        self._resize()

    def _state(self, **kw):
        self.__dict__.update(kw)
        self._draw()

    def _release(self, _e):
        if self._down:               # বাটনের বাইরে ছাড়লে কিছু হবে না
            self._state(_down=False)
            self._cmd()

    def _resize(self):
        f = tkfont.Font(root=self, font=self._font)
        super().configure(width=f.measure(self._text) + 2 * self._padx + 8,
                          height=f.metrics("linespace") + 2 * self._pady + self.DEPTH + 2)
        self._draw()

    def _round(self, x1, y1, x2, y2, color, outline=""):
        r = self.RADIUS
        pts = (x1 + r, y1, x1 + r, y1, x2 - r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y1 + r,
               x2, y2 - r, x2, y2 - r, x2, y2, x2 - r, y2, x2 - r, y2, x1 + r, y2, x1 + r, y2,
               x1, y2, x1, y2 - r, x1, y2 - r, x1, y1 + r, x1, y1 + r, x1, y1)
        self.create_polygon(pts, smooth=True, fill=color, outline=outline)

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 10:                   # এখনো পর্দায় বসেনি
            w, h = int(self["width"]), int(self["height"])
        d = self.DEPTH
        sink = d - 1 if self._down else 0
        face = _shade(self._face, -14) if self._hover else self._face
        self._round(1, d, w - 1, h - 1, _shade(self._face, -55))                       # ছায়া
        self._round(1, sink, w - 1, h - 1 - d + sink, face,
                    outline="#1D6FB8" if self._focus else _shade(self._face, -30))
        self.create_line(self.RADIUS + 1, sink + 2, w - self.RADIUS - 1, sink + 2,     # উপরের চকচকে রেখা
                         fill=_shade(face, 45))
        self.create_text(w / 2, (h - 1 - d) / 2 + sink + 1, text=self._text, fill=self._fg, font=self._font)

    def configure(self, cnf=None, **kw):
        kw.update(cnf or {})
        own = {k: kw.pop(k) for k in ("text", "font", "bg", "fg") if k in kw}
        if kw:
            super().configure(**kw)
        if own:
            self._text = own.get("text", self._text)
            self._font = own.get("font", self._font)
            self._face = own.get("bg", self._face)
            self._fg = own.get("fg", self._fg)
            self._resize()

    config = configure

    def cget(self, key):
        if key == "text":            # ভাষা বদলানোর কোড লেখাটা পড়ে
            return self._text
        return super().cget(key)


class Switch(tk.Canvas):
    """চেকবক্সের বদলে আধুনিক অন-অফ সুইচ"""
    FONT = ("Nirmala UI", 9)

    def __init__(self, master, text, variable, command=None, on_color="#2E7D5B"):
        super().__init__(master, bg="white", highlightthickness=0, bd=0, cursor="hand2", takefocus=1, height=22)
        self._text, self.var, self._cmd, self._on = text, variable, command, on_color
        self._focus = False
        self.bind("<Button-1>", self._toggle)
        self.bind("<space>", self._toggle)
        self.bind("<FocusIn>", lambda e: self._set_focus(True))
        self.bind("<FocusOut>", lambda e: self._set_focus(False))
        variable.trace_add("write", lambda *_: self._draw())
        self._draw()

    def _set_focus(self, on):
        self._focus = on
        self._draw()

    def _toggle(self, _e=None):
        self.var.set(not self.var.get())
        if self._cmd:
            self._cmd()

    def _draw(self):
        self.delete("all")
        on = bool(self.var.get())
        track = self._on if on else "#C3CCD8"
        if self._focus:
            self.create_line(10, 11, 28, 11, width=20, capstyle="round", fill="#1D6FB8")
        self.create_line(10, 11, 28, 11, width=16, capstyle="round", fill=track)
        x = 28 if on else 10
        self.create_oval(x - 6, 5, x + 6, 17, fill="white", outline="white")
        self.create_text(44, 11, text=self._text, anchor="w", fill=UI["text"], font=self.FONT)
        super().configure(width=56 + tkfont.Font(root=self, font=self.FONT).measure(self._text))

    def configure(self, cnf=None, **kw):
        kw.update(cnf or {})
        text = kw.pop("text", None)
        if kw:
            super().configure(**kw)
        if text is not None:
            self._text = text
            self._draw()

    config = configure

    def cget(self, key):
        if key == "text":
            return self._text
        return super().cget(key)


class RangePicker(ttk.Frame):
    """একটাই ঘরে তারিখের রেঞ্জ: রেডিমেড বাছাই, এক মাসের ক্যালেন্ডার, বাকি এন্ট্রির সংখ্যা"""
    PICK, BETWEEN, DATA, PLAIN = "#1D6FB8", "#D6E8FA", "#E5F3EC", "#FFFFFF"

    def __init__(self, master, on_change=None, counts=None, unit=None):
        super().__init__(master)
        self.on_change, self.counts = on_change, counts or (lambda: {})
        self.unit = unit or (lambda: L("বাকি এন্ট্রি", "pending"))
        self.d1 = self.d2 = dt.date.today()
        self._pop = self._first = None
        self.btn = RoundButton(self, self._label(), self.open, "#EAF1FA", fg=UI["navy"], padx=10)
        self.btn.pack()

    def _label(self):
        if self.d1 == self.d2:
            return f"📅 {self.d1:%d %b %Y}  ▾"
        return f"📅 {self.d1:%d %b %Y}  →  {self.d2:%d %b %Y}  ▾"

    def get(self):
        return self.d1, self.d2

    def set(self, d1, d2):
        self.d1, self.d2 = min(d1, d2), max(d1, d2)
        self.btn.config(text=self._label())
        if self.on_change:
            self.on_change()

    # ---------- পপআপ ----------
    def open(self):
        if self._pop and self._pop.winfo_exists():
            self.close()
            return
        self._first = None
        self._data = self.counts()
        self._view = self.d2.replace(day=1)          # যে মাস দেখানো হচ্ছে
        pop = self._pop = tk.Toplevel(self)
        pop.withdraw()
        pop.overrideredirect(True)
        pop.configure(bg=UI["navy"])
        self._body = tk.Frame(pop, bg=self.PLAIN)
        self._body.pack(padx=1, pady=1)
        self._fill()
        pop.update_idletasks()
        w, h = pop.winfo_reqwidth(), pop.winfo_reqheight()
        x = min(self.winfo_rootx(), self.winfo_screenwidth() - w - 8)
        y = self.winfo_rooty() + self.winfo_height() + 2
        if y + h > self.winfo_screenheight() - 40:
            y = max(self.winfo_rooty() - h - 2, 0)
        pop.geometry(f"+{max(x, 0)}+{y}")
        pop.deiconify()
        pop.attributes("-topmost", True)
        pop.bind("<Escape>", lambda e: self.close())
        pop.bind("<ButtonPress-1>", self._outside)
        pop.bind("<MouseWheel>", lambda e: self._move(-1 if e.delta > 0 else 1))
        pop.wait_visibility()
        pop.grab_set()
        pop.focus_force()

    def close(self):
        if self._pop and self._pop.winfo_exists():
            self._pop.grab_release()
            self._pop.destroy()
        self._pop = self._first = None

    def _outside(self, e):
        p = self._pop
        if p and not (0 <= e.x_root - p.winfo_rootx() < p.winfo_width()
                      and 0 <= e.y_root - p.winfo_rooty() < p.winfo_height()):
            self.close()

    def _move(self, months):
        n = self._view.year * 12 + self._view.month - 1 + months
        if 2000 * 12 < n < 2100 * 12:
            self._view = dt.date(n // 12, n % 12 + 1, 1)
            self._fill()

    def _apply(self, d1, d2):
        self.close()
        self.set(d1, d2)

    def _pick(self, d):
        """প্রথম ক্লিক = শুরু, দ্বিতীয় ক্লিক = শেষ (একই দিনে দুইবার = শুধু ওই দিন)"""
        if self._first is None:
            self._first = d
            self._paint(d)
        else:
            self._apply(self._first, d)

    def _presets(self):
        t = dt.date.today()
        last = t.replace(day=1) - dt.timedelta(days=1)
        end = t.replace(day=calendar.monthrange(t.year, t.month)[1])
        y = t - dt.timedelta(days=1)
        return ((L("আজ", "Today"), t, t), (L("গতকাল", "Yesterday"), y, y),
                (L("শেষ ৭ দিন", "Last 7 days"), t - dt.timedelta(days=6), t),
                (L("এই মাস", "This month"), t.replace(day=1), end),
                (L("গত মাস", "Last month"), last.replace(day=1), last))

    def _label_btn(self, parent, text, cmd, bg, fg, **kw):
        c = tk.Label(parent, text=text, bg=bg, fg=fg, cursor="hand2", font=("Nirmala UI", 9, "bold"), **kw)
        c.bind("<Button-1>", lambda e: cmd())
        return c

    def _fill(self):
        body = self._body
        for ch in body.winfo_children():
            ch.destroy()
        self._cells = {}
        side = tk.Frame(body, bg=UI["soft"])
        side.grid(row=0, column=0, rowspan=2, sticky="ns")
        for text, a, b in self._presets():
            on = (a, b) == (self.d1, self.d2)
            self._label_btn(side, text, lambda a=a, b=b: self._apply(a, b), self.PICK if on else UI["soft"],
                            "white" if on else UI["navy"], anchor="w", padx=12, pady=5, width=11).pack(fill="x")
        self._month(body, self._view)
        self._info = tk.Label(body, bg=self.PLAIN, fg=UI["slate"], font=("Nirmala UI", 9, "bold"), pady=5)
        self._info.grid(row=1, column=1, sticky="ew")
        self._paint(None)

    def _month(self, body, month):
        box = tk.Frame(body, bg=self.PLAIN)
        box.grid(row=0, column=1, sticky="n", padx=8, pady=(6, 0))
        for text, step, at in (("‹", -1, 0), ("›", 1, 6)):
            self._label_btn(box, text, lambda n=step: self._move(n), UI["soft"], UI["navy"],
                            width=3).grid(row=0, column=at, pady=(0, 4))
        tk.Label(box, text=f"{month:%B %Y}", bg=self.PLAIN, fg=UI["navy"],
                 font=("Segoe UI", 10, "bold")).grid(row=0, column=1, columnspan=5)
        names = (("শনি", "Sa"), ("রবি", "Su"), ("সোম", "Mo"), ("মঙ্গল", "Tu"), ("বুধ", "We"),
                 ("বৃহ", "Th"), ("শুক্র", "Fr"))
        for c, (bn, en) in enumerate(names):
            tk.Label(box, text=L(bn, en), bg=self.PLAIN, fg=UI["red"] if c == 6 else UI["slate"],
                     font=("Nirmala UI", 8)).grid(row=1, column=c)
        for r_, week in enumerate(calendar.Calendar(firstweekday=5).monthdatescalendar(month.year, month.month), 2):
            for c, d in enumerate(week):
                if d.month != month.month:
                    continue
                n = self._data.get(d, 0)
                cell = tk.Label(box, text=f"{d.day}\n{n or ' '}", width=5, cursor="hand2", font=("Segoe UI", 9),
                                highlightthickness=2)
                cell.grid(row=r_, column=c)
                cell.bind("<Button-1>", lambda e, d=d: self._pick(d))
                cell.bind("<Enter>", lambda e, d=d: self._paint(d))
                self._cells[d] = cell

    def _paint(self, hover):
        """রং বসানো: বাছা রেঞ্জ বা শুরু থেকে মাউস পর্যন্ত"""
        if self._first:
            a, b = sorted((self._first, hover or self._first))
        else:
            a, b = self.d1, self.d2
        today = dt.date.today()
        for d, cell in self._cells.items():
            if d in (a, b):
                bg, fg = self.PICK, "white"
            elif a < d < b:
                bg, fg = self.BETWEEN, UI["navy"]
            else:
                bg = self.DATA if self._data.get(d) else self.PLAIN
                fg = UI["red"] if d.weekday() == 4 else UI["text"]
            edge = "#F77F00" if d == today else ("#1E3A5F" if d == hover else bg)
            cell.config(bg=bg, fg=fg, highlightbackground=edge)
        total = sum(n for d, n in self._data.items() if a <= d <= b)
        hint = L("\nএবার শেষ তারিখে ক্লিক করুন", "\nNow click the end date") if self._first else ""
        if not self._first:
            hint = "\n "                          # উচ্চতা একই থাকে, ক্যালেন্ডার লাফায় না
        self._info.config(text=f"{a:%d %b} → {b:%d %b}  •  " + self.unit() + f": {total}{hint}")


# ---------------------------------------------------------------------------
# Google Sheet Update (Excel VBA) + অটো শিডিউল — সাহায্যকারী ফাংশন
# ---------------------------------------------------------------------------
AUTO_STATE_FILE = os.path.join(DATA_DIR, "auto_state.json")     # আজকের অটো রান হয়েছে কিনা
AUTO_LOCK_FILE = os.path.join(DATA_DIR, "auto_run.lock")        # একসাথে দুটো অটো রান আটকায়
AUTO_LOG_DIR = os.path.join(DATA_DIR, "auto_logs")              # প্রতিদিনের অটো রানের লগ
TASK_NAME = "DHU_Auto_Update"                                   # Windows Task Scheduler এর নাম
GS_MACRO = "UpdateFromGoogleSheetAuto"                          # VBA এর পপআপ-বিহীন এন্ট্রি পয়েন্ট
WEEK_BN = ["সোম", "মঙ্গল", "বুধ", "বৃহ", "শুক্র", "শনি", "রবি"]    # Python weekday(): সোম = 0
WEEK_EN = ["MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN"]

DEFAULT_AUTO = {
    "enabled": False,
    "time": "09:00",
    "days": [0, 1, 2, 3, 4, 5, 6],
    "dhu_xlsx": "",                 # SEWING DEFECTS DETAILS শীটের workbook
    "reject_xlsx": "",              # REJECTION DETAILS N শীটের workbook
    "steps": {"gs_dhu": True, "gs_reject": True, "dhu": True, "sewing_reject": True, "finishing_reject": True},
    "sync_days": 3,                 # Google Sheet থেকে শেষ কত দিনের ডাটা Excel এ আপডেট
    "erp_days": 1,                  # ERP তে শেষ কত দিনের এন্ট্রি
    "include_today": False,         # আজকের (অসম্পূর্ণ) তারিখও ধরবে কিনা
    "dry": False,                   # টেস্ট মোড: ERP তে Save হবে না
    "hide": True,                   # Chrome পর্দায় দেখাবে না
    "retry_failed": True,           # ব্যর্থ রো একবার নিজে আবার চেষ্টা
    "catchup_hours": 6,             # সময় পেরিয়ে গেলে (PC বন্ধ ছিল) কত ঘণ্টা পর্যন্ত নিজে ধরবে
    "max_attempts": 3,              # একদিনে সর্বোচ্চ কয়বার চেষ্টা (সমস্যা হলে)
    "retry_gap_min": 30,            # চেষ্টার মাঝে বিরতি
    "excel_timeout_min": 20,        # Excel macro এর সর্বোচ্চ সময়; আটকে গেলে Excel বন্ধ করে দেয়
}

# (key, নাম, ধরন, ERP প্রোফাইল, কোন workbook)
PIPE_STAGES = [
    ("gs_dhu", "Google Sheet → DHU Excel", "gs", None, "dhu_xlsx"),
    ("gs_reject", "Google Sheet → Rejection Excel", "gs", None, "reject_xlsx"),
    ("dhu", "ERP: Sewing DHU", "erp", "Sewing DHU", "dhu_xlsx"),
    ("sewing_reject", "ERP: Sewing Reject", "erp", "Sewing Reject Entry", "reject_xlsx"),
    ("finishing_reject", "ERP: Finishing Reject", "erp", "Finishing Reject", "reject_xlsx"),
]


def auto_settings(cfg):
    a = json.loads(json.dumps(DEFAULT_AUTO))
    for k, v in (cfg.get("auto") or {}).items():
        if k == "steps" and isinstance(v, dict):
            a["steps"].update(v)
        else:
            a[k] = v
    return a


def load_state():
    try:
        with open(AUTO_STATE_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_state(st):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        tmp = AUTO_STATE_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, indent=1)
        os.replace(tmp, AUTO_STATE_FILE)
    except OSError:
        pass


def lock_held(max_age_h=6):
    """lock ফাইল আছে ও ৬ ঘণ্টার বেশি পুরনো নয় = আরেকটা অটো রান চলছে"""
    try:
        return time.time() - os.path.getmtime(AUTO_LOCK_FILE) < max_age_h * 3600
    except OSError:
        return False


def acquire_lock():
    os.makedirs(DATA_DIR, exist_ok=True)
    for _ in range(2):
        try:
            fd = os.open(AUTO_LOCK_FILE, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            with os.fdopen(fd, "w") as f:
                f.write(f"{os.getpid()} {dt.datetime.now().isoformat(timespec='seconds')}")
            return True
        except FileExistsError:
            if lock_held():
                return False
            try:
                os.remove(AUTO_LOCK_FILE)          # পুরনো (মরা) lock
            except OSError:
                return False
        except OSError:
            return False
    return False


def touch_lock():
    try:
        os.utime(AUTO_LOCK_FILE, None)
    except OSError:
        pass


def release_lock():
    try:
        os.remove(AUTO_LOCK_FILE)
    except OSError:
        pass


def keep_awake(on):
    """অটো রান চলার সময় Windows কে Sleep এ যেতে দেয় না (একই থ্রেড থেকে চালু/বন্ধ করতে হয়)"""
    try:
        import ctypes
        ctypes.windll.kernel32.SetThreadExecutionState(0x80000000 | (0x00000001 if on else 0))
    except Exception:
        pass


def xl_serial(d):
    return (d - dt.date(1899, 12, 30)).days


def file_locked(path):
    """Excel এ খোলা থাকলে Windows এ লেখার জন্য খোলা যায় না"""
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True
    except OSError:
        return False


# ---------- VBA প্যাচ: Auto (পপআপ-বিহীন) এন্ট্রি পয়েন্ট বসানোর লেখা-বদল ----------
# (VBA তে InputBox/MsgBox থাকায় অটো রানে আটকে যায়; তাই UpdateFromGoogleSheetAuto যোগ করা হয়,
#  আগের UpdateFromGoogleSheet (Alt+F8) আগের মতোই কাজ করে)
AUTO_MARK = "UpdateFromGoogleSheetAuto"

_HELPER = '''
' ---- Auto mode (used by the ERP tool: no InputBox / MsgBox) -------------------
Private mAuto As Boolean
Private mAutoFrom As Double
Private mAutoTo As Double
Private mAutoResult As String
'''

_AUTO_FUNC = '''
'------------------------------------------------------------------------------
'  Unattended entry point (called from the ERP tool through Excel COM).
'  fromDate / toDate = Excel date serials.  fromDate = 0 and toDate = 0  ->  ALL.
'  Returns "OK: ..." or "ERROR: ..." (no dialog boxes are shown).
'------------------------------------------------------------------------------
Public Function UpdateFromGoogleSheetAuto(ByVal fromDate As Double, ByVal toDate As Double) As String
    On Error GoTo EH
    mAuto = True
    mAutoFrom = fromDate
    mAutoTo = toDate
    mAutoResult = ""
    UpdateFromGoogleSheet
    If Len(mAutoResult) = 0 Then mAutoResult = "ERROR: cancelled"
    UpdateFromGoogleSheetAuto = mAutoResult
    mAuto = False
    Exit Function
EH:
    UpdateFromGoogleSheetAuto = "ERROR: " & Err.Description
    mAuto = False
End Function

'''

_ASK_SKIP = '''    If mAuto Then                                  ' unattended run: no InputBox
        fromDate = mAutoFrom
        If mAutoTo > 0 Then toDate = mAutoTo Else toDate = 2958465
        GsAskRange = True
        Exit Function
    End If
'''

_MSG_OLD = re.compile(
    r"(?P<i>[ \t]*)If Len\(errMsg\) > 0 Then\s*\n"
    r"[ \t]*MsgBox errMsg, vbCritical, \"Update from Google Sheet\"\s*\n"
    r"[ \t]*ElseIf Len\(doneMsg\) > 0 Then\s*\n"
    r"[ \t]*MsgBox doneMsg, vbInformation, \"Update from Google Sheet\"\s*\n"
    r"[ \t]*End If")

_MSG_NEW = '''    If Len(errMsg) > 0 Then
        If mAuto Then
            mAutoResult = "ERROR: " & errMsg
        Else
            MsgBox errMsg, vbCritical, "Update from Google Sheet"
        End If
    ElseIf Len(doneMsg) > 0 Then
        If mAuto Then
            mAutoResult = "OK: " & Replace(doneMsg, vbCrLf, " | ")
        Else
            MsgBox doneMsg, vbInformation, "Update from Google Sheet"
        End If
    End If'''


def has_google_update(code):
    return bool(re.search(r"Public\s+Sub\s+UpdateFromGoogleSheet\s*\(", code))


def patch_vba_source(code):
    """(নতুন_কোড, বদলেছে_কি, বার্তা) — আগেই প্যাচ করা থাকলে কিছু বদলায় না"""
    code = re.sub(r"\r\n?", "\n", code)
    if AUTO_MARK in code:
        return code, False, "আগেই প্যাচ করা আছে"
    if not has_google_update(code):
        return code, False, "UpdateFromGoogleSheet পাওয়া যায়নি"
    # 1) মডিউল-লেভেল ভ্যারিয়েবল (Option Explicit এর ঠিক পরে)
    m = re.search(r"^Option Explicit[ \t]*\n", code, re.M)
    if not m:
        return code, False, "Option Explicit পাওয়া যায়নি"
    code = code[:m.end()] + _HELPER + code[m.end():]
    # 2) Auto ফাংশন, UpdateFromGoogleSheet এর আগে
    m = re.search(r"^Public\s+Sub\s+UpdateFromGoogleSheet\s*\(", code, re.M)
    code = code[:m.start()] + _AUTO_FUNC.lstrip("\n") + "\n" + code[m.start():]
    # 3) GsAskRange এ InputBox এড়ানো
    m = re.search(r"^[ \t]*Dim dFrom As Variant, dTo As Variant[ \t]*\n", code, re.M)
    if not m:
        return code, False, "GsAskRange এর Dim লাইন পাওয়া যায়নি"
    code = code[:m.end()] + _ASK_SKIP + code[m.end():]
    # 4) MsgBox এর জায়গায় ফলাফল স্ট্রিং
    code, n = _MSG_OLD.subn(lambda _m: _MSG_NEW, code, count=1)
    if n != 1:
        return code, False, "শেষের MsgBox ব্লক পাওয়া যায়নি"
    return code, True, "প্যাচ সম্পন্ন"




def _with_excel(path, work, timeout_min):
    """আলাদা অদৃশ্য Excel চালু করে ফাইল খোলে ও work(xl, wb) চালায় (আপনার খোলা Excel ছোঁয় না)।
    আটকে গেলে (লুকানো ডায়ালগ ইত্যাদি) timeout পর শুধু ওই Excel টা বন্ধ করে। ফেরত: (status, message)"""
    if not os.path.exists(path):
        return "error", f"Excel ফাইল পাওয়া যায়নি: {path}"
    if file_locked(path):
        return "error", "Excel ফাইলটি অন্য কোথাও খোলা আছে — বন্ধ করে আবার চালান"
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return "error", "pywin32 ইনস্টল নেই — CMD তে চালান:  pip install pywin32"
    box = {"pid": None, "res": None}

    def job():
        pythoncom.CoInitialize()
        xl = wb = None
        try:
            xl = win32com.client.DispatchEx("Excel.Application")   # নতুন আলাদা Excel
            try:
                import win32process
                box["pid"] = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
            except Exception:
                pass
            xl.Visible = False
            xl.DisplayAlerts = False
            xl.AskToUpdateLinks = False
            xl.AutomationSecurity = 1          # msoAutomationSecurityLow: macro চালু (পপআপ ছাড়া)
            wb = xl.Workbooks.Open(os.path.abspath(path), 0, False)
            if wb.ReadOnly:
                raise RuntimeError("Excel ফাইলটি Read-only খুলেছে (অন্য কেউ ব্যবহার করছে?)")
            box["res"] = work(xl, wb)
        except Exception as e:
            box["res"] = ("error", f"Excel ত্রুটি: {str(e)[:250]}")
        finally:
            try:
                if wb is not None:
                    wb.Close(False)
            except Exception:
                pass
            try:
                if xl is not None:
                    xl.Quit()
            except Exception:
                pass
            pythoncom.CoUninitialize()

    t = threading.Thread(target=job, daemon=True)
    t.start()
    t.join(max(1, int(timeout_min)) * 60)
    if t.is_alive():
        if box["pid"]:
            try:
                subprocess.run(["taskkill", "/F", "/PID", str(box["pid"])], capture_output=True,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            except OSError:
                pass
        return "error", f"{timeout_min} মিনিটে শেষ হয়নি — আটকে যাওয়া Excel বন্ধ করা হয়েছে"
    return box["res"] or ("error", "অজানা ত্রুটি")


def run_excel_macro(path, d_from, d_to, timeout_min=20, log=None):
    """workbook এর UpdateFromGoogleSheetAuto চালায়। d_from/d_to = None → ALL।
    Excel এ Save/SaveAs নয় — SaveCopyAs দিয়ে পাশে সাময়িক কপি বানিয়ে Excel বন্ধের পর মূল ফাইলের জায়গায় বসায় (বাড়তি ব্যাকআপ ফাইল রাখে না)
    (ফলে Excel এর 'Save As' ডায়ালগ আসার সুযোগই থাকে না)। ফেরত: ('ok'|'nodata'|'nomacro'|'error', message)"""
    say = log or (lambda m: None)
    a, b = (0.0, 0.0) if d_from is None else (float(xl_serial(d_from)), float(xl_serial(d_to)))
    tmp = path + ".gs_tmp" + os.path.splitext(path)[1]

    def work(xl, wb):
        say("• Excel ফাইল খুলেছে")
        name = wb.Name.replace("'", "''")
        try:
            say("• VBA macro চলছে…")
            res = xl.Run(f"'{name}'!{GS_MACRO}", a, b)
        except Exception as e:
            return "nomacro", ("macro চালানো যায়নি — হয় VBA তে Auto এন্ট্রি বসানো নেই, নয়তো Excel এ macro বন্ধ "
                               f"(Trust Center / ফাইল Unblock)। [macro: {name}] [{str(e)[:400]}]")
        res = str(res or "").strip()
        low = res.lower()
        say("• macro শেষ: " + res[:120])
        if low.startswith("ok"):
            say("• সাময়িক কপি সেভ হচ্ছে…")
            if os.path.exists(tmp):
                os.remove(tmp)
            wb.SaveCopyAs(tmp)
            return "ok", res[2:].lstrip(": ").strip()
        if "no rows between" in low:
            return "nodata", "Google Sheet এ এই তারিখ-সীমায় কোনো রো নেই"
        return "error", res.replace("ERROR:", "").strip() or "অজানা ত্রুটি"
    st, msg = _with_excel(path, work, timeout_min)
    if st == "ok":
        try:
            if not os.path.exists(tmp) or os.path.getsize(tmp) < 1000:
                return "error", "সাময়িক কপি তৈরি হয়নি — মূল ফাইল অপরিবর্তিত"
            os.replace(tmp, path)                           # সাময়িক কপি যাচাই হয়েছে, তাই মূলের জায়গায় বসাও
            say("• ফাইল আপডেট হয়েছে")
        except OSError as e:
            return "error", f"ফাইল বদলানো যায়নি: {e}"
    elif os.path.exists(tmp):
        try:
            os.remove(tmp)
        except OSError:
            pass
    return st, msg


def install_vba_patch(path):
    """workbook এর Google-update মডিউলে Auto এন্ট্রি পয়েন্ট বসায় (আগে ব্যাকআপ কপি রাখে)।
    ফেরত: ('ok'|'already'|'error', message)"""
    bak = path + ".before_patch.bak"
    try:
        if os.path.exists(path) and not os.path.exists(bak):
            shutil.copy2(path, bak)
    except OSError as e:
        return "error", f"ব্যাকআপ নেওয়া যায়নি, তাই প্যাচ করা হয়নি: {e}"

    def work(xl, wb):
        try:
            comps = wb.VBProject.VBComponents
            count = comps.Count
        except Exception as e:
            return "error", ("VBA প্রজেক্টে ঢোকা যায়নি। কারণ: (১) VBA প্রজেক্টে Password দেওয়া থাকতে পারে (Alt+F11 > Tools > VBAProject Properties > "
                             "Protection); (২) 'Trust access to the VBA project object model' বন্ধ; (৩) Office Policy আটকাচ্ছে। "
                             f"হাতে .bas ইমপোর্ট করুন। [আসল ত্রুটি: {str(e)[:160]}]")
        for i in range(1, count + 1):
            comp = comps.Item(i)
            cm = comp.CodeModule
            n = cm.CountOfLines
            if n < 1:
                continue
            code = cm.Lines(1, n)
            if not has_google_update(code):
                continue
            new, changed, msg = patch_vba_source(code)
            if not changed:
                return ("already" if GS_MACRO in code else "error"), msg
            cm.DeleteLines(1, n)
            cm.AddFromString(new)
            wb.Save()
            return "ok", f"'{comp.Name}' মডিউলে Auto এন্ট্রি বসানো হয়েছে (ব্যাকআপ: {os.path.basename(bak)})"
        return "error", "UpdateFromGoogleSheet macro খুঁজে পাওয়া যায়নি"
    return _with_excel(path, work, 5)


# ---------- Windows Task Scheduler (অ্যাপ বন্ধ থাকলেও চালাতে) ----------
def _task_command():
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}" --auto'
    exe = sys.executable
    pyw = os.path.join(os.path.dirname(exe), "pythonw.exe")
    if os.path.exists(pyw):
        exe = pyw
    return f'"{exe}" "{os.path.abspath(__file__)}" --auto'


def _schtasks(args):
    try:
        r = subprocess.run(["schtasks"] + args, capture_output=True, text=True, errors="replace",
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return r.returncode == 0, (r.stdout + r.stderr).strip()
    except OSError as e:
        return False, str(e)


def task_register(hhmm, days):
    sc = ["/SC", "DAILY"] if len(set(days)) == 7 else \
        ["/SC", "WEEKLY", "/D", ",".join(WEEK_EN[d] for d in sorted(set(days)))]
    return _schtasks(["/Create", "/TN", TASK_NAME, "/TR", _task_command()] + sc + ["/ST", hhmm, "/F"])


def task_remove():
    return _schtasks(["/Delete", "/TN", TASK_NAME, "/F"])


def task_exists():
    return _schtasks(["/Query", "/TN", TASK_NAME])[0]


class GoogleUpdateDialog(tk.Toplevel):
    """🔄 Google Sheet Update: কোন Excel আপডেট হবে ও কোন তারিখ-সীমা — তারপর VBA চালায়"""

    def __init__(self, app, a):
        super().__init__(app)
        self.app = app
        self.title("Google Sheet Update")
        self.configure(bg="white")
        self.resizable(False, False)
        self.transient(app)
        hd = tk.Frame(self, bg=UI["navy"])
        hd.pack(fill="x")
        tk.Label(hd, text="🔄 Google Sheet Update  (Excel VBA)", bg=UI["navy"], fg="white",
                 font=("Nirmala UI", 12, "bold")).pack(side="left", padx=12, pady=8)
        tk.Frame(self, bg="#E3C275", height=3).pack(fill="x")
        body = ttk.Frame(self)
        body.pack(fill="both", padx=14, pady=10)
        self.items = []
        for label, key in (("DHU Excel  (শীট: SEWING DEFECTS DETAILS)", "dhu_xlsx"),
                           ("Rejection Excel  (শীট: REJECTION DETAILS N)", "reject_xlsx")):
            chk, path = tk.BooleanVar(value=bool(a.get(key))), tk.StringVar(value=a.get(key, ""))
            ttk.Checkbutton(body, text=label, variable=chk).pack(anchor="w", pady=(6, 0))
            r = ttk.Frame(body)
            r.pack(fill="x")
            ttk.Entry(r, textvariable=path, width=64).pack(side="left", fill="x", expand=True)
            app._btn(r, "📂", lambda v=path: self._pick(v), UI["navy"], padx=6, pady=0).pack(side="left", padx=3)
            self.items.append((label, key, chk, path))
        self.v_all = tk.BooleanVar(value=True)
        ttk.Checkbutton(body, text="সব তারিখ (ALL) — পুরো Google Sheet থেকে", variable=self.v_all).pack(anchor="w", pady=(12, 0))
        dr = ttk.Frame(body)
        dr.pack(fill="x", pady=(4, 0))
        ttk.Label(dr, text="📅 অথবা তারিখ-সীমা বাছুন:", font=("Nirmala UI", 9, "bold")).pack(side="left", padx=(0, 8))
        self.picker = RangePicker(dr)
        self.picker.set(*app.rng.get())
        self.picker.pack(side="left")
        ttk.Label(body, foreground=UI["slate"], wraplength=520, justify="left",
                  text="ALL টিক দিলে সব তারিখ, না দিলে বাছা তারিখ-সীমার রো Google Sheet থেকে বদলাবে; বাকি রো যেমন আছে থাকবে। "
                       "Excel ফাইলটি অন্য কোথাও খোলা থাকলে আগে বন্ধ করুন।").pack(anchor="w", pady=(6, 0))
        bf = ttk.Frame(body)
        bf.pack(fill="x", pady=(12, 0))
        app._btn(bf, "বাতিল", self.destroy, UI["slate"], padx=14).pack(side="right", padx=3)
        app._btn(bf, "▶ আপডেট শুরু", self.go, UI["green"], padx=18).pack(side="right", padx=3)
        self.update_idletasks()
        self.geometry(f"+{app.winfo_x() + 40}+{app.winfo_y() + 40}")
        try:
            self.grab_set()
        except tk.TclError:
            pass

    def _pick(self, var):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsm *.xlsx")])
        if p:
            var.set(p)

    def go(self):
        jobs, a = [], self.app.auto_cfg()
        for label, key, chk, path in self.items:
            p = path.get().strip()
            if not chk.get():
                continue
            if not p or not os.path.exists(p):
                messagebox.showwarning("Excel", f"ফাইল পাওয়া যায়নি:\n{p or '(খালি)'}", parent=self)
                return
            a[key] = p
            jobs.append((label.split("  (")[0], p))
        if not jobs:
            messagebox.showwarning("Google Sheet Update", "অন্তত একটি Excel বাছুন", parent=self)
            return
        self.app._save_auto(a)
        rng = None if self.v_all.get() else self.picker.get()
        self.destroy()
        self.app._gs_start(jobs, rng)


class AutoWindow(tk.Toplevel):
    """⏰ অটো শিডিউল: প্রতিদিন নির্দিষ্ট সময়ে Google Update → DHU → Sewing Reject → Finishing Reject"""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        a = app._guess_workbooks()
        self.title("অটো শিডিউল")
        self.configure(bg="white")
        self.resizable(False, False)
        self.transient(app)
        hd = tk.Frame(self, bg=UI["navy"])
        hd.pack(fill="x")
        tk.Label(hd, text="⏰ অটো শিডিউল — প্রতিদিন নিজে নিজে আপডেট", bg=UI["navy"], fg="white",
                 font=("Nirmala UI", 12, "bold")).pack(side="left", padx=12, pady=8)
        tk.Frame(self, bg="#E3C275", height=3).pack(fill="x")
        body = ttk.Frame(self)
        body.pack(fill="both", padx=14, pady=8)

        def sect(title):
            tk.Label(body, text=title, bg=UI["soft"], fg=UI["navy"], anchor="w", padx=8,
                     font=("Nirmala UI", 10, "bold")).pack(fill="x", pady=(8, 3))

        # --- সময় ---
        sect("১. কখন চলবে")
        r = ttk.Frame(body)
        r.pack(fill="x")
        self.v_on = tk.BooleanVar(value=bool(a["enabled"]))
        Switch(r, "অটো শিডিউল চালু", self.v_on).pack(side="left", padx=3)
        hh, mm = (a["time"].split(":") + ["0"])[:2]
        self.v_h, self.v_m = tk.StringVar(value=f"{int(hh):02d}"), tk.StringVar(value=f"{int(mm):02d}")
        tf = ttk.Frame(r)
        tf.pack(side="right")
        ttk.Label(tf, text="🕘 সময় (২৪ ঘণ্টা)").pack(side="left", padx=(0, 6))
        ttk.Spinbox(tf, from_=0, to=23, width=3, textvariable=self.v_h, wrap=True,
                    format="%02.0f", justify="center").pack(side="left")
        ttk.Label(tf, text=" : ").pack(side="left")
        ttk.Spinbox(tf, from_=0, to=59, width=3, textvariable=self.v_m, wrap=True,
                    format="%02.0f", justify="center").pack(side="left")
        r = ttk.Frame(body)
        r.pack(fill="x", pady=(4, 0))
        ttk.Label(r, text="কোন কোন দিন").pack(side="left", padx=3)
        self.v_days = {}
        for d in (5, 6, 0, 1, 2, 3, 4):                      # শনি থেকে শুরু
            self.v_days[d] = tk.BooleanVar(value=d in a["days"])
            ttk.Checkbutton(r, text=WEEK_BN[d], variable=self.v_days[d]).pack(side="left", padx=2)

        # --- Excel ফাইল ---
        sect("২. Excel ফাইল")
        self.v_dhu, self.v_rej = tk.StringVar(value=a["dhu_xlsx"]), tk.StringVar(value=a["reject_xlsx"])
        for text, var in (("DHU Excel", self.v_dhu), ("Rejection Excel", self.v_rej)):
            r = ttk.Frame(body)
            r.pack(fill="x", pady=1)
            ttk.Label(r, text=text, width=15).pack(side="left", padx=3)
            ttk.Entry(r, textvariable=var, width=58).pack(side="left", fill="x", expand=True)
            app._btn(r, "📂", lambda v=var: self._pick(v), UI["navy"], padx=6, pady=0).pack(side="left", padx=3)

        # --- ধাপ ---
        sect("৩. কী কী হবে (ক্রমানুসারে)")
        self.v_steps = {}
        names = {"gs_dhu": "🔄 Google Sheet → DHU Excel", "gs_reject": "🔄 Google Sheet → Rejection Excel",
                 "dhu": "🧵 ERP: Sewing DHU", "sewing_reject": "✂ ERP: Sewing Reject",
                 "finishing_reject": "📦 ERP: Finishing Reject"}
        grid = ttk.Frame(body)
        grid.pack(fill="x")
        for i, (key, _l, _k, _p, _w) in enumerate(PIPE_STAGES):
            self.v_steps[key] = tk.BooleanVar(value=bool(a["steps"].get(key, True)))
            ttk.Checkbutton(grid, text=names[key], variable=self.v_steps[key]).grid(
                row=i // 2, column=i % 2, sticky="w", padx=6, pady=1)

        # --- তারিখ ও অপশন ---
        sect("৪. তারিখ ও অপশন")
        r = ttk.Frame(body)
        r.pack(fill="x")
        self.v_sync, self.v_erp = tk.StringVar(value=str(a["sync_days"])), tk.StringVar(value=str(a["erp_days"]))
        ttk.Label(r, text="Google থেকে শেষ").pack(side="left", padx=3)
        ttk.Spinbox(r, from_=1, to=60, width=4, textvariable=self.v_sync, justify="center").pack(side="left")
        ttk.Label(r, text="দিনের ডাটা আপডেট,   ERP এন্ট্রি শেষ").pack(side="left", padx=3)
        ttk.Spinbox(r, from_=1, to=31, width=4, textvariable=self.v_erp, justify="center").pack(side="left")
        ttk.Label(r, text="দিনের").pack(side="left", padx=3)
        self.v_today = tk.BooleanVar(value=bool(a["include_today"]))
        self.v_dry = tk.BooleanVar(value=bool(a["dry"]))
        self.v_hide = tk.BooleanVar(value=bool(a["hide"]))
        self.v_retry = tk.BooleanVar(value=bool(a["retry_failed"]))
        for text, var in (("আজকের তারিখও ধরো (না টিক দিলে গতকাল পর্যন্ত)", self.v_today),
                          ("🙈 Chrome লুকিয়ে চালাও", self.v_hide),
                          ("ব্যর্থ রো একবার নিজে আবার চেষ্টা করো", self.v_retry),
                          ("টেস্ট মোড (ERP তে Save হবে না)", self.v_dry)):
            ttk.Checkbutton(body, text=text, variable=var).pack(anchor="w", padx=6)

        # --- Windows Task Scheduler ---
        sect("৫. অ্যাপ বন্ধ থাকলেও চালাতে (Windows Task Scheduler)")
        r = ttk.Frame(body)
        r.pack(fill="x")
        self.lbl_task = ttk.Label(r, text="", font=("Nirmala UI", 9, "bold"))
        self.lbl_task.pack(side="left", padx=3)
        app._btn(r, "🗑 সরাও", self.task_del, UI["soft"], fg=UI["red"], padx=8).pack(side="right", padx=2)
        app._btn(r, "📌 Task Scheduler এ বসাও", self.task_add, UI["soft"], fg=UI["navy"], padx=8).pack(side="right", padx=2)
        ttk.Label(body, foreground=UI["slate"], wraplength=560, justify="left",
                  text="অ্যাপ খোলা থাকলে অ্যাপই নির্দিষ্ট সময়ে নিজে চালাবে। অ্যাপ বন্ধ থাকলে চালাতে Task Scheduler এ বসান "
                       "(PC চালু ও Windows এ Login থাকতে হবে)। দুটোই থাকলে একই দিনে দুবার চলবে না।"
                  ).pack(anchor="w", pady=(2, 0))

        # --- নিচের বাটন ---
        bf = ttk.Frame(body)
        bf.pack(fill="x", pady=(12, 0))
        app._btn(bf, "বন্ধ", self.destroy, UI["slate"], padx=12).pack(side="right", padx=2)
        app._btn(bf, "▶ এখনই চালাও", self.run_now, UI["green"], padx=12).pack(side="right", padx=2)
        app._btn(bf, "💾 সেভ", self.save, "#1D6FB8", padx=14).pack(side="right", padx=2)
        app._btn(bf, "🔧 VBA প্যাচ", self.patch_vba, UI["soft"], fg=UI["navy"], padx=10).pack(side="left", padx=2)
        self._refresh_task()
        self.update_idletasks()
        self.geometry(f"+{max(app.winfo_x() - 20, 0)}+{max(app.winfo_y() - 10, 0)}")

    def _pick(self, var):
        p = filedialog.askopenfilename(parent=self, filetypes=[("Excel", "*.xlsm *.xlsx")])
        if p:
            var.set(p)

    def _refresh_task(self):
        threading.Thread(target=lambda: self._set_task_lbl(task_exists()), daemon=True).start()

    def _set_task_lbl(self, ok):
        try:
            self.after(0, lambda: self.lbl_task.config(
                text="✔ Task Scheduler এ বসানো আছে" if ok else "✘ Task Scheduler এ বসানো নেই",
                foreground=UI["green"] if ok else UI["slate"]))
        except Exception:
            pass

    def collect(self, quiet=False):
        """ফর্মের মান যাচাই করে settings dict ফেরত দেয় (ভুল থাকলে None)"""
        def bad(msg):
            if not quiet:
                messagebox.showwarning("অটো শিডিউল", msg, parent=self)
        try:
            h, m = int(float(self.v_h.get())), int(float(self.v_m.get()))
            if not (0 <= h <= 23 and 0 <= m <= 59):
                raise ValueError
            sync, erp = int(float(self.v_sync.get())), int(float(self.v_erp.get()))
            if sync < 1 or erp < 1:
                raise ValueError
        except ValueError:
            bad("সময় (ঘণ্টা ০-২৩, মিনিট ০-৫৯) ও দিনের সংখ্যা (১ বা বেশি) ঠিকমতো দিন")
            return None
        days = [d for d, v in self.v_days.items() if v.get()]
        if not days:
            bad("অন্তত একটি দিন বাছুন")
            return None
        a = self.app.auto_cfg()
        a.update({"enabled": bool(self.v_on.get()), "time": f"{h:02d}:{m:02d}", "days": sorted(days),
                  "dhu_xlsx": self.v_dhu.get().strip(), "reject_xlsx": self.v_rej.get().strip(),
                  "sync_days": sync, "erp_days": erp, "include_today": bool(self.v_today.get()),
                  "dry": bool(self.v_dry.get()), "hide": bool(self.v_hide.get()),
                  "retry_failed": bool(self.v_retry.get())})
        a["steps"] = {k: bool(v.get()) for k, v in self.v_steps.items()}
        return a

    def save(self, close=False):
        a = self.collect()
        if a is None:
            return None
        self.app._save_auto(a)
        self.app._update_sched_label()
        if task_exists():                       # Task Scheduler এ আগে বসানো থাকলে সময় মিলিয়ে দেয়
            ok, msg = task_register(a["time"], a["days"])
            if not ok:
                messagebox.showwarning("Task Scheduler", f"সময় আপডেট করা যায়নি:\n{msg}", parent=self)
            self._refresh_task()
        if close:
            self.destroy()
        return a

    def run_now(self):
        a = self.save()
        if a is None:
            return
        if not any(a["steps"].values()):
            messagebox.showwarning("অটো শিডিউল", "অন্তত একটি ধাপ বাছুন", parent=self)
            return
        if self.app.run_pipeline("manual"):
            self.destroy()

    def task_add(self):
        a = self.save()
        if a is None:
            return
        ok, msg = task_register(a["time"], a["days"])
        messagebox.showinfo("Task Scheduler", ("✔ বসানো হয়েছে: " if ok else "✘ বসানো যায়নি:\n") + msg, parent=self)
        self._refresh_task()

    def task_del(self):
        ok, msg = task_remove()
        messagebox.showinfo("Task Scheduler", ("✔ সরানো হয়েছে" if ok else "✘ সরানো যায়নি:\n" + msg), parent=self)
        self._refresh_task()

    def patch_vba(self):
        paths = [(n, p) for n, p in (("DHU Excel", self.v_dhu.get().strip()), ("Rejection Excel", self.v_rej.get().strip())) if p]
        if not paths:
            messagebox.showwarning("VBA প্যাচ", "আগে Excel ফাইল দিন", parent=self)
            return
        if not messagebox.askyesno("VBA প্যাচ", "দুই Excel এর Google-update VBA তে পপআপ-বিহীন Auto এন্ট্রি বসানো হবে।\n"
                                   "ফাইলের ব্যাকআপ (.before_patch.bak) আগে রাখা হবে। ফাইল দুটো Excel এ খোলা থাকলে বন্ধ করুন।\n\nচালিয়ে যাবেন?",
                                   parent=self):
            return
        app = self.app

        def work():
            out = []
            for n, p in paths:
                st, msg = install_vba_patch(p)
                out.append(f"{'✔' if st in ('ok', 'already') else '✘'} {n}: {msg}")
            app._call_main(lambda: messagebox.showinfo("VBA প্যাচ", "\n\n".join(out), parent=self))
        threading.Thread(target=work, daemon=True).start()


class App(tk.Tk):
    def __init__(self, auto_cli=False, force=False):
        super().__init__()
        self.title("DHU UPDATE AUTOMATION")
        self._icon = make_icon(self)
        self.iconphoto(True, self._icon)          # সব জানালায় একই আইকন
        # মূল ও অন্য সব জানালা দেখানোর সময় টাইটেল বার রং করা
        self.bind_class("Toplevel", "<Map>", lambda e: style_titlebar(e.widget), add="+")
        self.after(50, lambda: style_titlebar(self))
        self.cfg = load_config()
        global LANG
        LANG = self.cfg.get("lang", "bn")
        self._tl = threading.local()   # প্রতিটি ব্রাউজার-থ্রেডের নিজস্ব drv / রো-তথ্য
        self.drvs = {}                 # {ব্রাউজার নম্বর: driver}
        self.df = None
        self.dcols = []
        self.filtered = None
        self.pool = None
        self.q = queue.Queue()
        self.auto_cli, self._force = auto_cli, force   # --auto / --force (Task Scheduler)
        self._pipe_active = self._gs_busy = self._pipe_call = False
        self._plog = self._snap = None
        self._last_run = (0, 0, 0.0, False, False)
        self.stop_ev = threading.Event()
        self.pause_ev = threading.Event()
        self.worker = None
        self._build()
        self.after(150, self._pump)
        self.after(4000, self._sched_tick)             # অটো শিডিউলের ঘড়ি (প্রতি ২০ সেকেন্ডে দেখে)
        if auto_cli:                                    # Task Scheduler থেকে: ছোট করে রেখে নিজে চালু
            self.after(300, self.iconify)
            self.after(2500, self._auto_cli_start)

    # --- থ্রেড-লোকাল প্রপার্টি: একাধিক ব্রাউজার একসাথে চললেও গুলিয়ে যায় না ---
    @property
    def drv(self):
        if hasattr(self._tl, "drv"):
            return self._tl.drv
        for d in self.drvs.values():     # মূল থ্রেডে: প্রথম খোলা ব্রাউজার
            return d
        return None

    @drv.setter
    def drv(self, v):
        self._tl.drv = v

    @property
    def row_missing(self):
        return getattr(self._tl, "row_missing", [])

    @row_missing.setter
    def row_missing(self, v):
        self._tl.row_missing = v

    @property
    def row_unmatched(self):
        return getattr(self._tl, "row_unmatched", [])

    @row_unmatched.setter
    def row_unmatched(self, v):
        self._tl.row_unmatched = v

    def _btn(self, parent, text, cmd, bg, fg="white", **kw):
        return RoundButton(parent, text, cmd, bg, fg, padx=kw.pop("padx", 9), pady=kw.pop("pady", 3))

    def _build(self):
        P = UI
        BG = P["bg"]
        PADX = 30     # দুই পাশের ফাঁকায় আল্পনার পাড় দেখা যায়
        self.configure(bg=BG)
        # আল্পনা ব্যাকগ্রাউন্ড: সবার পেছনে (খুব হালকা), কার্ডের ফাঁকে ফাঁকে দেখা যায়
        self.bg_cv = tk.Canvas(self, bg=BG, highlightthickness=0)
        self.bg_cv.place(x=0, y=0, relwidth=1, relheight=1)
        self._bg_id = None
        self.bind("<Configure>", self._bg_sched, add="+")

        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure(".", font=("Nirmala UI", 9), background="white")
        st.configure("TFrame", background="white")
        st.configure("TLabel", background="white", foreground=P["text"])
        st.configure("TCheckbutton", background="white", foreground=P["text"])
        # ঘর: পাতলা বর্ডার, ভেতরে ফাঁকা জায়গা; যে ঘরে কাজ করছেন সেটা নীল
        focus, idle = "#1D6FB8", "#C9D3DF"
        for name, pad in (("TEntry", (7, 3)), ("TCombobox", (6, 2))):
            st.configure(name, padding=pad, fieldbackground="#F8FAFC", bordercolor=idle,
                         lightcolor="#F8FAFC", darkcolor="#F8FAFC", insertcolor=focus)
            st.map(name, bordercolor=[("focus", focus), ("hover", "#8FA6C0")],
                   lightcolor=[("focus", focus)], darkcolor=[("focus", focus)],
                   fieldbackground=[("disabled", "#EEF1F5"), ("focus", "white")])
        st.configure("TCombobox", arrowcolor=P["navy"], arrowsize=13, background=P["soft"])
        st.map("TCombobox", selectbackground=[("readonly", "#F8FAFC")], selectforeground=[("readonly", P["text"])])
        st.configure("Green.Horizontal.TProgressbar", troughcolor="#E3E8EE", background=P["green"],
                     bordercolor="#E3E8EE", lightcolor=P["green"], darkcolor=P["green"], thickness=10)
        lp = {"side": "left", "padx": 3}

        # --- হেডার ---
        hd = tk.Frame(self, bg=P["navy"])
        hd.pack(fill="x")
        logo = tk.Canvas(hd, width=38, height=38, bg=P["navy"], highlightthickness=0)
        logo.create_oval(2, 2, 36, 36, fill="#E3C275", outline="#F4DFA6", width=2)
        logo.create_text(19, 19, text="DHU", fill=P["navy"], font=("Segoe UI", 9, "bold"))
        logo.pack(side="left", padx=(12, 8), pady=5)
        names = tk.Frame(hd, bg=P["navy"])
        names.pack(side="left")
        tk.Label(names, text="DHU UPDATE AUTOMATION", bg=P["navy"], fg="white",
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(names, text="Excel → ERP Auto Entry", bg=P["navy"], fg="#B8CAE0",
                 font=("Segoe UI", 8)).pack(anchor="w")
        self.lbl_stat = tk.Label(hd, text="✔ 0   ✘ 0", bg=P["navy2"], fg="white",
                                 font=("Segoe UI", 9, "bold"), padx=8, pady=2)
        self.lbl_mode = tk.Label(hd, text="● LIVE", font=("Segoe UI", 9, "bold"), padx=8, pady=2)
        self.lbl_mode.pack(side="right", padx=(4, 12))
        lf = tk.Frame(hd, bg=P["navy"])
        lf.pack(side="right", padx=(0, 4))
        self.btn_lang = {}
        for code, txt in (("bn", "বাং"), ("en", "EN")):
            b = RoundButton(lf, txt, lambda c=code: self.set_lang(c), P["navy2"], padx=8, pady=1)
            b.pack(side="left", padx=1)
            self.btn_lang[code] = b
        self.btn_pin = RoundButton(hd, "📌", self.toggle_pin, P["navy2"], padx=6, pady=1)
        self.btn_pin.pack(side="right", padx=(0, 4))
        tk.Frame(self, bg="#E3C275", height=3).pack(fill="x")
        AlponaBand(self, bg=P["soft"], col=P["alp2"]).pack(fill="x")   # আল্পনার পাড়

        def card(num, color, title):
            outer = tk.Frame(self, bg="white", highlightbackground=P["line"], highlightthickness=1)
            outer.pack(fill="x", padx=PADX, pady=(6, 0))
            tk.Frame(outer, bg=color, width=4).pack(side="left", fill="y")
            head = tk.Frame(outer, bg=P["soft"])
            head.pack(fill="x")
            badge = tk.Canvas(head, width=20, height=20, bg=P["soft"], highlightthickness=0)
            badge.create_oval(1, 1, 19, 19, fill=color, outline=color)
            badge.create_text(10, 10, text=num, fill="white", font=("Segoe UI", 9, "bold"))
            badge.pack(side="left", padx=(8, 0), pady=2)
            tk.Label(head, text=title, bg=P["soft"], fg=P["navy"], anchor="w", padx=6, pady=0,
                     font=("Nirmala UI", 10, "bold")).pack(side="left")
            body = ttk.Frame(outer)
            body.pack(fill="x", padx=8, pady=3)
            return body

        def row(parent):
            r = ttk.Frame(parent)
            r.pack(fill="x", pady=1)
            return r

        # --- ধাপ ১: Login ---
        f1 = card("১", "#1D6FB8", "ERP Login (START চাপলেই নিজে Login হবে)")
        r = row(f1)
        self.v_url = tk.StringVar(value=self.cfg.get("base_url", ""))
        ttk.Label(r, text="🔗 ERP URL").pack(**lp)
        ttk.Entry(r, textvariable=self.v_url).pack(side="left", fill="x", expand=True, padx=3)
        r = row(f1)
        self.v_user = tk.StringVar(value=self.cfg.get("username", ""))
        self.v_pass = tk.StringVar(value=os.environ.get("ERP_PASSWORD") or load_password())
        ttk.Label(r, text="👤 Username").pack(**lp)
        ttk.Entry(r, textvariable=self.v_user, width=18).pack(**lp)
        ttk.Label(r, text="🔒 Password").pack(side="left", padx=(14, 3))
        ent_pwd = ttk.Entry(r, textvariable=self.v_pass, show="*", width=18)
        ent_pwd.pack(**lp)
        self._btn(r, "👁", lambda: ent_pwd.config(show="" if ent_pwd.cget("show") else "*"),
                  P["slate"], padx=5, pady=0).pack(**lp)
        self.v_remember = tk.BooleanVar(value=bool(self.cfg.get("remember_pass", True)))
        Switch(r, "মনে রাখো", self.v_remember, command=self._remember_toggle).pack(side="left", padx=(10, 3))

        # --- ধাপ ২: Excel ---
        f2 = card("২", "#7A4FB5", "Excel ডাটা")
        r = row(f2)
        self.v_xlsx = tk.StringVar(value=self.cfg.get("last_xlsx", ""))
        self._btn(r, "📂 Excel বাছুন", self.pick_excel, P["navy"]).pack(side="right", padx=3)
        ttk.Entry(r, textvariable=self.v_xlsx).pack(side="left", fill="x", expand=True, padx=3)
        r = row(f2)
        last = self.cfg.get("last_profile")
        self.v_profile = tk.StringVar(value=last if last in self.cfg["profiles"] else list(self.cfg["profiles"])[0])
        ttk.Label(r, text="কোন কাজ").pack(**lp)
        ttk.Combobox(r, textvariable=self.v_profile, values=list(self.cfg["profiles"]),
                     state="readonly",
                     width=max(24, max(len(n) for n in self.cfg["profiles"]) + 5)).pack(**lp)
        ttk.Label(r, text="তারিখ").pack(side="left", padx=(14, 3))
        self.rng = RangePicker(r, on_change=self.schedule_load, counts=self._date_counts, unit=self._count_unit)
        self.rng.pack(**lp)
        r = row(f2)
        ttk.Label(r, text="🏭 Sewing Company").pack(**lp)
        names = self.cfg.get("sewing_companies") or ["Southern Garments Limited", "Renaissance Apparels Limited"]
        self.v_sew = tk.StringVar(value=self.cfg.get("sewing_company") or names[0])
        self.cb_sew = ttk.Combobox(r, textvariable=self.v_sew, values=names, width=max(38, max((len(n) for n in names), default=0) + 6))   # নতুন নাম লেখাও যায়
        self.cb_sew.pack(**lp)
        self.v_limit = tk.StringVar()
        self.v_limit.trace_add("write", self._refresh_count)
        ttk.Entry(r, textvariable=self.v_limit, width=5, justify="center").pack(side="right", padx=3)
        ttk.Label(r, text="কয়টা এন্ট্রি দিবে").pack(side="right", padx=3)
        self.lbl_count = ttk.Label(f2, text="ডাটা লোড হয়নি", foreground=P["navy"], wraplength=640,
                                   font=("Nirmala UI", 9, "bold"),
                                   background="#EEF5FF", padding=(8, 2))
        self.lbl_count.pack(fill="x", padx=3, pady=(2, 0))

        # --- ধাপ ৩: Run ---
        f3 = card("৩", P["green"], "এন্ট্রি শুরু")
        r = opt_row = row(f3)
        self.v_dry = tk.BooleanVar(value=False)     # টেস্ট মোড সবসময় খালি অবস্থায় শুরু হয়
        Switch(r, "টেস্ট মোড (Save চাপবে না)", self.v_dry, on_color="#4F6D91").pack(side="left", padx=3)
        self.v_hide = tk.BooleanVar(value=bool(self.cfg.get("hide_browser", False)))
        Switch(r, "🙈 ব্রাউজার হাইড", self.v_hide).pack(side="left", padx=(16, 3))
        r = row(f3)
        for col_no, (txt, fn, bgc) in enumerate((("🔄 Google Sheet Update", self.google_update_click, "#1D6FB8"),
                                                 ("⏰ অটো শিডিউল", self.open_scheduler, "#7A4FB5"))):
            self._btn(r, txt, fn, bgc, pady=3).grid(row=0, column=col_no, sticky="ew", padx=2)
            r.columnconfigure(col_no, weight=1, uniform="gsb")
        self.lbl_sched = ttk.Label(f3, text="", foreground=P["slate"], font=("Nirmala UI", 9))
        self.lbl_sched.pack(fill="x", padx=3)
        go = self._btn(row(f3), "▶ START", self.start, P["green"], pady=2)
        go.config(font=("Segoe UI", 13, "bold"))
        go.pack(fill="x", padx=2)
        r = row(f3)
        for col_no, (txt, fn, fg, attr) in enumerate((("⏸ Pause", self.toggle_pause, P["navy"], "btn_pause"),
                                                      ("⏹ Stop", self.stop, P["red"], None),
                                                      ("🔁 Retry", self.retry_failed, P["navy"], None),
                                                      ("🧹 Clear", self.do_clear, P["navy"], None),
                                                      ("📄 Report", self.open_report, P["navy"], None))):
            bt = self._btn(r, txt, fn, P["soft"], fg=fg)
            bt.grid(row=0, column=col_no, sticky="ew", padx=2)
            r.columnconfigure(col_no, weight=1, uniform="act")
            if attr:
                setattr(self, attr, bt)
        r = row(f3)
        self.card_num = {}
        for col_no, (key, txt, fg, bg) in enumerate((("total", "মোট", P["navy"], "#E8EEF7"),
                                                     ("ok", "সফল", P["green"], "#E5F3EC"),
                                                     ("fail", "ব্যর্থ", P["red"], "#F8E9E8"),
                                                     ("left", "বাকি", "#8A6212", "#FBF2DC"))):
            tile = tk.Frame(r, bg=bg)
            tile.grid(row=0, column=col_no, sticky="ew", padx=2)
            r.columnconfigure(col_no, weight=1, uniform="tile")
            inner = tk.Frame(tile, bg=bg)
            inner.pack()
            self.card_num[key] = tk.Label(inner, text="0", bg=bg, fg=fg, font=("Segoe UI", 13, "bold"))
            self.card_num[key].pack(side="left", padx=(0, 6))
            tk.Label(inner, text=txt, bg=bg, fg=fg, font=("Nirmala UI", 9, "bold")).pack(side="left")
        pr = row(f3)
        self.lbl_prog = ttk.Label(pr, text="0 / 0", font=("Nirmala UI", 9, "bold"))
        self.lbl_prog.pack(side="right", padx=(8, 3))
        self.prog = ttk.Progressbar(pr, mode="determinate", style="Green.Horizontal.TProgressbar")
        self.prog.pack(side="left", fill="x", expand=True, padx=3)
        self.v_nb = tk.StringVar(value=str(self.cfg.get("browsers", 1)))
        if self.v_nb.get() not in ("1", "2", "3"):
            self.v_nb.set("1")
        nb_btns = {}
        for n in ("3", "2", "1"):                    # ডান থেকে বসে, তাই উল্টো ক্রমে
            nb_btns[n] = self._btn(opt_row, n, lambda n=n: self.v_nb.set(n), P["soft"], fg=P["navy"],
                                   padx=7, pady=0)
            nb_btns[n].pack(side="right", padx=1)

        def paint_nb(*_):                            # বাছা সংখ্যাটা নীল
            for n, b in nb_btns.items():
                on = n == self.v_nb.get()
                b.config(bg="#1D6FB8" if on else P["soft"], fg="white" if on else P["navy"])
        self.v_nb.trace_add("write", paint_nb)
        paint_nb()
        ttk.Label(opt_row, text="🌐 ব্রাউজার (একসাথে)").pack(side="right", padx=3)

        # --- ফুটার (ব্র্যান্ডিং + কপিরাইট) ---
        ft = tk.Frame(self, bg=P["navy"])
        ft.pack(side="bottom", fill="x")
        tk.Frame(ft, bg="#E3C275", height=2).pack(fill="x")
        fr = tk.Frame(ft, bg=P["navy"])
        fr.pack(pady=(3, 0))
        tk.Label(fr, text="MAHI UDDIN, SR. MIS, RG", bg=P["navy"], fg="#E3C275",
                 font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 12))
        web = tk.Label(fr, text="biddut782@gmail.com  |  01925742966  |  mahi-uddin.vercel.app",
                       bg=P["navy"], fg="#D5E0EF", cursor="hand2", font=("Segoe UI", 8))
        web.pack(side="left")
        web.bind("<Button-1>", lambda e: webbrowser.open("https://mahi-uddin.vercel.app"))
        tk.Label(ft, text=f"© {dt.date.today().year} MAHI UDDIN — All Rights Reserved", bg=P["navy"],
                 fg="#8FA6C4", font=("Segoe UI", 7)).pack(pady=(0, 2))

        # --- ছোট টুলস (এক সারিতে, সমান মাপে) ---
        fb = tk.Frame(self, bg=BG)
        fb.pack(side="bottom", fill="x", padx=PADX, pady=(0, 5))
        for col_no, (txt, fn) in enumerate((("👀 ডাটা প্রিভিউ", self.preview_data), ("📊 হিস্টরি", self.show_history),
                                            ("✅ Excel যাচাই", self.check_excel),
                                            ("🗑 Done-log মুছুন", self.clear_done),
                                            ("❌ Browser বন্ধ", self.close_browser), ("📁 ফোল্ডার", self.open_folder))):
            self._btn(fb, txt, fn, "#FFFFFF", fg=P["red"] if fn == self.clear_done else P["navy"],
                      padx=3, pady=3).grid(row=0, column=col_no, sticky="ew", padx=2)
            fb.columnconfigure(col_no, weight=1, uniform="tool")

        # --- লগ ---
        self.log = ScrolledText(self, height=4, state="disabled", font=("Consolas", 9),
                                bg="white", fg=P["text"], insertbackground=P["text"], relief="flat", bd=0,
                                highlightthickness=1, highlightbackground=P["line"])
        self.log.pack(fill="both", expand=True, padx=PADX, pady=(5, 5))
        self.log_hint = tk.Label(self.log, text="▤ কাজের বিবরণ এখানে দেখা যাবে", bg="white", fg="#9AA8BA",
                                 font=("Nirmala UI", 10))
        self.log_hint.place(relx=0.5, rely=0.5, anchor="center")
        self.log.tag_config("ok", foreground=P["green"])
        self.log.tag_config("err", foreground=P["red"])
        self.log.tag_config("warn", foreground="#8A6212")

        # স্মার্ট: ফাইল/কাজ/তারিখ বদলালেই নিজে লোড হয় (আলাদা Load বাটন লাগে না)
        self.v_xlsx.trace_add("write", self.schedule_load)
        self.v_profile.trace_add("write", self.schedule_load)
        self.v_dry.trace_add("write", self._mode_look)
        self._mode_look()
        self.apply_lang()
        self.attributes("-topmost", bool(self.cfg.get("pin", False)))
        self._pin_look()
        self.update_idletasks()
        w = max(self.winfo_reqwidth(), 680)
        h = min(self.winfo_reqheight() + 4, self.winfo_screenheight() - 80)
        pos = self.cfg.get("pos")
        ok = isinstance(pos, list) and len(pos) == 2 and 0 <= pos[0] < self.winfo_screenwidth() - 100 \
            and 0 <= pos[1] < self.winfo_screenheight() - 100
        self.geometry(f"{w}x{h}" + (f"+{pos[0]}+{pos[1]}" if ok else ""))
        self.minsize(w, min(h, 480))
        tk.Misc.lower(self.bg_cv)
        self.after(300, self._bg_draw)
        self.schedule_load()
        self._update_sched_label()

    # ---------- আল্পনা ব্যাকগ্রাউন্ড ----------
    def _bg_sched(self, e):
        if e.widget is not self:
            return
        if self._bg_id:
            self.after_cancel(self._bg_id)
        self._bg_id = self.after(250, self._bg_draw)

    def _bg_draw(self):
        self._bg_id = None
        w, h = self.winfo_width(), self.winfo_height()
        if w < 50 or h < 50:
            return
        cv, col, col2, pitch = self.bg_cv, UI["alp"], UI["alp2"], 104
        cv.delete("alp")
        # বড় পদ্ম-আল্পনার জাল (কার্ডের ফাঁকে ফাঁকে দেখা যায়); দুই পাশের পাড় আলাদা আঁকা
        for j in range(h // pitch + 2):
            for i in range(w // pitch + 2):
                x, y = i * pitch + 52, j * pitch + 30
                if x < 70 or x > w - 70:
                    continue
                _rosette(cv, x, y, 40, col)
                _flower4(cv, x + pitch / 2, y + pitch / 2, 15, col)
                for dx, dy in ((pitch / 2, 0), (0, pitch / 2)):
                    cv.create_oval(x + dx - 2, y + dy - 2, x + dx + 2, y + dy + 2, outline=col, tags="alp")
        # বাম-ডান পাড়: ছোট পদ্ম + হীরা সারি ধরে (আল্পনার বর্ডার)
        for cx in (15, w - 15):
            cv.create_line(cx - 13, 0, cx - 13, h, fill=col2, tags="alp")
            cv.create_line(cx + 13, 0, cx + 13, h, fill=col2, tags="alp")
            for k in range(h // 34 + 2):
                cy = 17 + k * 34
                _rosette(cv, cx, cy, 12, col2)
                my = cy + 17
                cv.create_polygon(cx, my - 4, cx + 4, my, cx, my + 4, cx - 4, my, outline=col2, fill="", tags="alp")
        cv.lower("alp")

    def _mode_look(self, *_):
        """হেডারের ব্যাজ: LIVE (সত্যিই Save হবে) / TEST (Save হবে না)"""
        if self.v_dry.get():
            self.lbl_mode.config(text="● TEST", bg="#4F6D91", fg="white")
        else:
            self.lbl_mode.config(text="● LIVE", bg=UI["red"], fg="white")

    # ---------- নতুন ফিচার ----------
    def open_folder(self):
        try:
            os.startfile(DATA_DIR)
        except AttributeError:
            webbrowser.open("file://" + DATA_DIR)

    def _table_window(self, title, cols, rows):
        """সার্চসহ সাধারণ টেবিল জানালা; cols = [(শিরোনাম, প্রস্থ)]"""
        win = tk.Toplevel(self)
        win.title(title)
        win.configure(bg=UI["bg"])
        win.geometry("720x460")
        win.transient(self)
        top = tk.Frame(win, bg=UI["navy"])
        top.pack(fill="x")
        tk.Label(top, text=title, bg=UI["navy"], fg="white",
                 font=("Nirmala UI", 11, "bold")).pack(side="left", padx=12, pady=7)
        v_q = tk.StringVar(master=win)
        ttk.Entry(top, textvariable=v_q, width=24).pack(side="right", padx=10)
        tk.Label(top, text="🔎", bg=UI["navy"], fg="white").pack(side="right")
        tf = tk.Frame(win, bg=UI["bg"])
        tf.pack(fill="both", expand=True, padx=10, pady=10)
        ids = [str(i) for i in range(len(cols))]
        tv = ttk.Treeview(tf, columns=ids, show="headings")
        for i, (head, width) in zip(ids, cols):
            tv.heading(i, text=head)
            tv.column(i, width=width, anchor="w")
        vs = ttk.Scrollbar(tf, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=vs.set)
        tv.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")

        def refresh(*_):
            q = v_q.get().strip().lower()
            tv.delete(*tv.get_children())
            for r in rows:
                if not q or q in " ".join(map(str, r)).lower():
                    tv.insert("", "end", values=r)
        v_q.trace_add("write", refresh)
        refresh()
        return win

    def preview_data(self):
        """START দিলে কোন কোন রো এন্ট্রি হবে তা আগে দেখা (কিছু Save হয় না)"""
        if self.worker and self.worker.is_alive():
            return
        if not self.load_excel():
            return
        n = self._limit_n()
        if n is False:
            return
        pool = self.pool.head(n) if n else self.pool
        if pool.empty:
            _MB.showinfo("Excel", "যাচাই করার মতো রো নেই")
            return
        reject = self.current_profile().get("kind") == "reject"
        rows, total = [], 0
        for _, row in pool.iterrows():
            qty = sum((row.get("_sizes") or {}).values()) if reject else sum(row_defects(row, self.dcols).values())
            total += qty
            rows.append((int(row["_xl_row"]), rget(row, "DATE"), rget(row, "JOB NO.", "JOB", "JOB NO"),
                         rget(row, "PO NO", "PO"), rget(row, "LINE", "LINE NO"), rget(row, "COLOR"), qty))
        title = L("ডাটা প্রিভিউ", "Data preview") + f" — {len(rows)} " + L("রো", "rows") + \
            f", {L('মোট', 'total')} {total:g}"
        self._table_window(title, [(L("Excel রো", "Excel Row"), 70), (L("তারিখ", "Date"), 100), ("JOB", 110),
                                   ("PO NO", 110), (L("লাইন", "Line"), 70), (L("কালার", "Color"), 120),
                                   (L("পরিমাণ", "Qty"), 70)], rows)

    def show_history(self):
        """done_log থেকে দিন ও কাজ অনুযায়ী কয়টা এন্ট্রি Save হয়েছে"""
        cnt = {}
        if os.path.exists(DONE_LOG):
            with open(DONE_LOG, encoding="utf-8") as f:
                for line in f:
                    key, _, stamp = line.strip().partition(",")
                    if key:
                        k = (stamp[:10], key.split("|")[0])
                        cnt[k] = cnt.get(k, 0) + 1
        if not cnt:
            _MB.showinfo("হিস্টরি", "এখনো কোনো সম্পন্ন এন্ট্রি নেই")
            return
        rows = [(d, p, c) for (d, p), c in sorted(cnt.items(), reverse=True)]
        title = L("হিস্টরি", "History") + f" — {L('মোট', 'total')} {sum(cnt.values())}"
        self._table_window(title, [(L("এন্ট্রির তারিখ", "Entry date"), 180), (L("কাজ", "Job type"), 300),
                                   (L("সংখ্যা", "Count"), 120)], rows)

    def retry_failed(self):
        """শেষ রানের ব্যর্থ রো গুলো আবার চালায় (যেগুলো সম্পন্ন হয়ে গেছে সেগুলো বাদ)"""
        if self.worker and self.worker.is_alive():
            return
        lf = self.cfg.get("last_failed") or {}
        rows = set(lf.get("rows") or [])
        if not rows:
            _MB.showinfo("Retry", "আবার করার মতো ব্যর্থ রো নেই")
            return
        if lf.get("xlsx") and lf["xlsx"] != self.v_xlsx.get().strip():
            _MB.showwarning("Retry", "ব্যর্থ রো গুলো অন্য Excel ফাইলের — আগের ফাইলটি বাছুন")
            return
        if lf.get("profile") in self.cfg["profiles"] and lf["profile"] != self.v_profile.get():
            self.v_profile.set(lf["profile"])
        self.start(only_rows=rows)

    def check_excel(self):
        """Start এর আগে Excel যাচাই: দরকারি কলাম নেই / ঘর ফাঁকা কিনা"""
        if not self.load_excel():
            return
        pool = getattr(self, "pool", None)
        if pool is None or pool.empty:
            _MB.showinfo("Excel", "যাচাই করার মতো রো নেই")
            return
        prof = self.current_profile()
        req = [prof["date_column"]] if prof.get("date_column") else []
        for stp in prof.get("steps", []):
            c = stp.get("from_column")
            if c and not stp.get("optional") and c not in req:
                req.append(c)
        issues, miss = [], []
        for _, row in pool.iterrows():
            xl = int(row["_xl_row"])
            for c in req:
                try:
                    v = self.cell(row, c)
                except RuntimeError:
                    if c not in miss:
                        miss.append(c)
                    continue
                if fmt_val(v) == "":
                    issues.append((xl, c, L("ঘর ফাঁকা", "Empty cell")))
            if prof.get("kind") != "reject" and self.dcols and not row_defects(row, self.dcols):
                issues.append((xl, L("ডিফেক্ট", "Defects"), L("কোনো ডিফেক্ট সংখ্যা নেই", "No defect quantity")))
        title = L("Excel যাচাই", "Excel check")
        if not issues and not miss:
            messagebox.showinfo(title, f"✔ {len(pool)} " + L("টি রো যাচাই হয়েছে — কোনো সমস্যা নেই",
                                                            "rows checked — no problems found"))
            return
        F = "Nirmala UI"
        win = tk.Toplevel(self)
        win.title(title)
        win.configure(bg=UI["bg"])
        win.geometry("640x460")
        win.transient(self)
        hd = tk.Frame(win, bg=UI["navy"])
        hd.pack(fill="x")
        tk.Label(hd, text=f"{title} — {len(pool)} " + L("রো", "rows") + f", {len(issues)} " + L("টি নোট", "notes"),
                 bg=UI["navy"], fg="white", font=(F, 12, "bold")).pack(side="left", padx=12, pady=7)
        if miss:
            tk.Label(win, text=L("Excel এ এই কলাম নেই: ", "Missing columns: ") + ", ".join(miss),
                     bg="#F5E6E4", fg=UI["red"], anchor="w", justify="left", padx=10, pady=5, wraplength=600,
                     font=(F, 10, "bold")).pack(fill="x", padx=10, pady=(8, 0))
        tf = tk.Frame(win, bg=UI["bg"])
        tf.pack(fill="both", expand=True, padx=10, pady=8)
        tv = ttk.Treeview(tf, columns=("row", "item", "msg"), show="headings")
        for c, h_, w_ in (("row", L("Excel রো", "Excel Row"), 80), ("item", L("কলাম / বিষয়", "Column / item"), 190),
                          ("msg", L("সমস্যা", "Problem"), 280)):
            tv.heading(c, text=h_)
            tv.column(c, width=w_, anchor="w")
        for it in issues[:1000]:
            tv.insert("", "end", values=it)
        vs = ttk.Scrollbar(tf, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=vs.set)
        tv.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")
        bf = tk.Frame(win, bg=UI["bg"])
        bf.pack(fill="x", padx=10, pady=(0, 10))
        self._btn(bf, L("বন্ধ করুন", "Close"), win.destroy, UI["slate"]).pack(side="right")

    def _on_finished(self, ok, nfail, el, dry, stopped):
        """রান শেষে সারসংক্ষেপ পপআপ; ব্যর্থ থাকলে রিপোর্ট খোলার প্রস্তাব"""
        try:
            self.deiconify()
            self.lift()
        except tk.TclError:
            pass
        head = L("থামানো হয়েছে", "Stopped") if stopped else L("কাজ শেষ", "Finished")
        msg = (f"{head}  ({'TEST' if dry else 'LIVE'})\n\n✔ {L('সফল', 'Success')}: {ok}\n"
               f"✘ {L('ব্যর্থ', 'Failed')}: {nfail}\n⏱ {L('সময়', 'Time')}: {int(el // 60):02d}:{int(el % 60):02d}")
        self._play_done()
        self._done_popup(msg)

    def _play_done(self):
        """কাজ শেষের সুর (Windows); অন্য সিস্টেমে সাধারণ ঘণ্টা। আলাদা থ্রেডে, তাই উইন্ডো আটকায় না"""
        try:
            import winsound
        except ImportError:
            self.bell()
            return

        def tune():
            try:
                for freq, ms in ((523, 130), (659, 130), (784, 130), (1047, 350)):
                    winsound.Beep(freq, ms)
            except RuntimeError:
                winsound.MessageBeep()
        threading.Thread(target=tune, daemon=True).start()

    def _done_popup(self, summary):
        """রঙিন ধন্যবাদ জানালা + রানের সারসংক্ষেপ"""
        win = tk.Toplevel(self)
        win.title("DHU UPDATE AUTOMATION")
        win.configure(bg="white")
        win.resizable(False, False)
        win.transient(self)
        colors = ("#E63946", "#F77F00", "#FFB703", "#2A9D8F", "#1D8CF8", "#7B2CBF", "#D63384")

        def stripe():
            cv = tk.Canvas(win, width=460, height=10, highlightthickness=0, bg="white")
            cv.pack(fill="x")
            for i in range(21):
                cv.create_rectangle(i * 24, 0, (i + 1) * 24, 10, fill=colors[i % len(colors)], width=0)

        stripe()
        tk.Label(win, text="🎉 ✨ 🎊", bg="white", fg="#F77F00",
                 font=("Segoe UI Emoji", 24)).pack(pady=(14, 4))
        thanks = tk.Label(win, text="Thanks For Using Automation\nBy Mahi Uddin!", bg="white", fg=colors[0],
                          font=("Segoe UI", 18, "bold"))
        thanks.pack(padx=24)
        tk.Label(win, text=summary, bg="#F1F5FB", fg=UI["text"], justify="center", padx=20, pady=8,
                 font=("Nirmala UI", 10, "bold")).pack(fill="x", padx=24, pady=12)
        bf = tk.Frame(win, bg="white")
        bf.pack(pady=(0, 14))
        if os.path.exists(FAILED_FILE):
            def report():
                win.destroy()
                self.open_report()
            self._btn(bf, L("📄 ব্যর্থ রিপোর্ট", "📄 Failed report"), report, UI["red"],
                      padx=14).pack(side="left", padx=5)
        self._btn(bf, L("✔ ঠিক আছে", "✔ OK"), win.destroy, UI["green"], padx=22).pack(side="left", padx=5)
        stripe()
        win.bind("<Escape>", lambda e: win.destroy())

        def blink(i=0):          # লেখার রং ঘুরে ঘুরে বদলায়
            if win.winfo_exists():
                thanks.config(fg=colors[i % len(colors)])
                win.after(450, blink, i + 1)
        blink()
        win.update_idletasks()
        x = self.winfo_x() + (self.winfo_width() - win.winfo_reqwidth()) // 2
        y = self.winfo_y() + (self.winfo_height() - win.winfo_reqheight()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        win.attributes("-topmost", True)
        win.focus_force()

    def toggle_pin(self):
        on = not bool(self.cfg.get("pin", False))
        self.cfg["pin"] = on
        self.attributes("-topmost", on)
        self._pin_look()

    def _pin_look(self):
        on = bool(self.cfg.get("pin", False))
        self.btn_pin.config(bg="#E3C275" if on else "#2C4A73", fg="#1E3A5F" if on else "white")

    def on_close(self):
        if self._pipe_active and not messagebox.askyesno(
                "অটো রান চলছে", "অটো রান এখনো চলছে। এখন বন্ধ করলে কাজ মাঝপথে থামবে।\n\nতবুও বন্ধ করবেন?"):
            return
        try:
            self.cfg["pos"] = [self.winfo_x(), self.winfo_y()]
            save_config(self.cfg)
        except Exception:
            pass
        self.close_browser()
        self.destroy()

    def set_lang(self, code):
        global LANG
        LANG = code
        self.cfg["lang"] = code
        save_config(self.cfg)
        self.apply_lang()

    def apply_lang(self):
        for c, b in self.btn_lang.items():
            on = (c == LANG)
            b.config(bg="#E3C275" if on else "#2C4A73", fg="#1E3A5F" if on else "white")

        def walk(w):
            for ch in w.winfo_children():
                try:
                    cur = str(ch.cget("text"))
                except Exception:
                    cur = None
                if cur is not None and ch not in self.btn_lang.values():
                    if not hasattr(ch, "_bn") and re.search(r"[\u0980-\u09FF]", cur):
                        ch._bn = cur
                    if hasattr(ch, "_bn"):
                        ch.config(text=T(ch._bn))
                walk(ch)
        walk(self)

    def open_report(self):
        """ফেইল রিপোর্টের উইন্ডো: ধরন অনুযায়ী ফিল্টার, সার্চ, কারণ + সমাধান"""
        if not os.path.exists(FAILED_FILE):
            _MB.showinfo("Report", "ব্যর্থ তালিকা নেই (সব সফল)")
            return
        try:
            with open(FAILED_FILE, encoding="utf-8-sig", newline="") as f:
                rd = [r for r in csv.reader(f)]
            head, data = (rd[0] if rd else []), [r for r in rd[1:] if len(r) >= 10]
        except Exception as e:
            _MB.showerror("Report", str(e))
            return
        if not data:
            _MB.showinfo("Report", "ব্যর্থ তালিকা নেই (সব সফল)")
            return

        BG, F = UI["bg"], "Nirmala UI"
        win = tk.Toplevel(self)
        win.title(L("ব্যর্থ রিপোর্ট", "Failed Report"))
        win.configure(bg=BG)
        win.geometry("960x660")
        win.minsize(780, 540)
        win.transient(self)

        # --- হেডার ---
        hd = tk.Frame(win, bg="#1E3A5F")
        hd.pack(fill="x")
        tk.Label(hd, text=f"✘ {len(data)} " + L("টি এন্ট্রি ব্যর্থ", "entries failed"), bg="#1E3A5F",
                 fg="white", font=(F, 14, "bold")).pack(side="left", padx=14, pady=8)
        tk.Label(hd, text=L("তালিকা থেকে একটি সারি বেছে নিন — নিচে কারণ ও সমাধান দেখাবে",
                            "Pick a row — the reason and fix are shown below"),
                 bg="#1E3A5F", fg="#C5D3E3", font=(F, 9)).pack(side="left", padx=4)

        state = {"type": None}
        chip_w = {}

        def restyle():
            for t, b in chip_w.items():
                b.config(relief="solid" if state["type"] == t else "flat")

        def set_type(t):
            state["type"] = t
            restyle()
            refresh()

        # --- ফিল্টার চিপ (ক্লিক করলে শুধু ওই ধরন দেখায়) ---
        chips = tk.Frame(win, bg=BG)
        chips.pack(fill="x", padx=10, pady=(8, 2))
        cnt = {}
        for r in data:
            cnt[r[7]] = cnt.get(r[7], 0) + 1

        def mk_chip(text, t, col):
            b = tk.Label(chips, text=text, bg=col, fg="#111827", padx=10, pady=3, cursor="hand2",
                         font=(F, 9, "bold"), bd=2, relief="flat")
            b.pack(side="left", padx=3, pady=2)
            b.bind("<Button-1>", lambda _e, t=t: set_type(t))
            chip_w[t] = b

        mk_chip(f"{L('সব', 'All')} ({len(data)})", None, "#E2E8F0")
        for name, c in sorted(cnt.items(), key=lambda x: -x[1]):
            mk_chip(f"{_ICON[type_key(name)]} {name}: {c}", name, type_color(name))

        # --- সার্চ ---
        sf = tk.Frame(win, bg=BG)
        sf.pack(fill="x", padx=12, pady=(2, 4))
        tk.Label(sf, text="🔎", bg=BG).pack(side="left")
        v_q = tk.StringVar()
        ttk.Entry(sf, textvariable=v_q, width=32).pack(side="left", padx=4)
        tk.Label(sf, text=L("PO / রো / লাইন / কালার লিখে খুঁজুন", "Search PO / row / line / color"),
                 bg=BG, fg="#9CA3AF", font=(F, 8)).pack(side="left", padx=4)
        lbl_n = tk.Label(sf, bg=BG, fg="#6B7280", font=(F, 9, "bold"))
        lbl_n.pack(side="right")

        # --- তালিকা ---
        sty = ttk.Style(win)
        sty.configure("Rep.Treeview", rowheight=26, font=(F, 9))
        sty.configure("Rep.Treeview.Heading", font=(F, 9, "bold"))
        cols = ("sl", "row", "date", "po", "line", "color", "type")
        heads = (L("ক্রম", "SL"), L("Excel রো", "Excel Row"), L("তারিখ", "Date"), "PO NO",
                 L("লাইন", "Line"), L("কালার", "Color"), L("সমস্যার ধরন", "Problem type"))
        wid = (45, 75, 90, 120, 80, 110, 210)
        tf = tk.Frame(win, bg=BG)
        tf.pack(fill="both", expand=True, padx=10)
        tv = ttk.Treeview(tf, columns=cols, show="headings", height=10, style="Rep.Treeview")
        for c, h, w in zip(cols, heads, wid):
            tv.heading(c, text=h)
            tv.column(c, width=w, anchor="w")
        for name in cnt:
            tv.tag_configure(name, background=type_color(name))
        vs = ttk.Scrollbar(tf, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=vs.set)
        tv.pack(side="left", fill="both", expand=True)
        vs.pack(side="right", fill="y")

        # --- বিস্তারিত কার্ড: কী হয়েছে + কী করবেন ---
        det = tk.Frame(win, bg="white", highlightbackground="#E5E7EB", highlightthickness=1)
        det.pack(fill="x", padx=12, pady=8)
        strip = tk.Frame(det, width=8, bg="#9CA3AF")
        strip.pack(side="left", fill="y")
        body = tk.Frame(det, bg="white")
        body.pack(side="left", fill="both", expand=True, padx=10, pady=6)
        l_title = tk.Label(body, anchor="w", bg="white", font=(F, 11, "bold"))
        l_info = tk.Label(body, anchor="w", bg="white", fg="#6B7280", font=(F, 9))
        l_what = tk.Label(body, anchor="w", justify="left", bg="white", font=(F, 10), wraplength=860)
        l_tip = tk.Label(body, anchor="w", justify="left", bg="#EEF4F0", fg="#2E5E48", padx=8, pady=5,
                         font=(F, 10, "bold"), wraplength=860)
        l_title.pack(fill="x")
        l_info.pack(fill="x", pady=(0, 4))
        l_what.pack(fill="x", pady=(0, 4))
        l_tip.pack(fill="x")
        body.bind("<Configure>", lambda e: [l.config(wraplength=max(300, e.width - 24)) for l in (l_what, l_tip)])

        def show(_e=None):
            sel = tv.selection()
            if not sel:
                for l in (l_title, l_info, l_what, l_tip):
                    l.config(text="")
                strip.config(bg="#9CA3AF")
                return
            r = data[int(sel[0])]
            k = type_key(r[7])
            strip.config(bg=_STRONG[k])
            l_title.config(text=f"{_ICON[k]} {r[7]}", fg=_STRONG[k])
            l_info.config(text=f"Excel {L('রো', 'row')} {r[1]}   •   {L('তারিখ', 'Date')} {r[2]}   •   JOB {r[3]}"
                               f"   •   PO {r[4]}   •   {L('লাইন', 'Line')} {r[5]}   •   {L('কালার', 'Color')} {r[6]}")
            l_what.config(text="❓ " + L("কী হয়েছে: ", "What happened: ") + r[8])
            l_tip.config(text="✅ " + L("কী করবেন: ", "What to do: ") + r[9])

        def refresh(*_):
            q = v_q.get().strip().lower()
            tv.delete(*tv.get_children())
            n = 0
            for i, r in enumerate(data):
                if state["type"] and r[7] != state["type"]:
                    continue
                if q and q not in " ".join(r).lower():
                    continue
                tv.insert("", "end", iid=str(i), values=(r[0], r[1], r[2], r[4], r[5], r[6], r[7]), tags=(r[7],))
                n += 1
            lbl_n.config(text=f"{n} / {len(data)}")
            kids = tv.get_children()
            if kids:
                tv.selection_set(kids[0])
            show()

        tv.bind("<<TreeviewSelect>>", show)
        v_q.trace_add("write", refresh)
        restyle()
        refresh()

        # --- বাটন ---
        def open_file(p):
            try:
                os.startfile(p)
            except AttributeError:
                webbrowser.open("file://" + p)

        def copy_po():
            sel = tv.selection()
            if sel:
                win.clipboard_clear()
                win.clipboard_append(data[int(sel[0])][4])
                self.say("PO কপি হয়েছে: " + data[int(sel[0])][4])

        def copy_all():
            win.clipboard_clear()
            win.clipboard_append("\n".join("\t".join(r) for r in ([head] if head else []) + data))
            self.say("সব ব্যর্থ তালিকা কপি হয়েছে (Excel এ Paste করুন)")

        bf = tk.Frame(win, bg=BG)
        bf.pack(fill="x", padx=10, pady=(0, 10))
        self._btn(bf, L("📄 CSV খুলুন", "📄 Open CSV"), lambda: open_file(FAILED_FILE), UI["slate"]).pack(side="left", padx=3)
        self._btn(bf, L("📋 PO কপি", "📋 Copy PO"), copy_po, UI["slate"]).pack(side="left", padx=3)
        self._btn(bf, L("📋 সব কপি", "📋 Copy all"), copy_all, UI["slate"]).pack(side="left", padx=3)
        self._btn(bf, L("বন্ধ করুন", "Close"), win.destroy, UI["slate"]).pack(side="right", padx=3)

    def _cards(self, **values):
        for key, v in values.items():
            self.card_num[key].config(text=str(v))

    def _set_count(self, bn):
        self.lbl_count._bn = bn
        self.lbl_count.config(text=T(bn))

    # ---------- util ----------
    def say(self, msg):
        if msg.startswith("  "):   # খুঁটিনাটি লাইন লগে দেখানো হয় না
            return
        line = f"[{dt.datetime.now():%H:%M:%S}] {T(msg)}"
        self.q.put(("log", line))
        fh = getattr(self, "_plog", None)             # অটো রানের দৈনিক লগ ফাইল
        if fh:
            try:
                fh.write(f"[{dt.datetime.now():%Y-%m-%d %H:%M:%S}] {msg}\n")
                fh.flush()
            except (OSError, ValueError):
                pass

    def _pump(self):
        try:
            while True:
                kind, data = self.q.get_nowait()
                if kind == "log":
                    self.log_hint.place_forget()
                    self.log.configure(state="normal")
                    tag = "ok" if "✔" in data else "err" if "✘" in data else "warn" if "⚠" in data else ""
                    self.log.insert("end", data + "\n", tag)
                    self.log.see("end")
                    self.log.configure(state="disabled")
                elif kind == "prog":
                    self.prog["maximum"], self.prog["value"] = data[1], data[0]
                    self._cards(total=data[1], left=data[1] - data[0])
                    el = time.time() - getattr(self, "_t0", time.time())
                    if data[0] >= data[1]:
                        txt = f"{data[0]} / {data[1]}   ✔ {int(el // 60):02d}:{int(el % 60):02d}"
                    else:
                        eta = el / max(data[0], 1) * (data[1] - data[0])
                        txt = f"{data[0]} / {data[1]}   ⏱ ETA {int(eta // 60):02d}:{int(eta % 60):02d}"
                    pct = int(data[0] * 100 / max(data[1], 1))
                    self.lbl_prog.config(text=f"{pct}%   {txt}")
                    self.title(f"{pct}% — DHU UPDATE AUTOMATION")
                elif kind == "stat":
                    self.lbl_stat.config(text=f"✔ {data[0]}   ✘ {data[1]}")
                    self._cards(ok=data[0], fail=data[1])
                elif kind == "done":
                    self.title("DHU UPDATE AUTOMATION")
                    self._on_finished(*data)
                elif kind == "done_auto":                  # অটো রানের একটি ধাপ শেষ — পপআপ নয়
                    self.title("DHU UPDATE AUTOMATION")
                elif kind == "call":                       # অন্য থ্রেডের অনুরোধ: মূল থ্রেডে চালাও
                    fn, box, ev = data
                    try:
                        box["val"] = fn()
                    except Exception as e:
                        box["exc"] = e
                    finally:
                        ev.set()
                elif kind == "gs_done":                    # 🔄 Google Sheet Update শেষ
                    self.schedule_load()
                    mark = {"ok": "✔", "nodata": "⚠"}
                    txt = "\n\n".join(f"{mark.get(st, '✘')} {lb}: {msg[:300]}" for lb, st, msg in data)
                    self.after(50, lambda t=txt: _MB.showinfo("Google Sheet Update", t))
                elif kind == "pipe_done":                  # ⏰ পুরো অটো রান শেষ
                    summary, trigger, ok_all = data
                    self._restore_ui()
                    self._update_sched_label()
                    if self.auto_cli:
                        self.after(2000, self._quit_auto)
                    elif ok_all is not None:
                        self._play_done()
                        self._done_popup(self._pipe_summary_text(summary, ok_all))
        except queue.Empty:
            pass
        self.after(150, self._pump)

    def current_profile(self):
        return self.cfg["profiles"][self.v_profile.get()]

    def edit_mapping(self):
        save_config(self.cfg)
        try:
            os.startfile(CONFIG_FILE)  # Windows Notepad
        except AttributeError:
            _MB.showinfo("Mapping", f"এই ফাইল এডিট করুন:\n{CONFIG_FILE}")
        _MB.showinfo("Mapping", "ফাইল এডিট করে Save করার পর টুল আবার চালু করুন।")

    # ---------- browser ----------
    def _need_browser(self):
        if self.drv is None:
            _MB.showwarning("Browser", "আগে 'Login' চাপুন")
            return False
        return True

    def _remember_toggle(self):
        self.cfg["remember_pass"] = bool(self.v_remember.get())
        save_config(self.cfg)
        if not self.v_remember.get():
            save_password("")             # টিক তুললেই সেভ করা পাসওয়ার্ড মুছে যায়

    def do_login(self):
        pwd = self.v_pass.get()
        if not pwd:
            _MB.showwarning("Password", "Password দিন")
            return
        self.cfg["username"] = self.v_user.get().strip()
        threading.Thread(target=self._login_thread, args=(pwd,), daemon=True).start()

    def _login_thread(self, pwd):
        try:
            if self.drv is None:
                idx, n = getattr(self._tl, "idx", 0), getattr(self._tl, "n", 1)
                opts = webdriver.ChromeOptions()
                hide = getattr(self, "_hide", False)
                if hide:                      # পর্দায় দেখা যাবে না, পেছনে কাজ করবে
                    opts.add_argument("--headless=new")
                    opts.add_argument("--window-size=1920,1080")
                elif n == 1:
                    opts.add_argument("--start-maximized")
                local_drv = os.path.join(APP_DIR, "chromedriver.exe")   # অফলাইনে চাইলে EXE এর পাশে রাখুন
                kw = {"service": Service(local_drv)} if os.path.exists(local_drv) else {}
                self.drv = webdriver.Chrome(options=opts, **kw)
                self.drvs[idx] = self.drv
                if n > 1 and not hide:        # ব্রাউজারগুলো পাশাপাশি সাজানো
                    sw, sh = getattr(self, "_screen", (1920, 1080))
                    w = sw // n
                    self.drv.set_window_rect(x=idx * w, y=0, width=w, height=sh - 40)
            d = self.drv
            d.get(self.cfg["base_url"])
            time.sleep(1.5)
            lg = self.cfg.get("login", {})
            d.switch_to.default_content()
            pw = locate(d, lg["password"]) if lg.get("password") else \
                _search(d, By.CSS_SELECTOR, "input[type=password]")
            if pw is None:
                self.say("Login ফর্ম পাওয়া যায়নি — হয়তো আগেই login আছে।")
                return True
            if lg.get("user"):
                us = locate(d, lg["user"])
            else:
                us = pw.find_element(By.XPATH, "preceding::input[@type='text' or not(@type)][1]")
            us.clear(); us.send_keys(self.cfg["username"])
            pw.clear(); pw.send_keys(pwd); pw.send_keys(Keys.ENTER)
            time.sleep(2)
            self.say("Login সম্পন্ন।")
            return True
        except Exception as e:
            self.say(f"✘ Login ত্রুটি: {e}")
            return False

    def do_open_menu(self):
        if not self._need_browser():
            return
        threading.Thread(target=self._open_menu_thread, daemon=True).start()

    def _open_menu_thread(self):
        try:
            self.open_entry_page()
            self.say("পেজ খোলা হয়েছে।")
        except Exception as e:
            self.say(f"পেজ খোলা যায়নি: {e}")

    def open_entry_page(self):
        d = self.drv
        try:
            own_menu = self.current_profile().get("menu_text")   # যেমন Finishing Reject = 'Poly Entry'
        except Exception:
            own_menu = None
        menu = own_menu or self.cfg["menu_text"]
        if self.cfg.get("page_url") and not own_menu:
            d.get(self.cfg["page_url"])
        else:
            d.get(self.cfg["base_url"])
            time.sleep(1.5)
            link = locate(d, {"by": "xpath",
                              "value": f"//a[contains(normalize-space(.),'{menu}')]"})
            href = link.get_attribute("href")
            if href and not href.startswith("javascript"):
                d.get(href)  # লুকানো মেনু হলেও সরাসরি ঠিকানায় যায়
            else:
                d.execute_script("arguments[0].click();", link)
        time.sleep(2)

    def do_inspect(self):
        if not self._need_browser():
            return
        try:
            n = inspect_page(self.drv)
            self.say(f"Inspect: {n} টি এলিমেন্ট → {INSPECT_FILE}")
            _MB.showinfo("Inspect", f"{n} টি ফিল্ড পাওয়া গেছে।\nফাইল: {INSPECT_FILE}")
        except Exception as e:
            _MB.showerror("Inspect", str(e))

    def close_browser(self):
        for d in list(self.drvs.values()):
            try:
                d.quit()
            except Exception:
                pass
        self.drvs.clear()

    # ---------- excel ----------
    def pick_excel(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xlsm *.xls")])
        if p:
            self.v_xlsx.set(p)

    # ---------- তারিখ বাছাই ----------
    def _date_counts(self):
        """ক্যালেন্ডারের জন্য: কোন তারিখে কয়টা রো এখনো এন্ট্রি বাকি"""
        path = self.v_xlsx.get().strip()
        if not path or not os.path.exists(path) or not self.load_excel(silent=True):
            return {}
        done, out = self.done_set(), {}
        prof = self.current_profile()
        for _, row in self.df.iterrows():
            d = row[prof["date_column"]]
            if pd.notna(d) and self.row_key(row["_xl_row"]) not in done:
                n = self._row_pieces(row, prof) if prof.get("kind") == "reject" else 1
                out[d.date()] = out.get(d.date(), 0) + n
        return out

    def _row_pieces(self, row, prof):
        """Reject প্রোফাইলে একটা রো এর পিস সংখ্যা (REJECTION QTY)"""
        q = pd.to_numeric(row.get(prof.get("reject_total_column", "REJECTION QTY")), errors="coerce")
        return 0 if pd.isna(q) else int(q)

    def _pieces(self, df, prof):
        return sum(self._row_pieces(r, prof) for _, r in df.iterrows())

    def _count_unit(self):
        try:
            if self.current_profile().get("kind") == "reject":
                return L("বাকি পিস", "pending pcs")
        except Exception:
            pass
        return L("বাকি এন্ট্রি", "pending")

    def _msg(self, kind, title, msg):
        if getattr(self, "_silent", False):      # নিজে-নিজে লোডে পপআপ নয়, শুধু লগে
            self.say("⚠ " + msg.splitlines()[0])
        else:
            getattr(_MB, kind)(title, msg)

    def schedule_load(self, *_):
        """সেটিং বদলালে ০.৬ সেকেন্ড পরে নিজে ডাটা লোড (বারবার বদলালে শেষটাই)"""
        if getattr(self, "_auto_id", None):
            try:
                self.after_cancel(self._auto_id)
            except Exception:
                pass
        path = self.v_xlsx.get().strip()
        if path and os.path.exists(path):
            self._auto_id = self.after(600, lambda: self.load_excel(silent=True))

    def load_excel(self, silent=False):
        self._silent = silent
        path = self.v_xlsx.get().strip()
        if not path:
            self._msg("showwarning", "Excel", "আগে Excel ফাইল বাছুন")
            return False
        try:
            mt = os.path.getmtime(path)
            if getattr(self, "_ckey", None) != (path, self.v_profile.get(), mt):
                # ভুল 'কোন কাজ' বাছা থাকলে (শীট না মিললে) নিজেই ঠিক কাজটা বেছে নেয়
                names = pd.ExcelFile(path).sheet_names
                if self.current_profile().get("sheet") not in names:
                    for pn, pv in self.cfg["profiles"].items():
                        if pv.get("sheet") in names:
                            self.v_profile.set(pn)
                            self.say(f"Excel এ '{pv['sheet']}' শীট আছে → 'কোন কাজ' = {pn} করা হলো")
                            break
                    else:
                        self._msg("showerror", "Excel", "এই Excel এ কোনো পরিচিত শীট নেই।\nআছে: " + ", ".join(names))
                        return False
                prof = self.current_profile()
                self.df = load_sheet(path, prof)       # ভারী কাজ — ক্যাশ থাকে, শুধু ফাইল/কাজ বদলালে আবার
                self.dcols = [] if prof.get("kind") == "reject" else defect_columns(self.df, prof)
                self._ckey = (path, self.v_profile.get(), mt)
            prof = self.current_profile()
            self.cfg["last_xlsx"], self.cfg["last_profile"] = path, self.v_profile.get()
            save_config(self.cfg)
        except Exception as e:
            self._msg("showerror", "Excel", str(e))
            return False
        df, dcol = self.df.copy(), prof["date_column"]
        d1, d2 = self.rng.get()
        df = df[(df[dcol] >= pd.Timestamp(d1)) & (df[dcol] < pd.Timestamp(d2) + pd.Timedelta(days=1))]
        done = self.done_set()
        before = len(df)
        if before == 0 and prof.get("kind") == "reject":
            self._hint_other_profile(path, prof, d1, d2)
        df = df[~df["_xl_row"].apply(lambda r: self.row_key(r) in done)]
        remaining = len(df)
        self.pool = df                      # সীমা (limit) ছাড়া পুরো তালিকা
        self._cnt = (len(self.df), before, remaining)
        self._refresh_count()
        return True

    def _hint_other_profile(self, path, prof, d1, d2):
        """এই 'কোন কাজ' এ তারিখে রো নেই, কিন্তু একই শীটের অন্য কাজে (যেমন Sewing ↔ Finishing) আছে কিনা দেখে লগে জানায়"""
        try:
            for pn, pv in self.cfg["profiles"].items():
                if pn == self.v_profile.get() or pv.get("kind") != "reject" or pv.get("sheet") != prof.get("sheet"):
                    continue
                o = load_sheet(path, pv)
                dc = pv["date_column"]
                n = int(((o[dc] >= pd.Timestamp(d1)) & (o[dc] < pd.Timestamp(d2) + pd.Timedelta(days=1))).sum())
                if n:
                    sec = prof.get("section_filter", "")
                    self.say(f"⚠ '{self.v_profile.get()}' ({sec}) এ এই তারিখে রো নেই, কিন্তু '{pn}' "
                             f"({pv.get('section_filter', '')}) এ {n} টি আছে — 'কোন কাজ' বদলে '{pn}' বাছুন")
        except Exception:
            pass

    def _limit_n(self):
        """'কয়টা এন্ট্রি দিবে' ঘর: খালি = None (সব), সংখ্যা = n, ভুল হলে False"""
        lim = self.v_limit.get().strip()
        if not lim or lim in ("সব", "all", "All", "ALL", "0"):
            return None
        try:
            n = int(lim)
            if n < 1:
                raise ValueError
            return n
        except ValueError:
            _MB.showerror("এন্ট্রি সংখ্যা", "সংখ্যা দিন (যেমন 4) অথবা সব এন্ট্রির জন্য খালি রাখুন")
            return False

    def _refresh_count(self, *_):
        if getattr(self, "pool", None) is None:
            return
        try:
            n = int(self.v_limit.get().strip() or 0)
        except ValueError:
            n = 0
        run = min(n, len(self.pool)) if n > 0 else len(self.pool)
        tot, before, rem = self._cnt
        if not (self.worker and self.worker.is_alive()):
            self._cards(total=run, ok=0, fail=0, left=run)
        txt = f"মোট {tot} | তারিখ অনুযায়ী {before} | বাকি {rem} | এবার দিবে {run}"
        try:
            prof = self.current_profile()
            if prof.get("kind") == "reject":       # রো এর পাশে মোট পিস
                txt += f" রো ({self._pieces(self.pool.head(run), prof)} পিস)"
        except Exception:
            pass
        self._set_count(txt)

    def do_clear(self):
        """লগ, প্রোগ্রেস ও কাউন্টার মুছে নতুন করে (ডাটা/তারিখ থাকে)"""
        self.log.configure(state="normal"); self.log.delete("1.0", "end"); self.log.configure(state="disabled")
        self.log_hint.place(relx=0.5, rely=0.5, anchor="center")
        self.prog["value"] = 0
        self.lbl_prog.config(text="0 / 0")
        self.lbl_stat.config(text="✔ 0   ✘ 0")
        self._cards(total=0, ok=0, fail=0, left=0)
        if not (self.worker and self.worker.is_alive()):
            self.v_limit.set("")

    def done_set(self):
        """'সম্পন্ন' হিস্ট্রি ব্যবহার বন্ধ (ডিফল্ট): একই রো বারবার আপডেট করা যায়।
        আগের মতো চাইলে erp_config.json এ "use_done_log": true দিন।"""
        # Rejection rows are always tracked so selecting the same date again
        # skips rows that were already saved. DHU remains opt-in.
        track_done = self.cfg.get("use_done_log", False)
        try:
            track_done = track_done or self.current_profile().get("kind") == "reject"
        except (AttributeError, KeyError):
            pass
        return load_done() if track_done else set()

    def row_key(self, xl_row):
        name = self.current_profile().get("done_name", self.v_profile.get())
        return f"{name}|{int(xl_row)}"

    def clear_done(self):
        if _MB.askyesno("Done-log", "সব 'সম্পন্ন' রেকর্ড মুছবেন? (আবার এন্ট্রি হতে পারে)"):
            if os.path.exists(DONE_LOG):
                os.remove(DONE_LOG)

    # ================= Google Sheet Update (Excel VBA) + অটো শিডিউল =================
    def _call_main(self, fn):
        """অন্য থ্রেড থেকে Tk এর মূল থ্রেডে ফাংশন চালিয়ে ফলাফল ফেরত আনে (Tk শুধু মূল থ্রেডে নিরাপদ)"""
        box, ev = {}, threading.Event()
        self.q.put(("call", (fn, box, ev)))
        ev.wait()
        if "exc" in box:
            raise box["exc"]
        return box.get("val")

    def auto_cfg(self):
        return auto_settings(self.cfg)

    def _save_auto(self, a):
        self.cfg["auto"] = a
        save_config(self.cfg)

    def _guess_workbooks(self):
        """DHU / Rejection Excel এর পথ ফাঁকা থাকলে প্রধান উইন্ডোর বাছা Excel দেখে অনুমান করে"""
        a = self.auto_cfg()
        p = self.v_xlsx.get().strip()
        if p and os.path.exists(p) and (not a["dhu_xlsx"] or not a["reject_xlsx"]):
            try:
                names = pd.ExcelFile(p).sheet_names
            except Exception:
                names = []
            prof = self.cfg["profiles"]
            if prof["Sewing DHU"]["sheet"] in names and not a["dhu_xlsx"]:
                a["dhu_xlsx"] = p
            if prof["Sewing Reject Entry"]["sheet"] in names and not a["reject_xlsx"]:
                a["reject_xlsx"] = p
        return a

    def _busy(self):
        return bool(getattr(self, "_pipe_active", False) or getattr(self, "_gs_busy", False)
                    or (self.worker and self.worker.is_alive()))

    def google_update_click(self):
        if self._busy():
            _MB.showinfo("Google Sheet", "অন্য একটি কাজ চলছে — শেষ হলে আবার চাপুন")
            return
        GoogleUpdateDialog(self, self._guess_workbooks())

    def open_scheduler(self):
        w = getattr(self, "_auto_win", None)
        if w is not None and w.winfo_exists():
            w.lift()
            return
        self._auto_win = AutoWindow(self)

    def _gs_start(self, jobs, rng):
        self._gs_busy = True
        self.say(f"🔄 Google Sheet Update শুরু — {len(jobs)} টি Excel"
                 + (f", {rng[0]:%d-%b-%Y} → {rng[1]:%d-%b-%Y}" if rng else ", সব তারিখ"))
        threading.Thread(target=self._gs_thread, args=(jobs, rng), daemon=True).start()

    def _gs_thread(self, jobs, rng):
        res = []
        try:
            for label, path in jobs:
                st, msg = self._gs_one(label, path, rng, self.auto_cfg()["excel_timeout_min"], interactive=True)
                res.append((label, st, msg))
        except Exception as e:
            res.append(("Google Sheet Update", "error", str(e)))
        finally:
            self._gs_busy = False
            self.q.put(("gs_done", res))

    def _gs_one(self, label, path, rng, timeout_min, interactive=False):
        """একটি Excel এ VBA চালায়। নেটওয়ার্ক সমস্যা হলে ৬০ সেকেন্ড পর আবার (সর্বোচ্চ ৩ বার)"""
        d_from, d_to = rng if rng else (None, None)
        self.say(f"🔄 {label}: Google Sheet থেকে আপডেট হচ্ছে… ({os.path.basename(path)})")
        st, msg = "error", "চালানো যায়নি"
        for attempt in range(1, 4):
            st, msg = run_excel_macro(path, d_from, d_to, timeout_min, self.say)
            if st == "nomacro":
                if not interactive:
                    msg += "  → ⏰ অটো শিডিউল উইন্ডোর '🔧 VBA প্যাচ' বাটন চালান"
                    break
                if not self._call_main(lambda: messagebox.askyesno(
                        "VBA", f"{label} এর VBA তে পপআপ-বিহীন Auto এন্ট্রি নেই।\n"
                               "এখনই বসাব? (আগে ফাইলের ব্যাকআপ রাখা হবে)")):
                    break
                pst, pmsg = install_vba_patch(path)
                self.say(f"{'✔' if pst == 'ok' else '✘'} {label}: {pmsg}")
                if pst != "ok":
                    st, msg = "error", f"{msg}\n\n[প্যাচ ব্যর্থ] {pmsg}"
                    break
                continue
            if st == "error" and attempt < 3 and re.search(r"download|timeout|timed out|HTTP|network|সার্ভার", msg, re.I):
                self.say(f"⚠ {label}: নেটওয়ার্ক সমস্যা — ৬০ সেকেন্ড পর আবার চেষ্টা ({attempt}/3)")
                time.sleep(60)
                continue
            break
        self.say(f"{ {'ok': '✔', 'nodata': '⚠'}.get(st, '✘') } {label}: {msg}")
        return st, msg

    # ---------- অটো শিডিউল ----------
    def _auto_due(self, now):
        a = self.auto_cfg()
        if not a["enabled"] or now.weekday() not in a["days"] or lock_held():
            return False
        try:
            hh, mm = (int(x) for x in a["time"].split(":"))
        except ValueError:
            return False
        sched = now.replace(hour=hh, minute=mm, second=0, microsecond=0)
        if now < sched or now - sched > dt.timedelta(hours=float(a["catchup_hours"])):
            return False
        st = load_state()
        if st.get("date") == now.date().isoformat():
            if st.get("ok") or st.get("running"):
                return False
            if st.get("attempts", 0) >= int(a["max_attempts"]):
                return False
            if time.time() - st.get("ts", 0) < float(a["retry_gap_min"]) * 60:
                return False
        return True

    def _sched_tick(self):
        try:
            if not self.auto_cli and not self._busy() and self._auto_due(dt.datetime.now()):
                self.run_pipeline("schedule")
            self._update_sched_label()
        except Exception as e:
            self.say(f"⚠ শিডিউল ত্রুটি: {e}")
        self.after(20000, self._sched_tick)

    def _next_run_text(self, a, now, st):
        try:
            hh, mm = (int(x) for x in a["time"].split(":"))
        except ValueError:
            return "—"
        for off in range(8):
            day = now.date() + dt.timedelta(days=off)
            if day.weekday() not in a["days"]:
                continue
            if off == 0 and st.get("date") == day.isoformat() and st.get("ok"):
                continue
            sched = dt.datetime.combine(day, dt.time(hh, mm))
            if sched + dt.timedelta(hours=float(a["catchup_hours"])) < now:
                continue
            return ("আজ" if off == 0 else "কাল" if off == 1 else f"{day:%a %d %b}") + f" {a['time']}"
        return "—"

    def _update_sched_label(self):
        if not hasattr(self, "lbl_sched"):
            return
        a, st, now = self.auto_cfg(), load_state(), dt.datetime.now()
        if self._pipe_active:
            txt = "⏰ অটো রান চলছে…"
        elif not a["enabled"]:
            txt = "⏰ অটো শিডিউল বন্ধ"
        else:
            txt = f"⏰ অটো চালু — পরের রান: {self._next_run_text(a, now, st)}"
            if st.get("date") == now.date().isoformat() and not st.get("running"):
                txt += "   |   আজ: " + ("✔ সম্পন্ন" if st.get("ok") else "⚠ সমস্যা হয়েছে (লগ দেখুন)")
        self.lbl_sched.config(text=txt)

    def _notify(self, trigger, title, msg):
        if trigger == "manual":
            _MB.showwarning(title, msg)
        else:
            self.say("⚠ " + msg)

    def run_pipeline(self, trigger="manual"):
        """Google Update → DHU → Sewing Reject → Finishing Reject — সবটা একটানা, কোনো পপআপ ছাড়া"""
        if self._busy():
            self._notify(trigger, "অটো রান", "অন্য একটি কাজ চলছে — শেষ হলে আবার চেষ্টা করুন")
            return False
        a = self.auto_cfg()
        if not self.v_pass.get():
            self._notify(trigger, "Password", "ERP Password নেই — প্রধান উইন্ডোতে Password দিয়ে 'মনে রাখো' অন রেখে একবার START/Login করুন")
            return False
        if not any(a["steps"].values()):
            self._notify(trigger, "অটো রান", "কোনো ধাপ বাছা নেই")
            return False
        self._snap = (self.v_xlsx.get(), self.v_profile.get(), self.rng.get(), bool(self.v_dry.get()),
                      bool(self.v_hide.get()), self.v_limit.get())
        self.stop_ev.clear()
        self.pause_ev.clear()
        self._pipe_active = True
        AUTO["on"], AUTO["log"], AUTO["notes"] = True, self.say, []     # অটো চলাকালীন পপআপ বন্ধ
        self._update_sched_label()
        threading.Thread(target=self._pipeline_thread, args=(trigger,), daemon=True).start()
        return True

    def _restore_ui(self):
        snap = getattr(self, "_snap", None)
        if not snap:
            return
        try:
            self.v_dry.set(snap[3])
            self.v_hide.set(snap[4])
            self.cfg["hide_browser"] = snap[4]
            self.v_limit.set(snap[5])
            self.v_profile.set(snap[1])
            self.v_xlsx.set(snap[0])
            self.rng.set(*snap[2])
        except Exception:
            pass
        self._snap = None

    def _erp_not_started(self, label):
        notes = list(AUTO["notes"])
        hard = [n for n in notes if n[0] == "showerror" or n[1] in ("Password", "ERP URL", "Sewing Company", "Excel")]
        if hard:
            text = hard[-1][2].splitlines()[0]
            self.say(f"✘ {label}: {text}")
            return "error", text
        text = "এই তারিখে এন্ট্রি দেওয়ার মতো রো নেই"
        self.say(f"⚠ {label}: {text}")
        return "skipped", text

    def _erp_stage(self, label, prof_name, xlsx, d1, d2, a):
        """একটি ERP ধাপ: সেটিং বসিয়ে START চাপার মতো করে চালায়, শেষ হওয়া পর্যন্ত অপেক্ষা করে"""
        AUTO["notes"].clear()

        def setup(rows=None):
            self.v_xlsx.set(xlsx)
            self.v_profile.set(prof_name)
            self.rng.set(d1, d2)
            self.v_limit.set("")
            self.v_dry.set(bool(a["dry"]))
            self.v_hide.set(bool(a["hide"]))
            self._pipe_call = True
            try:
                return bool(self.start(only_rows=rows))
            finally:
                self._pipe_call = False

        self.say(f"▶ {label}: {d1:%d-%b-%Y} → {d2:%d-%b-%Y}")
        if not self._call_main(setup):
            return self._erp_not_started(label)
        self.worker.join()
        ok, nfail, _el, _dry, stopped = self._last_run
        msg = f"সফল {ok}, ব্যর্থ {nfail}"
        if stopped or self.stop_ev.is_set():
            return "aborted", msg + " (থামানো হয়েছে)"
        if nfail and a["retry_failed"]:
            rows = set((self.cfg.get("last_failed") or {}).get("rows") or [])
            if rows:
                self.say(f"🔁 {label}: {len(rows)} টি রো আবার চেষ্টা হচ্ছে")
                AUTO["notes"].clear()
                if self._call_main(lambda: setup(rows)):
                    self.worker.join()
                    ok2, nfail2, _e, _d, stopped2 = self._last_run
                    msg += f" → আবার চেষ্টায় সফল {ok2}, ব্যর্থ {nfail2}"
                    nfail = nfail2
                    if stopped2:
                        return "aborted", msg + " (থামানো হয়েছে)"
        return ("partial" if nfail else "ok"), msg

    def _pipeline_thread(self, trigger):
        a = self.auto_cfg()
        today = dt.date.today()
        summary, hard_fail, aborted = [], False, False
        if not acquire_lock():
            self.say("⚠ আরেকটা অটো রান আগে থেকেই চলছে (lock ফাইল আছে) — এবার বাদ")
            AUTO["on"] = False
            self._pipe_active = False
            self.q.put(("pipe_done", (summary, trigger, None)))
            return
        try:
            os.makedirs(AUTO_LOG_DIR, exist_ok=True)
            self._plog = open(os.path.join(AUTO_LOG_DIR, f"auto_{today:%Y-%m-%d}.log"), "a", encoding="utf-8")
        except OSError:
            self._plog = None
        keep_awake(True)
        st0 = load_state()
        attempts = st0.get("attempts", 0) + 1 if st0.get("date") == today.isoformat() else 1
        save_state({"date": today.isoformat(), "attempts": attempts, "ok": False, "running": True, "ts": time.time()})
        t0 = time.time()
        try:
            self.say(f"▶▶ অটো রান শুরু ({trigger}) — আজকের চেষ্টা #{attempts}")
            erp_days, sync_days = max(1, int(a["erp_days"])), max(1, int(a["sync_days"]))
            erp_to = today if a["include_today"] else today - dt.timedelta(days=1)
            erp_from = erp_to - dt.timedelta(days=erp_days - 1)
            sync_from = erp_to - dt.timedelta(days=max(sync_days, erp_days) - 1)
            self.say(f"তারিখ: Google আপডেট {sync_from:%d-%b} → {erp_to:%d-%b}  |  ERP এন্ট্রি {erp_from:%d-%b} → {erp_to:%d-%b}"
                     + ("  |  TEST MODE" if a["dry"] else ""))
            gs_failed = set()
            for key, label, kind, prof_name, wb_key in PIPE_STAGES:
                if not a["steps"].get(key):
                    continue
                if self.stop_ev.is_set():
                    aborted = True
                    self.say("⚠ থামানো হয়েছে — বাকি ধাপ বাদ")
                    break
                touch_lock()
                path = a.get(wb_key, "")
                if not path or not os.path.exists(path):
                    why = f"Excel ফাইল পাওয়া যায়নি: {path or '(দেওয়া হয়নি)'}"
                    self.say(f"✘ {label}: {why}")
                    summary.append((label, "error", why))
                    hard_fail = True
                    if kind == "gs":
                        gs_failed.add(wb_key)
                    continue
                try:
                    if kind == "gs":
                        st, msg = self._gs_one(label, path, (sync_from, erp_to), a["excel_timeout_min"])
                        if st in ("error", "nomacro"):
                            gs_failed.add(wb_key)
                            st = "error"
                    elif wb_key in gs_failed:
                        st, msg = "skipped", "Google update ব্যর্থ — পুরনো ডাটায় ভুল এন্ট্রি এড়াতে বাদ দেওয়া হলো"
                        self.say(f"⚠ {label}: {msg}")
                    else:
                        st, msg = self._erp_stage(label, prof_name, path, erp_from, erp_to, a)
                except Exception as e:
                    st, msg = "error", clean_err(e)
                    self.say(f"✘ {label}: {msg}")
                summary.append((label, st, msg))
                if st == "error":
                    hard_fail = True
                if st == "aborted":
                    aborted = True
                    break
        except Exception as e:
            hard_fail = True
            self.say(f"✘ অটো রান ত্রুটি: {e}")
        finally:
            ok_all = not hard_fail and not aborted
            el = time.time() - t0
            save_state({"date": today.isoformat(), "attempts": attempts, "ok": ok_all, "running": False,
                        "ts": time.time(), "at": dt.datetime.now().isoformat(timespec="seconds"),
                        "summary": [list(x) for x in summary]})
            self.say(f"■■ অটো রান শেষ — {'✔ সব ঠিক' if ok_all else '⚠ সমস্যা আছে'}  ({int(el // 60)} মি {int(el % 60)} সে)")
            keep_awake(False)
            release_lock()
            if self._plog:
                try:
                    self._plog.close()
                except OSError:
                    pass
                self._plog = None
            AUTO["on"] = False
            self._pipe_active = False
            self.q.put(("pipe_done", (summary, trigger, ok_all)))

    def _pipe_summary_text(self, summary, ok_all):
        icon = {"ok": "✔", "partial": "⚠", "nodata": "⚠", "skipped": "⚠", "aborted": "⏹"}
        lines = [f"{icon.get(st, '✘')} {lb}: {msg}" for lb, st, msg in summary]
        return ("অটো রান সম্পন্ন" if ok_all else "অটো রান — সমস্যা আছে") + "\n\n" + "\n".join(lines)

    def _auto_cli_start(self):
        """Task Scheduler (--auto) থেকে চালু হলে: আজকের কাজ বাকি থাকলে চালিয়ে শেষে নিজে বন্ধ হয়"""
        st = load_state()
        if not self._force and st.get("date") == dt.date.today().isoformat() and st.get("ok"):
            self.say("আজকের অটো রান আগেই সম্পন্ন — বন্ধ হচ্ছে")
            self.after(1500, self._quit_auto)
        elif not self.run_pipeline("task-scheduler"):
            self.after(1500, self._quit_auto)

    def _quit_auto(self):
        try:
            self.close_browser()
        except Exception:
            pass
        self.destroy()

    # ---------- run ----------
    def start(self, only_rows=None):
        if self.worker and self.worker.is_alive():
            return
        if self._pipe_active and not self._pipe_call:
            self.say("⚠ অটো রান চলছে — শেষ হলে START চাপুন")
            return
        pwd = self.v_pass.get()
        if not pwd:
            _MB.showwarning("Password", "Password দিন")
            return
        self.cfg["username"] = self.v_user.get().strip()
        url = self.v_url.get().strip()
        if url and "://" not in url:
            url = "http://" + url
        parts = urllib.parse.urlsplit(url)
        if parts.scheme not in ("http", "https") or not parts.netloc or " " in url:
            _MB.showwarning("ERP URL", "সঠিক ERP URL দিন (যেমন http://10.70.20.23/erp/)")
            return
        self.v_url.set(url)
        sew = self.v_sew.get().strip()
        if not sew:
            _MB.showwarning("Sewing Company", "Sewing Company বাছুন")
            return
        if self.v_remember.get() and not save_password(pwd):
            self.say("⚠ পাসওয়ার্ড সেভ করা যায়নি")
        if not self.load_excel():     # সর্বশেষ সেটিংয়ে নতুন লোড (ক্যাশ থাকলে মুহূর্তে)
            return
        pool = getattr(self, "pool", None)
        if only_rows is not None:      # Retry: তারিখ-ফিল্টার ছাড়াই শুধু ব্যর্থ রো (সম্পন্ন বাদে)
            done_keys = self.done_set()
            pool = self.df[self.df["_xl_row"].isin(only_rows)]
            pool = pool[~pool["_xl_row"].apply(lambda r: self.row_key(r) in done_keys)]
            if pool.empty:
                _MB.showinfo("Retry", "আবার করার মতো রো নেই (সব সম্পন্ন?)")
                return
        if pool is None or pool.empty:
            cnt = getattr(self, "_cnt", None)
            if cnt and cnt[1] > 0 and cnt[2] == 0:     # তারিখে রো আছে, কিন্তু সবই done_log এ সম্পন্ন
                _MB.showwarning("ডাটা", f"এই তারিখের {cnt[1]} টি রো আগেই সম্পন্ন হিসেবে done_log এ আছে, তাই বাকি ০।\n"
                                       f"আবার দিতে চাইলে এই ফাইল থেকে ওই রো-র লাইন মুছুন (যেমন 'Finishing Reject|1393,...'):\n{DONE_LOG}")
            else:
                _MB.showwarning("ডাটা", "আগে 'ডাটা লোড করুন' চাপুন (বা এন্ট্রি দেওয়ার মতো রো নেই)")
            return
        n = None if only_rows is not None else self._limit_n()          # START এর মুহূর্তের মান — লোডের পরে বদলালেও ঠিক থাকে
        if n is False:
            return
        df = pool.head(n) if n else pool
        self._refresh_count()
        dry = self.v_dry.get()
        if not dry and not _MB.askyesno(
                "নিশ্চিত?", f"{len(df)} টি রো ERP তে সত্যিই Save হবে। চালিয়ে যাবেন?\n\n"
                          f"ERP: {url}\n"
                          f"Sewing Company: {sew}\n"
                          f"{self.v_profile.get()}  |  {os.path.basename(self.v_xlsx.get().strip())}\n"
                          f"{df[self.current_profile()['date_column']].min():%d-%b-%Y} → "
                          f"{df[self.current_profile()['date_column']].max():%d-%b-%Y}"):
            return
        self.stop_ev.clear(); self.pause_ev.clear()
        self._t0 = time.time()
        self.lbl_stat.config(text="✔ 0   ✘ 0")
        self._cards(total=len(df), ok=0, fail=0, left=len(df))
        try:
            nb = max(1, min(3, int(self.v_nb.get())))
        except ValueError:
            nb = 1
        self.cfg["browsers"] = nb
        self._screen = (self.winfo_screenwidth(), self.winfo_screenheight())
        hide = bool(self.v_hide.get())
        if hide != getattr(self, "_hide", False):
            self.close_browser()          # আগের খোলা ব্রাউজার অন্য মোডের, তাই নতুন করে খুলবে
        self._hide = self.cfg["hide_browser"] = hide
        if url != self.cfg.get("base_url"):
            self.close_browser()          # নতুন ঠিকানায় নতুন করে Login
            self.cfg["page_url"] = ""     # আগের ঠিকানার সরাসরি পেজ-লিংক আর খাটবে না
        self.cfg["base_url"] = url
        names = list(self.cb_sew.cget("values"))
        if sew not in names:
            names.append(sew)
            self.cb_sew.config(values=names)
        self._sew = self.cfg["sewing_company"] = sew
        self.cfg["sewing_companies"] = names
        save_config(self.cfg)
        self._run_profile, self._run_xlsx = self.v_profile.get(), self.v_xlsx.get().strip()
        self.worker = threading.Thread(target=self._run, args=(df.copy(), dry, pwd, nb), daemon=True)
        self.worker.start()
        return True

    def toggle_pause(self):
        if self.pause_ev.is_set():
            self.pause_ev.clear(); self.btn_pause.config(text="⏸ Pause"); self.say("Resume")
        else:
            self.pause_ev.set(); self.btn_pause.config(text="▶ Resume"); self.say("Paused")

    def stop(self):
        self.stop_ev.set()
        self.say("Stop অনুরোধ করা হয়েছে…")

    def _run(self, df, dry, pwd, nb=1):
        prof = self.current_profile()
        total = len(df)
        st = {"ok": 0, "nfail": 0, "done": 0, "failed": []}
        lock = threading.Lock()
        jobs = queue.Queue()
        for _, row in df.iterrows():
            jobs.put(row)
        nb = max(1, min(3, nb, total))
        self.say(f"শুরু: {total} রো | {'TEST MODE' if dry else 'LIVE'}" + (f" | {nb} Browser" if nb > 1 else ""))
        ths = [threading.Thread(target=self._worker, args=(k, nb, jobs, prof, dry, pwd, st, lock, total), daemon=True)
               for k in range(nb)]
        for t in ths:
            t.start()
        for t in ths:
            t.join()
        if self.stop_ev.is_set():
            self.say("বন্ধ করা হয়েছে।")
        elif jobs.qsize():
            self.say(f"⚠ {jobs.qsize()} টি রো করা হয়নি (ব্রাউজার সমস্যা)")
        self._write_report(st["failed"], st["ok"], total)
        self.say(f"শেষ। সফল: {st['ok']}, ব্যর্থ: {st['nfail']}")
        self.cfg["last_failed"] = ({"profile": getattr(self, "_run_profile", ""),
                                    "xlsx": getattr(self, "_run_xlsx", ""),
                                    "rows": sorted({int(r["row"]) for r in st["failed"]})}
                                   if st["failed"] else {})
        try:
            save_config(self.cfg)
        except OSError:
            pass
        self.close_browser()       # কাজ শেষ (বা Stop) হলে সব ব্রাউজার নিজে বন্ধ
        self.say("Browser বন্ধ করা হয়েছে।")
        res = (st["ok"], st["nfail"], time.time() - getattr(self, "_t0", time.time()), dry, self.stop_ev.is_set())
        self._last_run = res
        self.q.put(("done_auto" if self._pipe_active else "done", res))

    def _worker(self, idx, nb, jobs, prof, dry, pwd, st, lock, total):
        """একটি ব্রাউজারের কাজ: কিউ থেকে রো নিয়ে একে একে এন্ট্রি (সবাই একই কিউ থেকে নেয় — ভাগাভাগি নিজে হয়)"""
        self._tl.idx, self._tl.n = idx, nb
        d = self.drvs.get(idx)
        try:
            if d is not None:
                d.window_handles
        except Exception:
            d = None
            self.drvs.pop(idx, None)
        self._tl.drv = d
        if idx:
            time.sleep(idx * 2.5)          # একসাথে Login না করে একটু ফাঁকে
        if not self._login_thread(pwd):
            return
        try:
            self.open_entry_page()
        except Exception as e:
            self.say(f"✘ এন্ট্রি পেজ খোলা যায়নি: {e}")
            return
        first = True
        while True:
            while self.pause_ev.is_set() and not self.stop_ev.is_set():
                time.sleep(0.3)
            if self.stop_ev.is_set():
                return
            try:
                row = jobs.get_nowait()
            except queue.Empty:
                return
            xl = int(row["_xl_row"])
            if not first and not self.recover_browser():
                jobs.put(row)              # রো টা অন্য ব্রাউজার করবে
                self.say("Browser বন্ধ হয়ে গেছে — রান থামানো হলো। আবার Login করে শুরু করুন।")
                self.drv = None
                self.drvs.pop(idx, None)
                return
            try:
                if not first:
                    self.open_entry_page()  # প্রতিটি রো নতুন ফর্মে
                first = False
                self.row_missing = []
                self.row_unmatched = []
                self.enter_row(row, prof, dry)
                with lock:
                    for dname, dqty in self.row_missing:   # ERP তে না মেলা ডিফেক্ট = আংশিক ব্যর্থ
                        st["failed"].append(self._fail_rec(row, xl, f"ডিফেক্ট মেলেনি: {dname} × {dqty}"))
                    for nm, q, why in self.row_unmatched:   # Reject: না মেলা রঙ/সাইজ = আংশিক ব্যর্থ
                        st["failed"].append(self._fail_rec(row, xl, f"মেলেনি: {nm} × {q} — {why}"))
                    if not dry:
                        # Record only after the row has been saved successfully.
                        track_done = self.cfg.get("use_done_log", False)
                        if prof.get("kind") == "reject":
                            track_done = True
                        if track_done:
                            mark_done(self.row_key(xl))
                    st["ok"] += 1
                    st["done"] += 1
                    self.q.put(("stat", (st["ok"], st["nfail"])))
                    self.q.put(("prog", (st["done"], total)))
                self.say(f"✔ Excel row {xl} সম্পন্ন")
            except Exception as e:
                first = False
                fatal = re.search(r"invalid session|no such window|disconnected|target window already closed",
                                  str(e), re.I)
                if fatal and not self.recover_browser():
                    jobs.put(row)
                    self.say("Browser বন্ধ হয়ে গেছে — রান থামানো হলো। আবার Login করে শুরু করুন।")
                    self.drv = None
                    self.drvs.pop(idx, None)
                    return
                msg = clean_err(e)
                self.say(f"✘ Excel row {xl} ব্যর্থ: {msg} → পরের রো তে যাচ্ছি")
                with lock:
                    st["failed"].append(self._fail_rec(row, xl, msg))
                    st["nfail"] += 1
                    st["done"] += 1
                    self.q.put(("stat", (st["ok"], st["nfail"])))
                    self.q.put(("prog", (st["done"], total)))
                try:
                    accept_alert(self.drv)
                except WebDriverException:
                    pass
                self.recover_browser()
                self.try_close_popup()

    def _fail_rec(self, row, xl, err):
        return {"row": xl, "date": rget(row, "DATE"), "job": rget(row, "JOB NO.", "JOB", "JOB NO"),
                "po": rget(row, "PO NO", "PO"), "line": rget(row, "LINE", "LINE NO"),
                "color": rget(row, "COLOR"), "err": err}

    def _write_report(self, failed, ok=None, total=None):
        """ফেইল রিপোর্ট: CSV (Excel এ খোলে)। ধরন অনুযায়ী সাজানো, সহজ ভাষায় 'কী হয়েছে' ও 'কী করবেন'"""
        if not failed:
            for p in (FAILED_FILE,):
                try:
                    if os.path.exists(p):
                        os.remove(p)
                except OSError:
                    pass
            return
        recs = []
        for r in failed:
            key, name, tip = classify(r["err"])
            recs.append((key, r["row"], r, name, tip))
        recs.sort(key=lambda x: (x[0], x[1]))
        head = [L("ক্রম", "SL"), L("Excel রো", "Excel Row"), L("তারিখ", "Date"), "JOB", "PO NO",
                L("লাইন", "Line"), L("কালার", "Color"), L("সমস্যার ধরন", "Problem type"),
                L("কী হয়েছে", "What happened"), L("কী করবেন", "What to do")]
        rows = [[n, r["row"], r["date"], r["job"], r["po"], r["line"], r["color"], name, T(r["err"]), tip]
                for n, (_k, _r, r, name, tip) in enumerate(recs, 1)]
        try:
            with open(FAILED_FILE, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(head)
                w.writerows(rows)
            self.say(f"⚠ ব্যর্থ তালিকা → {FAILED_FILE} ({len(recs)} টি) — 📄 Report বাটনে দেখুন")
        except PermissionError:
            self.say(f"✘ CSV সেভ হয়নি — {FAILED_FILE} খোলা আছে, বন্ধ করে আবার চালান")

    def enter_row(self, row, prof, dry):
        d = self.drv
        steps = prof.get("steps") or []
        if not steps:
            raise RuntimeError("এই Sheet এর 'steps' সেট করা নেই (erp_config.json দেখুন)")
        if prof.get("kind") == "reject" and prof.get("check_total", True):
            # Excel এর ক্রস-চেক: REJECTION QTY (সাইজের যোগফল) = TTL (কারণের যোগফল) না হলে ভুল সংখ্যা ERP তে যাবে — আটকে দেয়
            rc, tc = prof.get("reject_total_column"), prof.get("reasons_end_before")
            if rc in row.index and tc in row.index:
                a, b = pd.to_numeric(row[rc], errors="coerce"), pd.to_numeric(row[tc], errors="coerce")
                a = 0 if pd.isna(a) else int(a)
                b = 0 if pd.isna(b) else int(b)
                if b and a != b:
                    raise RuntimeError(f"Excel এ {rc} ({a}) আর {tc} ({b}) মিলছে না — সাইজ/কারণের ঘর ঠিক করে আবার চালান")
        saved = False
        for st in steps:
            act = st["action"]
            if act == "wait":
                time.sleep(float(st.get("seconds", 1)))
            elif act == "todo":
                if dry:
                    self.say("  (টেস্ট) এখানে পর্যন্ত ধাপ সম্পন্ন; পরের ধাপ সেট করা নেই")
                    return
                raise RuntimeError("পরের ধাপ সেট করা নেই — LIVE এ Save সম্ভব নয়")
            elif act == "select":
                if "from_column" in st:
                    raw = fmt_val(self.cell(row, st["from_column"]))
                    if st.get("prefix_map"):
                        text = None
                        for pre, name in st["prefix_map"].items():
                            if raw.upper().startswith(pre.upper()):
                                text = name
                                break
                        if text is None:
                            raise RuntimeError(f"'{raw}' এর প্রিফিক্স prefix_map এ নেই")
                    else:
                        text = raw
                    if raw == "":
                        raise RuntimeError(f"'{st['from_column']}' ফাঁকা")
                    if st.get("template"):
                        text = st["template"].replace("{v}", raw)
                    if st.get("strip_brackets"):       # '3rd Floor [Sewing]' -> '3rd Floor'
                        text = re.sub(r"\s*\[[^\]]*\]", "", text).strip()
                elif st.get("note") == "Working company":   # টুলে বাছা Sewing Company
                    text = getattr(self, "_sew", "") or st["text"]
                else:
                    text = st["text"]
                try:
                    if st.get("js"):
                        set_select_js(d, st, text)
                    else:
                        set_select(d, locate(d, st), text)
                except NoSuchElementException:
                    pre = st.get("retry_without_prefix")
                    if pre and text.lower().startswith(pre.lower()):   # 'Line 3I' না পেলে '3I'
                        set_select(d, locate(d, st), text[len(pre):].strip())
                    else:
                        raise
            elif act == "dblclick":
                self._last_dbl = {"by": st["by"], "value": self.sub(row, st).get("value", st["value"])}
                el = locate(d, self.sub(row, st))
                try:
                    ActionChains(d).double_click(el).perform()
                except WebDriverException:
                    d.execute_script("arguments[0].dispatchEvent(new MouseEvent('dblclick',{bubbles:true}));", el)
                time.sleep(1)
                if len(d.window_handles) > 1:  # নতুন উইন্ডোতে খুললে
                    d.switch_to.window(d.window_handles[-1])
            elif act == "type":
                if "text" in st:
                    val = st["text"]
                else:
                    raw = self.cell(row, st["from_column"])
                    if st.get("format") and pd.notna(raw):
                        val = pd.to_datetime(raw).strftime(st["format"])
                    else:
                        val = fmt_val(raw)
                if val == "":
                    raise RuntimeError(f"'{st.get('from_column')}' ফাঁকা — {st.get('note', '')}")
                if st.get("ensure_prefix") and not val.lower().startswith(st["ensure_prefix"].strip().lower()):
                    val = st["ensure_prefix"] + val
                try:
                    el = locate(d, st)
                except NoSuchElementException:
                    if not st.get("optional"):
                        raise
                    self.say(f"  ⚠ {st.get('note', st['value'])}: ঘর পাওয়া যায়নি — ফিল্টার ছাড়াই PO খোঁজা হচ্ছে")
                    continue
                if el.get_attribute("readonly"):      # readonly ঘর (যেমন txt_reject_qnty): সরাসরি মান বসিয়ে ইভেন্ট দেয়
                    for _try in range(3):
                        d.execute_script(
                            "var e=arguments[0]; e.value=arguments[1];"
                            "['keyup','change','blur'].forEach(function(n){e.dispatchEvent(new Event(n,{bubbles:true}));});",
                            el, val)
                        time.sleep(0.8)               # দেরিতে আসা AJAX মান মুছে দিলে ধরার জন্য
                        now = (d.execute_script("return arguments[0].value;", el) or "").strip()
                        if now == val:
                            break
                        time.sleep(1)
                    else:
                        raise RuntimeError(f"{st.get('note', st['value'])}: মান বসেনি (ফর্মের ডাটা লোড হয়নি?)")
                else:
                    set_text(d, el, val)
                if st.get("enter"):  # টেবিল ফিল্টার সাধারণত Enter/keyup এ চলে
                    try:
                        el.send_keys(Keys.ENTER)
                    except WebDriverException:
                        pass
                    d.execute_script(
                        "arguments[0].dispatchEvent(new KeyboardEvent('keyup',{bubbles:true,key:'Enter',keyCode:13}));", el)
                self.say(f"  {st.get('note', st['value'])}: {val}")
            elif act == "click":
                try:
                    el = locate(d, self.sub(row, st))
                except NoSuchElementException:
                    el = None
                    for fb in st.get("fallbacks", []):
                        try:
                            el = locate(d, {**st, "value": fb, "timeout": 4})
                            self.say("  ⚠ PO লেখা মেলেনি — ফিল্টার করা রেজাল্টের প্রথম রো তে ক্লিক করছি")
                            break
                        except NoSuchElementException:
                            continue
                    if el is None:
                        raise
                try:
                    el.click()
                except WebDriverException:
                    d.execute_script("arguments[0].click();", el)
            elif act == "defects":
                self.fill_defects(row, prof, st)
            elif act == "reject_popup":
                self.fill_reject_popup(row, prof, st)
            elif act == "paste_total":
                self.paste_total(row, prof, st)
            elif act == "poly_pick":
                self.poly_pick(row, prof, st)
            elif act == "save":
                if dry:
                    return
                if st.get("value") == "update1" and self.update_active() is False:
                    raise RuntimeError("Update বাটন নিষ্ক্রিয় — তালিকার সারিতে ক্লিক হয়নি, তাই আপডেট করা যায়নি")
                self.click_safely(locate(d, st), st)
                time.sleep(float(st.get("wait", 1.5)))
                msg = accept_alert(d)
                if msg:
                    self.say(f"  ERP বার্তা: {msg}")
                    if re.search(r"error|fail|invalid|already|exceed|not", msg, re.I):
                        raise RuntimeError(f"ERP alert: {msg}")
                saved = True
            else:
                raise RuntimeError(f"অজানা action: {act}")
        if not dry and not saved:
            raise RuntimeError("'save' ধাপ নেই — এন্ট্রি Save হয়নি")

    def click_safely(self, el, st):
        """বাটনের উপর অন্য এলিমেন্ট (লোডিং ওভারলে/ভাসমান বার) থাকলে স্ক্রল করে, অপেক্ষা করে আবার ক্লিক;
        শেষে JS ক্লিক। কী ঢেকে রেখেছিল সেটা লগে দেখায়।"""
        d = self.drv
        for i in range(3):
            try:
                d.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                time.sleep(0.5)
                el.click()
                return
            except ElementClickInterceptedException as e:
                m = re.search(r"Other element would receive the click: (<[^>]{0,200})", str(e))
                self.say(f"  ⚠ {st.get('note', st['value'])}: বাটনের উপর অন্য এলিমেন্ট আছে "
                         f"({m.group(1) if m else 'অজানা'}) — চেষ্টা {i + 1}")
                time.sleep(1.5)
        d.execute_script("arguments[0].click();", el)

    def recover_browser(self):
        """পপআপ উইন্ডো বন্ধ/বাকি থাকলে মূল উইন্ডোতে ফিরে আসে। Browser সত্যিই বন্ধ হলে False।"""
        try:
            hs = self.drv.window_handles
            if not hs:
                return False
            for h in hs[1:]:  # বাড়তি খোলা পপআপ উইন্ডো বন্ধ
                try:
                    self.drv.switch_to.window(h)
                    self.drv.close()
                except WebDriverException:
                    pass
            self.drv.switch_to.window(hs[0])
            self.drv.switch_to.default_content()
            return True
        except Exception:
            return False

    def try_close_popup(self):
        """ব্যর্থ হলে খোলা পপআপের Close বাটনে ক্লিক (পরের রো এর আগে)"""
        try:
            el = locate(self.drv, {"by": "xpath", "popup": True, "timeout": 2,
                                   "value": "//input[@id='main_close' and @value='Close']"})
            try:
                el.click()
            except WebDriverException:
                self.drv.execute_script("arguments[0].click();", el)
            time.sleep(0.5)
        except Exception:
            pass

    def sub(self, row, st):
        """step এর value এ {কলামের নাম} থাকলে Excel মান বসায়"""
        v = st.get("value", "")
        nv = re.sub(r"\{([^{}]+)\}",
                    lambda m: fmt_val(row[m.group(1)]) if m.group(1) in row.index else m.group(0), v)
        return {**st, "value": nv}

    def fill_defects(self, row, prof, st):
        d = self.drv
        locate(d, {"by": "xpath", "value": "//input[starts-with(@id,'txtDefectQnty_')]",
                   "popup": True, "timeout": 10, "on_missing": "ডিফেক্ট ঘর (txtDefectQnty_) পাওয়া যায়নি"})
        items = d.execute_script("""
            return Array.from(document.querySelectorAll("input[id^='txtDefectQnty_']")).map(function(i){
              var td=i.closest('td'); var prev=td?td.previousElementSibling:null;
              var label=(prev?prev.innerText:'')||(i.closest('tr')?i.closest('tr').innerText:'');
              return {id:i.id,label:(label||'').trim()};});""")
        norm = lambda t: re.sub(r"[^a-z0-9]", "", str(t).lower())
        labels = [(norm(i["label"]), norm(re.sub(r"^\s*\d+[.)]?\s*", "", i["label"])), i["id"]) for i in items]

        def find(name):
            n = norm(name)
            hit = [x[2] for x in labels if n in (x[0], x[1])]
            if hit:  # একই নামে একাধিক থাকলে প্রথমটায় বসবে
                return hit[0]
            part = [x[2] for x in labels if n and (x[1].endswith(n) or n in x[1])]
            return part[0] if len(part) == 1 else None

        missing = []
        entered = 0.0                    # পপআপে সত্যিই বসানো সব ডিফেক্টের যোগফল (বাইরের Alter ঘরে পেস্ট হবে)
        self.defect_total = None
        alias = {str(k).strip().lower(): v for k, v in (prof.get("defect_alias") or {}).items()}
        for label, qty in row_defects(row, self.dcols).items():
            eid = find(alias.get(label.strip().lower(), label))
            if eid is None:
                missing.append(label)
                continue
            set_text(d, d.find_element(By.ID, eid), str(qty))
            entered += float(qty)
        self.defect_total = int(round(entered)) if entered else None
        self.say(f"  পপআপের ভেতরে ডিফেক্ট বসানো শেষ — মোট যোগফল = {self.defect_total}")
        if missing:
            msg = "ERP ডিফেক্ট তালিকায় মেলেনি: " + ", ".join(missing)
            if st.get("on_missing_defect", "skip") == "error":
                self.say("  ERP তে আছে: " + " | ".join(i["label"].replace("\n", " ") for i in items)[:1800])
                raise RuntimeError(msg)
            allq = row_defects(row, self.dcols)
            self.row_missing = [(m, allq.get(m, "")) for m in missing]
            self.say("  ⚠ বাদ দেওয়া হলো (বাকিগুলো বসানো হয়েছে) — " + msg)

    def paste_total(self, row, prof, st):
        """পপআপ বন্ধের পর: যে ঘরে ডাবল ক্লিক করেছিলাম (যেমন alterQty_1) সেখানে ভেতরের সব ডিফেক্টের যোগফল পেস্ট।
        readonly হলে JS দিয়ে মান বসিয়ে ইভেন্ট দেয় এবং মান টিকে আছে কিনা যাচাই করে।"""
        if getattr(self, "_run_profile", "") == "Sewing DHU":
            self.say("  DHU: বাইরের ঘরে মোট বসানো লাগে না — এই ধাপ বাদ")
            return
        d = self.drv
        total = getattr(self, "defect_total", None)
        if not total:
            raise RuntimeError("বাইরে পেস্ট করার মোট পরিমাণ নেই (পপআপে কোনো ডিফেক্ট বসেনি)")
        tgt = st.get("target") or getattr(self, "_last_dbl", None)
        if not tgt:
            raise RuntimeError("কোন ঘরে পেস্ট হবে জানা নেই (আগে ডাবল ক্লিকের ধাপ লাগবে)")
        self._main_window()
        el = locate(d, {"by": tgt["by"], "value": tgt["value"], "timeout": 10,
                        "on_missing": "বাইরের ঘর (ডাবল ক্লিকের ঘর) পাওয়া যায়নি"})
        val = str(total)
        for _ in range(3):
            if el.get_attribute("readonly"):
                d.execute_script(
                    "var e=arguments[0]; e.value=arguments[1];"
                    "['keyup','change','blur'].forEach(function(n){e.dispatchEvent(new Event(n,{bubbles:true}));});",
                    el, val)
            else:
                try:
                    d.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                    el.click()
                    el.send_keys(Keys.CONTROL, "a")
                    el.send_keys(val)
                    el.send_keys(Keys.TAB)               # আসল blur: onblur=calculate_qcpasss(..) চলে
                except WebDriverException:
                    set_text(d, el, val)
                if (d.execute_script("return arguments[0].value;", el) or "").strip() != val:
                    set_text(d, el, val)                 # সরাসরি মান + change/blur ইভেন্ট
            time.sleep(0.6)
            if (d.execute_script("return arguments[0].value;", el) or "").strip() == val:
                self.say(f"  বাইরের ঘরে মোট পেস্ট: {val}")
                return
            time.sleep(0.8)
        # বাইরের ঘরে মোট না বসলেও রো ব্যর্থ ধরা হয় না — লগে সতর্কতা দিয়ে আপডেট চালিয়ে যায়
        self.say(f"⚠ বাইরের ঘরে মোট ({val}) বসেনি — তবুও আপডেট চালিয়ে যাচ্ছি")

    def fill_reject_popup(self, row, prof, st):
        """Reject পপআপ: নাম/সাইজ মেলানো ছাড়া — শুধু বক্সে মোট REJECTION QTY বসায়।
        (Close ও Update পরের ধাপে হয়)"""
        d = self.drv
        locate(d, {"by": "xpath", "popup": True, "timeout": 10,
                   "value": "//tr[td]//input[@type='text' and not(contains(@class,'flt'))"
                            " and not(starts-with(@id,'flt')) and not(starts-with(@id,'rejectQty_'))"
                            " and not(starts-with(@id,'alterQty_')) and not(starts-with(@id,'spotQty_'))"
                            " and not(starts-with(@id,'replaceQty_'))]",
                   "on_missing": "Reject পপআপের এন্ট্রি বক্স পাওয়া যায়নি (ডাবল ক্লিকে পপআপ খোলেনি?)"})
        els, labels = d.execute_script("""
            var out=[], lab=[];
            document.querySelectorAll("input[type='text']").forEach(function(i){
              var id=i.id||'', cls=String(i.className||'');
              if(/^flt/.test(id)||/flt/.test(cls)||i.readOnly||i.disabled) return;
              if(/^(rejectQty|alterQty|spotQty|replaceQty)_/.test(id)) return;
              if(!i.offsetParent) return;
              var td=i.closest('td'); var prev=td?td.previousElementSibling:null;
              var l=(prev?prev.innerText:'')||(i.closest('tr')?i.closest('tr').innerText:'');
              out.push(i); lab.push((l||'').trim());});
            return [out, lab];""")
        qty = pd.to_numeric(row.get(prof.get("reject_total_column", "REJECTION QTY")), errors="coerce")
        if pd.isna(qty) or int(qty) <= 0:
            qty = sum((row.get("_sizes") or {}).values())  # মোট না থাকলে সাইজের যোগফল
        qty = int(qty)
        if qty <= 0:
            raise RuntimeError("Excel এ রিজেক্ট পরিমাণ পাওয়া যায়নি")
        # একটাই বক্স হলে সেটা; একাধিক হলে যার নামে 'reject' আছে; না হলে প্রথমটা
        k = 0
        if len(els) > 1:
            k = next((i for i, l in enumerate(labels) if "reject" in l.lower()), 0)
        set_text(d, els[k], str(qty))
        self.defect_total = qty                 # বাইরের Reject ঘরে পেস্ট করার জন্য
        self.say(f"  পপআপ: {labels[k] or 'Reject'} = {qty}")
        self.row_unmatched = []

    def _main_window(self):
        """মূল (প্রথম) উইন্ডোতে ফেরে — পপআপ উইন্ডো বন্ধ হয়ে গেলেও। পপআপ খোলা থাকলে সেটা বন্ধ করে না।"""
        d = self.drv
        try:
            hs = d.window_handles
            if hs:
                d.switch_to.window(hs[0])
            d.switch_to.default_content()
        except WebDriverException:
            pass

    def _pop_window(self):
        """সবচেয়ে নতুন উইন্ডোতে (পপআপ খোলা থাকলে সেটা, না থাকলে মূল উইন্ডো)"""
        d = self.drv
        try:
            hs = d.window_handles
            if hs:
                d.switch_to.window(hs[-1])
            d.switch_to.default_content()
        except WebDriverException:
            pass

    def update_active(self):
        """সব iframe খুঁজে Update বাটন (id=update1) সক্রিয় কিনা: True/False; বাটন না পেলে None।
        ERP তে নিষ্ক্রিয় বাটনের onclick = show_button_disable_msg(..); সারি ক্লিকে ফর্ম populate হলে সেটা বদলে যায়।"""
        d = self.drv
        self._main_window()
        js = ("var e=document.getElementById('update1'); if(!e) return null;"
              "return [e.getAttribute('onclick')||'', !!e.disabled, e.className||''];")
        found = []

        def walk(depth):
            if found:
                return
            try:
                r = d.execute_script(js)
            except WebDriverException:
                r = None
            if r is not None:
                found.append(r)
                return
            if depth >= 3:
                return
            n = len(d.find_elements(By.CSS_SELECTOR, "iframe,frame"))
            for i in range(n):
                try:
                    d.switch_to.frame(d.find_elements(By.CSS_SELECTOR, "iframe,frame")[i])
                    walk(depth + 1)
                except WebDriverException:
                    pass
                finally:
                    try:
                        d.switch_to.parent_frame()
                    except WebDriverException:
                        pass

        d.switch_to.default_content()
        walk(0)
        d.switch_to.default_content()
        if not found:
            return None
        onclick, disabled, cls = found[0]
        self._upd_onclick = f"{onclick} [class={cls}]"
        return (not disabled) and ("show_button_disable_msg" not in onclick) and ("disabled" not in cls.lower())

    def poly_pick(self, row, prof, st):
        """দুই ধাপের ক্লিক (Poly Entry):
        ধাপ ১ — Order No সার্চ পপআপের প্রথম রেজাল্টে (SL=1, tbl_po_list) ক্লিক → পপআপ বন্ধ, মূল ফর্মের Order No ভরে ও নিচের তালিকা আসে।
        ধাপ ২ — মূল পেজের তালিকায় (table#tbl_list_search, onclick=get_php_form_data) সারিতে ক্লিক (Prod. Date = Excel DATE,
                 না মিললে SL=1) → ফর্মে এন্ট্রির ডাটা লোড হয়, Update বাটন সক্রিয় হয়।
        ধাপ ২ তে Update বাটন সক্রিয় না হলে ব্যর্থ — চুপচাপ এগোয় না।"""
        d = self.drv
        settle = float(st.get("settle", 1.5))
        tbl = st.get("table_id", "tbl_list_search")
        rows_xp = f"//table[@id='{tbl}']//tr[contains(@onclick,'get_php_form_data')]"
        # ফিল্টারে লুকানো সারি (style="display:none") বাদ
        vis_xp = f"{rows_xp}[not(contains(translate(@style,' ',''),'display:none'))]"
        first_xp = f"({vis_xp})[1]"
        flt_id = f"flt{int(st.get('date_filter_col', 3))}_{tbl}"
        pop_rows = ["(//table[@id='tbl_po_list']//td[normalize-space()='1'])[1]",
                    "(//table[@id='tbl_po_list']//tr[@onclick])[1]",
                    "(//table[@id='tbl_po_list']//tr[td][.//p])[1]"]
        try:
            dstr = pd.to_datetime(self.cell(row, prof.get("date_column", "DATE"))).strftime("%d-%m-%Y")
        except Exception:
            dstr = None

        def click_el(el, attempt):
            try:
                tr = d.execute_script("return arguments[0].closest('tr')||arguments[0];", el)
                d.execute_script("arguments[0].scrollIntoView({block:'center'});", tr)
                if attempt == 0:
                    td = tr.find_element(By.XPATH, "./td[1]")        # SL ঘর
                    ActionChains(d).move_to_element(td).click().perform()
                elif attempt == 1:
                    d.execute_script("arguments[0].click();", tr)
                else:   # সারির নিজস্ব onclick সরাসরি চালানো
                    d.execute_script("var r=arguments[0]; if(r.onclick){r.onclick.call(r);} else {r.click();}", tr)
            except WebDriverException:
                d.execute_script("arguments[0].click();", el)

        def order_val():
            self._main_window()
            try:
                el = locate(d, {"by": "id", "value": "txt_order_no", "timeout": 2})
                return (d.execute_script("return arguments[0].value;", el) or "").strip()
            except (NoSuchElementException, WebDriverException):
                return ""

        # ---------- ধাপ ১: পপআপের প্রথম রেজাল্ট ----------
        self._pop_window()
        pxp = None
        for lx in pop_rows:
            try:
                locate(d, {"by": "xpath", "popup": True, "value": lx, "timeout": 6})
                pxp = lx
                break
            except NoSuchElementException:
                self._pop_window()
                continue
        if pxp:
            ok = False
            for attempt in range(3):
                try:
                    self._pop_window()
                    el = locate(d, {"by": "xpath", "popup": True, "value": pxp, "timeout": 4})
                    click_el(el, attempt)
                except (NoSuchElementException, WebDriverException):
                    pass                                  # পপআপ ইতিমধ্যে বন্ধ হয়ে থাকতে পারে
                end = time.time() + 8
                while time.time() < end:
                    if order_val():
                        ok = True
                        break
                    time.sleep(0.5)
                if ok:
                    break
                self.say(f"  পপআপের প্রথম রেজাল্টে ক্লিক: চেষ্টা {attempt + 1} এ Order No ভরেনি")
            if not ok:
                raise RuntimeError("সার্চ পপআপের প্রথম রেজাল্টে (SL=1) ক্লিক হয়নি — Order No ভরেনি")
            self.say("  ধাপ ১: পপআপের প্রথম রেজাল্ট বাছা হয়েছে (Order No ভরেছে)")
        self._main_window()

        # ---------- ধাপ ২: মূল তালিকার সারি ----------
        state_js = """
            var out=[];
            document.querySelectorAll('input,select,textarea').forEach(function(e){
              var id=e.id||e.name||''; if(!id||/^flt/.test(id)) return;
              out.push(id+'='+String(e.value||''));});
            return out.join('|');"""

        def state():
            out = []

            def walk(depth):
                try:
                    out.append(d.execute_script(state_js))
                except WebDriverException:
                    pass
                if depth >= 3:
                    return
                n = len(d.find_elements(By.CSS_SELECTOR, "iframe,frame"))
                for i in range(n):
                    try:
                        d.switch_to.frame(d.find_elements(By.CSS_SELECTOR, "iframe,frame")[i])
                        walk(depth + 1)
                    except WebDriverException:
                        pass
                    finally:
                        try:
                            d.switch_to.parent_frame()
                        except WebDriverException:
                            pass

            self._main_window()
            walk(0)
            self._main_window()
            return "||".join(out)

        def changed(before, timeout):
            end = time.time() + timeout
            while time.time() < end:
                try:
                    cur = state()
                    if cur != before:
                        time.sleep(settle)
                        if state() == cur:
                            return True
                except (NoSuchElementException, WebDriverException):
                    pass
                time.sleep(0.5)
            return False

        def ready(before, timeout):
            """সফল = Update বাটন সক্রিয় (এবং স্থির)। বাটন না পেলে ফর্মের মান বদলকে ভরসা করে"""
            end = time.time() + timeout
            while time.time() < end:
                u = self.update_active()
                if u is True:
                    time.sleep(settle)
                    if self.update_active() is True:
                        return True
                elif u is None:
                    return changed(before, 3)
                time.sleep(0.5)
            return False

        # তালিকা লোডের অপেক্ষা (যেকোনো সারি, ফিল্টারের আগে)
        self._main_window()
        try:
            locate(d, {"by": "xpath", "value": f"({rows_xp})[1]", "timeout": 15})
        except NoSuchElementException:
            raise RuntimeError("মূল পেজের তালিকায় কোনো সারি আসেনি — এই PO তে Poly Entry নেই? (তাই Reject বসানো হয়নি)")
        # তারিখ ফিল্টার: Prod. Date এর Search ঘরে Excel DATE লিখে
        if dstr:
            try:
                fel = locate(d, {"by": "id", "value": flt_id, "timeout": 8})
                d.execute_script("arguments[0].value='';", fel)
                fel.click()
                fel.send_keys(dstr)
                fel.send_keys(Keys.ENTER)
                time.sleep(1.2)
                self.say(f"  তারিখ ফিল্টার: {dstr} ({flt_id})")
            except (NoSuchElementException, WebDriverException):
                raise RuntimeError(f"তারিখ ফিল্টারের ঘর ({flt_id}) পাওয়া যায়নি")
        xp = first_xp
        try:
            locate(d, {"by": "xpath", "value": first_xp, "timeout": 6})
        except NoSuchElementException:
            raise RuntimeError(f"তালিকায় তারিখ {dstr or ''} এর কোনো এন্ট্রি নেই (ফিল্টারের পর) — তাই Reject বসানো হয়নি")

        for attempt in range(3):
            before = state()
            try:
                self._main_window()
                el = locate(d, {"by": "xpath", "value": xp, "timeout": 5})
                click_el(el, attempt)
            except (NoSuchElementException, WebDriverException):
                time.sleep(1)
                continue
            msg = accept_alert(d)             # ক্লিকে alert এলে সেটা পড়ে লগে দেখায়
            if msg:
                self.say(f"  ERP বার্তা (ক্লিকের পর): {msg}")
            if ready(before, 10):
                self.say(f"  ধাপ ২: তালিকার সারি ক্লিক হয়েছে, ফর্ম লোড ও Update বাটন সক্রিয় (চেষ্টা {attempt + 1})")
                self._main_window()
                return
            self.say(f"  চেষ্টা {attempt + 1}: সারিতে ক্লিকের পরেও Update বাটন সক্রিয় হয়নি "
                     f"(onclick={getattr(self, '_upd_onclick', '?')[:60]})")
        raise RuntimeError("তালিকার সারিতে ক্লিকের পরেও ফর্মে ডাটা লোড হয়নি (Update বাটন নিষ্ক্রিয়) — তাই Reject বসানো হয়নি")

    def cell(self, row, col):
        if col not in row.index:
            for alt in COL_ALIAS.get(col, []):
                if alt in row.index:
                    return row[alt]
            raise RuntimeError(f"Excel এ '{col}' কলাম নেই")
        return row[col]


if __name__ == "__main__":
    move_old_files()
    app = App(auto_cli="--auto" in sys.argv, force="--force" in sys.argv)
    app.protocol("WM_DELETE_WINDOW", app.on_close)
    app.mainloop()
