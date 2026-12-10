"""
FDC bills (Excel or OpenDocument .ods, road). Each workbook is a running file with one sheet per month.
The sheet is chosen from the file name: 'FDC_November' -> latest November sheet, 'FDC_November_2026'
(or 'FDC_Nov_26') -> exactly November 2026. No month in the name -> the latest-dated sheet.
"""

import re
from datetime import datetime
from io import BytesIO

import openpyxl
import pandas as pd

from utils.common import awb_text, find_col, find_header_row, frame_from_header, strip_ext, to_date, to_num
from utils.excel_utils import sheet_to_raw, unmerge

AGENT = "FDC"
KEY = "fdc"
LABEL = "FDC"
DESCRIPTION = "FDC road bills (.xlsx, .ods) · month sheet from the file name (else latest) · total = rate × weight + ODA"
FILE_TYPES = ["xlsx", "ods"]
OUTPUT_FILE = "FDC_Combined.xlsx"
EXTRA_COLS = ["ODA_CHARGES"]

ORIGIN = "HYD"


def sheet_date(ws):
    return rows_date(ws.iter_rows(min_row=1, max_row=10, values_only=True))


def rows_date(rows):
    """First date (a date cell, or dd.mm.yyyy in text) in the top rows of a sheet; 1900-01-01 if none."""
    for row in rows:
        for cell in row:
            if isinstance(cell, datetime):
                return cell
            m = re.search(r"(\d{2})[./-](\d{2})[./-](\d{4})", str(cell or ""))
            if m:
                try:
                    return datetime(int(m.group(3)), int(m.group(2)), int(m.group(1)))
                except ValueError:
                    pass
    return datetime(1900, 1, 1)


def invoice_no_from(raw):
    for idx in range(min(len(raw), 30)):
        text = " ".join(str(x) for x in raw.iloc[idx].tolist() if x is not None)
        m = re.search(r"([0-9]{1,3}/[0-9]{4}-[0-9]{2})", text)
        if m:
            return m.group(1)
    return None


def is_header(cells):
    """Consignment/AWB column AND a date or weight column in the same row."""
    has_con = any(c.startswith("CON") and ("NO" in c or "NOTE" in c) or "AWB" in c for c in cells)
    has_other = any("DATE" in c for c in cells) or any("WEIGHT" in c or c in ("WT", "WT.") for c in cells)
    return has_con and has_other


MONTHS = ["january", "february", "march", "april", "may", "june",
          "july", "august", "september", "october", "november", "december"]


def month_year(text, strict):
    """
    ('NOV-2026' -> (11, 2026), 'nov-24' -> (11, 2024), 'july' -> (7, None), no month -> (None, None)).
    strict (file names): a word counts as a month only if it is the start of a month name ('Nov', 'November',
    'Sept'). Not strict (sheet names): the first three letters are enough, so typos like 'aprril' still count.
    """
    month = year = None
    words = re.findall(r"[A-Za-z]+|\d+", str(text))
    for i, w in enumerate(words):
        lw = w.lower()
        if month is None and w.isalpha() and len(w) >= 3:
            for n, full in enumerate(MONTHS, start=1):
                if full.startswith(lw) or (lw == "sept" and n == 9) or (not strict and lw[:3] == full[:3]):
                    month = n
                    for nxt in words[i + 1:i + 3]:        # year written right after the month
                        if nxt.isdigit() and len(nxt) in (2, 4):
                            year = int(nxt) + (2000 if len(nxt) == 2 else 0)
                            break
                    break
    return month, year


def pick_sheet(sheet_dates, name, log):
    """sheet_dates: {sheet name: date in its top rows}. Month (and year) from the file name, else the latest."""
    latest = max(sheet_dates, key=sheet_dates.get)
    want_m, want_y = month_year(re.sub(r"\.(xlsx|ods)$", "", str(name), flags=re.I), strict=True)
    if want_m is None:
        return latest
    if all(month_year(t, strict=False)[0] is None for t in sheet_dates):
        return latest                               # sheets not named by month ('1st Half', '2nd Half')
    matches = []
    for title, d in sheet_dates.items():
        m, y = month_year(title, strict=False)
        if m == want_m and (want_y is None or (y or d.year) == want_y):
            matches.append(title)
    if not matches:
        asked = MONTHS[want_m - 1].title() + (f" {want_y}" if want_y else "")
        log("warning", f"{name}: no sheet for {asked} in this workbook – used the latest sheet '{latest}' instead. "
                       "Check the file name or add that month's sheet.")
        return latest
    return max(matches, key=sheet_dates.get)


def read_sheet(data, name, log):
    """(raw rows of the chosen sheet, its name). .ods is read with pandas (odfpy), .xlsx with openpyxl."""
    if str(name).lower().endswith(".ods"):
        sheets = pd.read_excel(BytesIO(data), header=None, sheet_name=None, engine="odf")
        dates = {t: rows_date(sheets[t].head(10).itertuples(index=False)) for t in sheets}
        title = pick_sheet(dates, name, log)
        raw = sheets[title].astype(object).where(sheets[title].notna(), None)
        return raw, title
    wb = openpyxl.load_workbook(BytesIO(data), data_only=True)
    title = pick_sheet({ws.title: sheet_date(ws) for ws in wb.worksheets}, name, log)
    ws = wb[title]
    unmerge(ws, fill_merged=True)
    return sheet_to_raw(ws), ws.title


def parse(data, name, log):
    raw, title = read_sheet(data, name, log)
    log("info", f"{name}: using sheet '{title}'")

    header_row = find_header_row(raw, is_header)
    if header_row is None:
        raise ValueError(f"header row not found in sheet '{title}'")

    df = frame_from_header(raw, header_row)
    df.columns = [c.upper() for c in df.columns]

    awb_col = find_col(df, ["CON.NO.", "CON NO", "AWB"])
    if awb_col is None:
        raise ValueError("consignment/AWB column not found")

    def col(cands):
        c = find_col(df, cands)
        return df[c] if c is not None else pd.Series(pd.NA, index=df.index)

    out = pd.DataFrame(index=df.index)
    out["AWB_NO"] = df[awb_col].map(awb_text).astype("string")
    out["AWB_DATE"] = to_date(col(["DATE"]), fmt="%d.%m.%Y")
    out["DEST"] = col(["DEST"])
    out["CHR_WT"] = to_num(col(["WEIGHT", "WT"]))
    out["RATE"] = to_num(col(["RATE"]))
    out["PKGS"] = to_num(col(["QTY"]))
    out["ODA_CHARGES"] = to_num(col(["ODA CHARGES", "ODA"]), fill=0)

    awb = out["AWB_NO"].fillna("")
    out = out[(awb.str.len() > 5) & awb.str.contains(r"\d")].copy()

    # FDC total is calculated: rate x weight + ODA (as agreed)
    out["BASIC_FRT"] = out["RATE"] * out["CHR_WT"]
    out["TOTAL_FRT"] = out["BASIC_FRT"] + out["ODA_CHARGES"]
    out["ADDON_CHR"] = out["ODA_CHARGES"]

    out["INVOICE_NO"] = invoice_no_from(raw) or strip_ext(name)
    out["ORIGIN"] = ORIGIN
    out["TRNSPT_MODE"] = "ROAD"
    out["LODGE_MODE"] = "N/A"
    return out
