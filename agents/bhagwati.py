"""
BHAGWATI bills (Excel or PDF). Origin is always PNQ.

PDF bills come in two layouts, both read by column position on the page (blank cells such as FSC / TSP
would otherwise shift the numbers):
  Console: Sr. Remarks Date AWB No Origin Dest Flight PCS Wt Rate Freight DOC FSC TSP Amount
  Direct : Sr. Remarks Date AWB No Org Dest Flight PCS Wt Ch Wt Rate Freight Disc DOC APT Gross GST Amount
Freight = basic freight; total freight = Amount, or Gross (before GST) when the bill has a GST column.
DOC is the HAWB charge (50 = Console, 500 = Direct), as in the Excel bills.
"""

import re
from collections import defaultdict
from io import BytesIO

import pandas as pd
import pdfplumber

from utils.common import awb_text, find_header_row, frame_from_header, strip_ext, to_date, to_num
from utils.excel_utils import read_raw_any

AGENT = "BHAGWATI"
KEY = "bhagwati"
LABEL = "BHAGWATI"
DESCRIPTION = "Bhagwati bills (.xlsx, .pdf) · origin PNQ · HAWB charge 50 = Console, 500 = Direct"
FILE_TYPES = ["xlsx", "xls", "pdf"]
OUTPUT_FILE = "BHAGWATI_Combined.xlsx"
EXTRA_COLS = ["HAWB_CHR"]

ORIGIN = "PNQ"

RENAME = {
    "HAWB NO": "AWB_NO",
    "DATE": "AWB_DATE",
    "PEC.": "PKGS",
    "CHG WT": "CHR_WT",
    "DEST": "DEST",
    "FLT NO.": "FLIGHT_NO",
    "RATE": "RATE",
    "FREIGHT": "BASIC_FRT",
    "AMOUNT": "TOTAL_FRT",
    "HAWB": "HAWB_CHR",
}


def get_mode(hawb_charge):
    """HAWB charge 50 = Console, 500 = Direct, anything else = Other."""
    if pd.isna(hawb_charge):
        return None
    r = round(float(hawb_charge), 0)
    return "Console" if r == 50 else "Direct" if r == 500 else "Other"


# PDF column header -> standard column ("Ch Wt" = chargeable weight, used instead of Wt when present)
PDF_COLS = {"AWB No": "AWB_NO", "Date": "AWB_DATE", "Dest": "DEST", "Flight": "FLIGHT_NO", "PCS": "PKGS",
            "Rate": "RATE", "Freight": "BASIC_FRT", "DOC": "HAWB_CHR"}
PDF_ADD = ["DOC", "FSC", "TSP", "APT"]                 # charges on top of Freight
_ROW_START = re.compile(r"\d{2}/\d{2}/\d{2,4}")
_INVOICE = re.compile(r"Invoice\s*No\s*:?-?\s*([A-Z]+/\d{2}-\d{2}/\d+)", re.I)


def _pdf_header(words):
    """Header row of the table: [(name, x_centre)], with 'AWB No' and 'Ch Wt' kept as one column."""
    sr = [w for w in words if w["text"] == "Sr."]
    if not sr:
        return None, None
    top = sr[0]["top"]
    cols = []
    for w in sorted((w for w in words if abs(w["top"] - top) < 3), key=lambda w: w["x0"]):
        if cols and (cols[-1][0], w["text"]) in (("AWB", "No"), ("Ch", "Wt")):
            cols[-1] = [cols[-1][0] + " " + w["text"], cols[-1][1], w["x1"]]
        else:
            cols.append([w["text"], w["x0"], w["x1"]])
    return [(n, (a + b) / 2) for n, a, b in cols], top


def pdf_rows(data):
    """Every AWB row of every page as {header: text}; returns (rows, invoice no.)."""
    rows, invoice = [], None
    with pdfplumber.open(BytesIO(data)) as pdf:
        for page in pdf.pages:
            if invoice is None:
                m = _INVOICE.search(page.extract_text() or "")
                invoice = m.group(1) if m else None
            words = page.extract_words()
            cols, top = _pdf_header(words)
            if not cols:
                continue
            lines = []                                  # words grouped into lines (tops within 2.5 pt)
            for w in sorted((w for w in words if w["top"] > top + 5), key=lambda w: w["top"]):
                if lines and abs(lines[-1][0] - w["top"]) <= 2.5:
                    lines[-1][1].append(w)
                else:
                    lines.append([w["top"], [w]])
            last = None
            for _, ws in lines:
                ws.sort(key=lambda w: w["x0"])
                if ws[0]["text"].isdigit() and len(ws) > 1 and _ROW_START.fullmatch(ws[1]["text"]):
                    row = defaultdict(list)
                    for w in ws:
                        centre = (w["x0"] + w["x1"]) / 2
                        row[min(cols, key=lambda c: abs(c[1] - centre))[0]].append(w["text"])
                    last = {k: " ".join(v) for k, v in row.items()}
                    rows.append(last)
                elif last is not None and len(ws) == 1 and ws[0]["text"].isalpha():
                    last["Flight"] = (last.get("Flight", "") + " " + ws[0]["text"]).strip()   # 'INDIGO' / 'PRIME'
                    last = None
                else:
                    last = None
    return rows, invoice


def parse_pdf(data, name, log):
    rows, invoice = pdf_rows(data)
    if not rows:
        return pd.DataFrame()
    pdf = pd.DataFrame(rows)
    df = pd.DataFrame({target: pdf[src] if src in pdf else pd.NA for src, target in PDF_COLS.items()})
    df["AWB_NO"] = df["AWB_NO"].map(awb_text)
    df["CHR_WT"] = to_num(pdf["Ch Wt"] if "Ch Wt" in pdf else pdf.get("Wt"))
    for col in ["PKGS", "RATE", "BASIC_FRT", "HAWB_CHR"]:
        df[col] = to_num(df[col])
    total_col = "Gross" if "GST" in pdf else "Amount"   # Direct bills: Gross = before GST
    df["TOTAL_FRT"] = to_num(pdf[total_col]) if total_col in pdf else pd.NA

    # the printed charges must add up to the printed total
    charges = sum(to_num(pdf[c], fill=0) for c in PDF_ADD if c in pdf)
    disc = to_num(pdf["Disc"], fill=0) if "Disc" in pdf else 0
    mismatch = (df["BASIC_FRT"].fillna(0) + charges - disc - df["TOTAL_FRT"]).abs() > 1
    df["DATA_ISSUE"] = pd.Series(pd.NA, index=df.index, dtype="string")
    df.loc[mismatch, "DATA_ISSUE"] = f"Freight + charges ≠ {total_col} (check PDF)"

    df["AWB_DATE"] = to_date(df["AWB_DATE"], dayfirst=True)
    df["LODGE_MODE"] = df["HAWB_CHR"].map(get_mode)
    df["INVOICE_NO"] = invoice or strip_ext(name)
    df["ORIGIN"] = ORIGIN
    df["TRNSPT_MODE"] = "AIR"
    log("info", f"{name}: PDF bill {df['INVOICE_NO'].iloc[0]} – {len(df)} AWB rows, total from the {total_col} column")
    return df


def parse(data, name, log):
    if str(name).lower().endswith(".pdf"):
        return parse_pdf(data, name, log)
    raw, _, _ = read_raw_any(data, name)
    header_row = find_header_row(raw, lambda cells: "HAWB NO" in cells and "CHG WT" in cells)
    if header_row is None:
        raise ValueError("table header (HAWB NO + CHG WT) not found")

    df = frame_from_header(raw, header_row)
    df.columns = [c.strip().upper() for c in df.columns]
    df = df.rename(columns=RENAME)
    df = df.loc[:, ~df.columns.duplicated()]

    df["AWB_NO"] = df["AWB_NO"].map(awb_text)
    awb = df["AWB_NO"].fillna("").astype(str)
    df = df[awb.str.contains(r"\d")].copy()

    for col in ["PKGS", "CHR_WT", "RATE", "BASIC_FRT", "HAWB_CHR", "TOTAL_FRT"]:
        if col in df.columns:
            df[col] = to_num(df[col])

    if "TOTAL_FRT" not in df.columns and {"BASIC_FRT", "HAWB_CHR"} <= set(df.columns):
        df["TOTAL_FRT"] = df["BASIC_FRT"] + df["HAWB_CHR"]

    if "AWB_DATE" in df.columns:
        df["AWB_DATE"] = to_date(df["AWB_DATE"], dayfirst=True)

    df["LODGE_MODE"] = df["HAWB_CHR"].map(get_mode) if "HAWB_CHR" in df.columns else None
    df["INVOICE_NO"] = strip_ext(name)
    df["ORIGIN"] = ORIGIN
    df["TRNSPT_MODE"] = "AIR"
    return df
