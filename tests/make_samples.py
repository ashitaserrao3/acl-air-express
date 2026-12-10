"""
Builds small FAKE bills in each agent's layout (tests/samples/).
They only mimic the column layouts the parsers expect – replace/add real
bills here to test against your actual formats.
"""

from datetime import datetime
from pathlib import Path

import openpyxl
from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfgen import canvas

OUT = Path(__file__).parent / "samples"


def xlsx(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, rows, merges in sheets:
        ws = wb.create_sheet(title)
        for r in rows:
            ws.append(r)
        for m in merges:
            ws.merge_cells(m)
    wb.save(OUT / path)


def build():
    OUT.mkdir(exist_ok=True)

    # ---------------- INDEX ----------------
    h = ["Sr", "Awb No", "Awb Date", "Origin", "Dest.", "Flight", "Pkts", "Charge Wt.", "Rate", "Basic Freight",
         "A.Do", "xray", "Tsp in", "Tsp out", "addntsp", "Addntsp Destination", "Unit", "Deunit", "Surch.",
         "Misc Chg.", "Other Dc", "Service", "Handling", "Total"]
    z = [0] * 12
    xlsx("INDEX_INV-001.xlsx", [("Sheet1", [
        ["INDEX LOGISTICS"], ["Bill for Aug"], h,
        [1, "09812345671", datetime(2026, 8, 3), "BOM", "DEL", "AI 805", 2, 40, 50, 2000, 50] + z[:11] + [None, 2050],  # blank Handling -> Console
        [2, "09812345672", datetime(2026, 8, 20), "BOM", "BLR", "6E 201", 5, 120, 45, 5400, 50, 100] + z[:10] + [0, 5550],
        [3, "09812345673", None, "BOM", "MAA", "SG 11", 1, 10, 60, 600, 50] + z[:12] + [650],
        [None, "Total", None, None, None, None, 8, 170, None, 8000] + [None] * 13 + [8250],
    ], ["A1:F1"])])
    xlsx("INDEX_INV-002.xlsx", [("Sheet1", [
        ["INDEX LOGISTICS"], h,
        [1, "09812345672", datetime(2026, 8, 20), "BOM", "BLR", "6E 201", 5, 120, 46, 5520, 50, 100] + z[:10] + [0, 5670],
    ], [])])

    # ---------------- POBC ----------------
    ph = ["No.", "Waybill", "AWBC", "Date", "Route", "Dest", "Srv", "Pcs", "Bags", "Wt", "Rate", "Frt",
          "OTH", "HNDC", "DUNT", "TSPI", "TSPO", "UNIT", "XRAY", "SRCH", "Revenue"]
    xlsx("POBC_Aug.xlsx", [
        ("Bill Summary", [["summary"]], []),
        ("S-BOM-01", [
            ["POBC"], ph,
            [1, "AI-09822222221", 50, datetime(2026, 8, 2), "AI 101", "PAF-DEL", "ACG", 2, 1, 30, 40, 1200, 0, 0, 0, 0, 0, 0, 0, 0, 1250],
            [2, "09822222222", 0, None, "6E 55", "DEL", "ACG", 3, 1, 60, 40, 2400, 0, 150, 0, 0, 0, 0, 80, 0, 2630],
            [3, "09822222223", 50, datetime(2026, 8, 18), "6E 55", "BLR", "ACG", 1, 1, 20, 40, 800, None, None, None, None, None, None, None, None, 850],
            [4, "09822222224", 0, datetime(2026, 8, 18), "ROAD", "PNQ", "RDS", 1, 1, 20, 10, 200, 0, 0, 0, 0, 0, 0, 0, 0, 200],
            [None, "Total", None, None, None, None, None, 7, None, 130, None, 4600, None, None, None, None, None, None, None, None, 4930],
        ], []),
    ])

    pobc_location_wise()

    # ---------------- PCF South / PCFL East ----------------
    def pcf(total_name):
        hh = ["S.No", "AWB NO", "DATE", "DEST", "FLIGHT", "PKT", "WGT", "RATE", "BASIC", "AWBDO", "FSC", "OCDC",
              "TSP", "SSP", "SSP AMT", "DIS", "DISC", "CGST", "SGST", "IGST", total_name, "AMOUNT"]
        return [
            ["PCF"], ["Invoice"], hh,
            [1, "098-33333331", datetime(2026, 8, 5), "DEL", "AI-440", 2, 50, 40, 2000, 50, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 2050, 2050],
            [2, "098-33333332", datetime(2026, 8, 25), "CCU", "6E-12", 4, 150, 35, 5250, 50, 200, 100, 0, 0, 0, 5, 262, 0, 0, 0, 5338, 5338],
            [3, "098-33333333", datetime(2026, 8, 25), "HYD", "QP 1", 1, "M", 0, 800, 50, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 850, 850],
            [None, "TOTAL", None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, 8238, 8238],
        ]
    xlsx("MAA-PCF-0801.xlsx", [("Sheet1", pcf("NET"), [])])
    xlsx("CCU-PCFL-0801.xlsx", [("Sheet1", pcf("GROSS"), [])])
    pcfl_ods()
    fdc_ods()
    bhagwati_pdf()

    # ---------------- BHAGWATI ----------------
    xlsx("BHAGWATI_Aug.xlsx", [("Sheet1", [
        ["BHAGWATI CARGO"], ["HAWB NO", "DATE", "PEC.", "DEST", "FLT NO.", "CHG WT", "RATE", "FREIGHT", "HAWB", "AMOUNT"],
        ["B1001", "05/08/2026", 2, "DEL", "INDIGO 6E 101", 55, 40, 2200, 50, 2250],
        ["B1002", "21/08/2026", 3, "BLR", "AIR INDIA", 280, 38, 10640, 500, 11140],
        ["B1003", None, 1, "CCU", "AKASA", 20, 45, 900, 70, 970],
        [None, None, None, None, None, 355, None, 13740, None, 14360],
    ], [])])

    # ---------------- FDC ----------------
    fh = ["S.NO", "CON.NO.", "DATE", "DEST", "QTY", "WEIGHT", "RATE", "ODA CHARGES"]
    xlsx("FDC_Aug.xlsx", [
        ("1st Half", [["FDC Invoice No: 11/2026-27 Dt: 01.08.2026"], ["Consignor: ABC Contact No 999"], fh,
                      [1, "FDC000111", "02.08.2026", "VTZ", 2, 30, 12, 0]], []),
        ("2nd Half", [["FDC Invoice No: 12/2026-27 Dt: 16.08.2026"], ["Consignor: ABC Contact No 999"], fh,
                      [1, "FDC000211", "17.08.2026", "VTZ", 2, 30, 12, 0],
                      [2, "FDC000212", "18.08.2026", "BZA", 1, 50, 10, 150]], []),
    ])

    # ---------------- EDS ----------------
    eh = ["AWB NO.", "DATE", "FLIGHT NO.", "DSTN", "PCS", "CWGT KGS.", "RATE", "FREIGHT CHS", "AWB DO",
          "A/L CHG", "APT OUT", "APT IN", "SVC CHG", "CGST 9%", "SGST 9%", "IGST 18%", "AMOUNT"]
    xlsx("BOM-EDS-0042-Aug26.xlsx", [("Sheet1", [
        ["EDS"], ["Bill"], eh,
        ["098-44444441", "04/08/2026", "AI 660", "DEL", 2, 60, 30, 1800, 50, 20, 30, 0, 10, 0, 0, 342, 2252],
        ["44444442", "19/08/2026", "6E 330", "GOI", 1, 12, 55, 660, 50, 0, 0, 0, 0, 0, 0, 128, 838],
        ["Airline total", None, None, None, None, 72, None, 2460, None, None, None, None, None, None, None, None, 3090],
    ], [])])

    # ---------------- SURYA (PDF) ----------------
    c = canvas.Canvas(str(OUT / "SURYA_Aug.pdf"), pagesize=landscape(A4))
    y = 560
    for line in [
        "SURYA AIR CARGO - Invoice SUR/26/088",
        "MAWB Details",
        "SNo AwbNo Date Dest Flight Pkts ChWt Rate Disc Basic Other Total",
        "1 09855555551 03/08/2026 DEL AI805 2 45 40 0 1800 100 1900",
        "2 09855555552 17/08/2026 BLR 6E 203 3 110 35 0 3850 150 4000",
        "Total 5 155 5650 250 5900",
        "HAWB Details",
        "1 H5555553 20/08/2026 CCU SG15 1 20 50 0 1000 50 1050",
        "2 H5555554 21/08/2026 MAA QP33 1 20 50 0 1000 50 1090",
    ]:
        c.drawString(30, y, line)
        y -= 18
    c.save()

    palm()


def palm():
    """PALM (PDF): Palm Express invoice, origin HYD, no flight column; row 3 has Wt x Rate != Total."""
    c = canvas.Canvas(str(OUT / "PALM_FFN_Aug.pdf"), pagesize=A4)
    y = 800
    for line in [
        "Palm Express Cargo Service", "TAX Invoice", "Invoice Date : Invoice #", "15.08.2026 C/021/26-27",
        "SNo Date Cnsg No Sec Pcs Wt Rate Total Price",
        "1 04.8.26 22301 MAA 1 15 50.00 750.00",
        "2 12.08.26 22302 BOM 2 30 44.00 1320.00",
        "3 14.8.26 22303 DEL 1 12 44.00 12.00",
        "4 57",
        "Subtotal 2,082.00",
    ]:
        c.drawString(30, y, line)
        y -= 18
    c.save()


def bhagwati_pdf():
    """BHAGWATI PDF bills, Console and Direct layouts, columns placed like the real bills (read by position)."""
    def page(path, header, rows, extra=()):
        c = canvas.Canvas(str(OUT / path), pagesize=A4)
        c.setFont("Helvetica", 7)
        c.drawString(30, 800, "T A X I N V O I C E   Invoice No :- " + extra[0])
        for x, text in header:
            c.drawString(x, 760, text)
        y = 745
        for row in rows:
            for (x, _), text in zip(header, row):
                if text != "":
                    c.drawString(x, y, str(text))
            y -= 12
            if len(row) > len(header):                 # flight name continued on the next line
                c.drawString(header[6][0], y, row[-1])
                y -= 12
        c.save()

    console = [(32, "Sr."), (55, "Remarks"), (107, "Date"), (142, "AWB No"), (185, "Origin"), (220, "Dest"),
               (256, "Flight"), (293, "PCS"), (323, "Wt"), (348, "Rate"), (375, "Freight"), (412, "DOC"),
               (443, "FSC"), (473, "TSP"), (539, "Amount")]
    page("BHAGWATI_Console_Nov.pdf", console, [
        [1, "", "16/08/26", 12136169, "PNQ", "COK", "Air India", 3, 32, "58.00", 1856, 50, 160, 48, 2114],
        [2, "", "17/08/26", 12136199, "PNQ", "CCU", "INDIGO", 19, 275, "61.00", 16775, 50, 1100, "", 17925, "PRIME"],
    ], ("BAIPL/26-27/0901",))
    direct = [(8, "Sr."), (25, "Remarks"), (75, "Date"), (112, "AWB No"), (153, "Org"), (177, "Dest"),
              (205, "Flight"), (236, "PCS"), (262, "Wt"), (281, "Ch Wt"), (314, "Rate"), (342, "Freight"),
              (381, "Disc"), (408, "DOC"), (438, "APT"), (491, "Gross"), (526, "GST"), (557, "Amount")]
    page("BHAGWATI_Direct_Nov.pdf", direct, [
        [1, "", "24/08/26", 48898113, "PNQ", "LKO", "Indigo", 1, 122, 122, "36.00", 4392, "", 500, 2247, 7139, 1285, 8424],
    ], ("BAIPL/26-27/0902",))


def fdc_ods():
    """FDC as OpenDocument (.ods): running workbook, one sheet per month; sheet chosen from the file name, else latest."""
    import pandas as pd
    head = [["FLIGHT DESPATCH COURIER & CARGO"], ["ALL CARGO LOGISTICS LIMITED"]]
    cols = ["DATE", "CON.NO.", "DESTINATIN", "QTY", "WEIGHT", "ODA CHARGES", "RATE", "AMOUNT"]
    aug = head + [["ANNEXURE  TO INNVOICE NO : 701/2026-27,   DT : 02.09.2026"], cols,
                  ["03.08.2026", 401600001, "vtz", 2, 30, None, 15, 450], ["THANKING YOU,", None, None, None, None, None, "TOTAL", 450]]
    sep = head + [["ANNEXURE  TO INNVOICE NO : 745/2026-27,   DT : 03.10.2026"], cols,
                  ["02.09.2026", 401600101, "vtz", 4, 60, None, 15, 900],
                  ["18.09.2026", 401600102, "vijayawada", 3, 45, 400, 8, 760],
                  ["THANKING YOU,", None, None, None, None, None, "TOTAL", 1660]]
    # same workbook twice: no month in the name -> latest sheet (sep-2026); 'FDC_August_2026' -> aug-2026
    for fname in ("FDC_running.ods", "FDC_August_2026.ods"):
        with pd.ExcelWriter(OUT / fname, engine="odf") as w:
            pd.DataFrame(aug).to_excel(w, header=False, index=False, sheet_name="aug-2026")
            pd.DataFrame(sep).to_excel(w, header=False, index=False, sheet_name="sep-2026")


def pcfl_ods():
    """PCFL East as OpenDocument (.ods, needs odfpy), named PCFL-GAU-… -> origin GAU; rate 'M' = minimum charge."""
    import pandas as pd
    rows = [
        ["PCF LOGISTICS PVT LTD"], ["TAX INVOICE"],
        ["SL", "AWB", "Date", "Dest.", "Flight", "Pkts", "Wgt.", "Rate", "Basic", "AWBDO", "Gross", "IGST"],
        ["PCF  LOGISTICS"],
        [1, 63642, datetime(2026, 8, 17), "BOM", "6E6342", 2, 20, 44, 880, 50, 930, 167.4],
        [2, 63648, datetime(2026, 8, 18), "BOM", "6E6342", 2, 7, "M", 350, 50, 400, 72],
        ["Grand Total", None, None, None, None, 4, 27, None, 1230, 100, 1330, 239.4],
    ]
    with pd.ExcelWriter(OUT / "PCFL-GAU-0001.ods", engine="odf") as w:
        pd.DataFrame(rows).to_excel(w, header=False, index=False, sheet_name="Sheet1")


def pobc_location_wise():
    """POBC location-wise invoices: one sheet per file, no Srv column, FFN + SFN in one bill."""
    head = [["Patel Integrated Logistics Ltd"], ["TAX INVOICE"], ["Waybill Details :"], []]
    xlsx("POBC_loc_B7MAA-00000001.xlsx", [("B7MAA-00000001", head + [
        ["No.", "Waybill", "Date", "Route", "Dest", "Pcs", "Bags", "Wt", "Rate", "FRT", "AWBC", "Revenue"],
        [1, 115700001, datetime(2026, 8, 4), "6E6079AMD", "PAF-AMD", 0, 2, 25, 60, 1500, 50, 1550],
        [2, 115700002, datetime(2026, 8, 20), "6E539PAT", "PAF-PAT", 0, 4, 60, 68, 4080, 50, 4130],
        ["Total", "Pcs", "Bags", "Wt", "FRT", "AWBC", "Revenue"],
        [None, 0, 6, 85, 5580, 100, 5680],
        ["Bill Amount", ": 5680.00"],
    ], [])])
    xlsx("POBC_loc_B9MAA-00000002.xlsx", [("B9MAA-00000002", head + [
        ["No.", "Waybill", "Date", "Route", "Dest", "Pcs", "Bags", "Wt", "Rate", "FRT", "Revenue"],
        [1, 115700011, datetime(2026, 8, 5), "MAASLMS1", "POBC-IXM", 0, 9, 136, 13, 1768, 1768],
        [2, 115700012, datetime(2026, 8, 18), "MAASLMS1", "POBC-CJB", 0, 3, 52, 13, 676, 676],
        ["Total", "Pcs", "Bags", "Wt", "FRT", "Revenue"],
        [None, 0, 12, 188, 2444, 2444],
        ["Bill Amount", ": 2444.00"],
    ], [])])


if __name__ == "__main__":
    build()
    print("samples written to", OUT)
