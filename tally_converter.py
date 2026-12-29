#!/usr/bin/env python3
"""
Invoice workbook (one invoice per sheet)  ->  Tally Prime import files
=======================================================================

USAGE
    python tally_converter.py "C:\\path\\your_invoices.xlsx"
    (or set INPUT_FILE below / keep the script in the same folder as the Excel file / just run it and pick the file)

OUTPUT (created in the same folder as the input Excel file)
    Tally_Import_Data.xlsx   Single flat sheet "All_Invoices" (one row per line item with full voucher details;
                             set SINGLE_SHEET_ONLY = False for separate multi-sheet output)
    Tally_Vouchers.xml       All sales vouchers  -> Tally: Import > Data > Vouchers
    Tally_Party_Masters.xml  Party ledgers (+ Sales / GST / Round Off ledgers) -> Import > Data > Masters

INVOICE NUMBERS
    Generated automatically in sheet order: 01/26-27, 02/26-27, ... (see AUTO_INVOICE_NUMBER in CONFIG)

REQUIREMENT
    pip install openpyxl
"""

import os
import re
import sys
from collections import OrderedDict
from datetime import date, datetime
from xml.sax.saxutils import escape

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# CONFIG  -- edit these to match the ledger names in YOUR Tally company
# ----------------------------------------------------------------------------
# Full path of your invoice workbook. NOTE the r before the quote (raw string) - required for Windows paths.
# Leave "" to auto-detect (see find_input_file below). Outputs are saved in the SAME folder as the input file.
INPUT_FILE = r"C:\Users\Shubham\Downloads\METATECHBLASTERINVOICE.xlsx"
OUTPUT_XLSX = "Tally_Import_Data.xlsx"
VOUCHERS_XML = "Tally_Vouchers.xml"
MASTERS_XML = "Tally_Party_Masters.xml"

COMPANY_NAME = "METATECH BLASTER AND PAINTING LLP"   # must match the Tally company name exactly; "" = open company
VOUCHER_TYPE = "Sales"
SALES_LEDGER = "Sales"                # e.g. "Labour Charges Income"
CGST_LEDGER = "Output CGST"
SGST_LEDGER = "Output SGST"
IGST_LEDGER = "Output IGST"
ROUNDOFF_LEDGER = "Round Off"
PARTY_GROUP = "Sundry Debtors"
USE_BILL_ALLOCATIONS = True           # creates "New Ref" bill so it shows in Outstanding
CREATE_FIXED_LEDGERS_IN_MASTERS = True
SINGLE_SHEET_ONLY = True              # True = generate only ONE flat "All_Invoices" Excel sheet (all columns combined)
CREATE_FLAT_SHEET = True              # used when SINGLE_SHEET_ONLY = False: adds flat "All_Invoices" sheet
SINGLE_SHEET_NAME = "All_Invoices"    # sheet name used when SINGLE_SHEET_ONLY = True
BLANK_ROWS_BETWEEN_BILLS = 1          # blank rows inserted between each invoice in the single sheet
GENERATE_XML = True                   # True = also write Tally_Vouchers.xml & Tally_Party_Masters.xml in the same folder

# ---- Automatic invoice numbering (numbers are NOT read from the Excel) -------
# Sheets are numbered in workbook order:  01/26-27, 02/26-27, 03/26-27 ...
AUTO_INVOICE_NUMBER = True            # False = use the invoice number written in each sheet
START_NUMBER = 1                      # first invoice number
NUMBER_DIGITS = 2                     # 2 -> 01, 02 ... 3 -> 001, 002 ...
FY_SUFFIX = ""                        # "" = taken from invoice date (Apr-Mar), e.g. "26-27". Or fix it: "26-27"
SORT_BY_DATE = False                  # True = number invoices by invoice date instead of sheet order

# ----------------------------------------------------------------------------
# GST state codes  (first two digits of GSTIN)
# ----------------------------------------------------------------------------
STATE_CODES = {
    "01": "Jammu & Kashmir", "02": "Himachal Pradesh", "03": "Punjab", "04": "Chandigarh",
    "05": "Uttarakhand", "06": "Haryana", "07": "Delhi", "08": "Rajasthan", "09": "Uttar Pradesh",
    "10": "Bihar", "11": "Sikkim", "12": "Arunachal Pradesh", "13": "Nagaland", "14": "Manipur",
    "15": "Mizoram", "16": "Tripura", "17": "Meghalaya", "18": "Assam", "19": "West Bengal",
    "20": "Jharkhand", "21": "Odisha", "22": "Chhattisgarh", "23": "Madhya Pradesh",
    "24": "Gujarat", "25": "Dadra & Nagar Haveli and Daman & Diu",
    "26": "Dadra & Nagar Haveli and Daman & Diu", "27": "Maharashtra", "29": "Karnataka",
    "30": "Goa", "31": "Lakshadweep", "32": "Kerala", "33": "Tamil Nadu", "34": "Puducherry",
    "35": "Andaman & Nicobar Islands", "36": "Telangana", "37": "Andhra Pradesh", "38": "Ladakh",
}
GSTIN_RE = re.compile(r"\b\d{2}[A-Z]{5}\d{4}[A-Z][A-Z\d]Z[A-Z\d]\b")


# ----------------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------------
def txt(v):
    return "" if v is None else re.sub(r"\s+", " ", str(v)).strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("\u20b9", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def norm(s):
    return re.sub(r"[^a-z0-9%]", "", txt(s).lower())


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = txt(v)
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d", "%d-%b-%Y", "%d-%m-%y", "%d/%m/%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def pct(v):
    n = to_num(v)
    if n is None:
        return 0.0
    return round(n * 100, 4) if 0 < n < 1 else n


def scan_cells(ws):
    out = []
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and txt(c.value) != "":
                out.append((c.row, c.column, c.value))
    return out


def find_after_label(items, pattern):
    """Return value written after a label such as 'Invoice No: 001/26-27'
    (inside the same cell) or in the next non-empty cell to the right."""
    for r, c, v in items:
        if isinstance(v, str) and re.search(pattern, v, re.I):
            if ":" in v:
                after = v.split(":", 1)[1].strip()
                if after:
                    return after
            right = sorted((cc, vv) for rr, cc, vv in items if rr == r and cc > c)
            if right:
                return right[0][1]
    return None


def value_right(items, r, c):
    cand = sorted((cc, vv) for rr, cc, vv in items if rr == r and cc > c and to_num(vv) is not None)
    return to_num(cand[0][1]) if cand else None


def find_total(items, pattern, min_row=0):
    for r, c, v in items:
        if r >= min_row and isinstance(v, str) and re.search(pattern, v, re.I):
            n = value_right(items, r, c)
            if n is not None:
                return n, txt(v)
    return None, ""


# ----------------------------------------------------------------------------
# Parse one invoice sheet
# ----------------------------------------------------------------------------
def parse_sheet(ws):
    items = scan_cells(ws)
    inv_no_raw = find_after_label(items, r"^\s*invoice\s*no")
    if isinstance(inv_no_raw, (int, float)):
        inv_no_raw = int(inv_no_raw)
    inv_no = txt(inv_no_raw)          # number written in the sheet (may be blank); replaced later if AUTO_INVOICE_NUMBER

    warnings = []
    inv_date = parse_date(find_after_label(items, r"^\s*invoice\s*date"))
    if inv_date is None:
        warnings.append("Invoice date not read")

    # ---- Bill to party block -------------------------------------------------
    party = address = gstin = state = ""
    bill = next(((r, c) for r, c, v in items if isinstance(v, str) and re.match(r"\s*bill\s*to\s*party", v, re.I)), None)
    ship = next(((r, c) for r, c, v in items if isinstance(v, str) and re.match(r"\s*ship\s*to\s*party", v, re.I)), None)
    if bill:
        r0, c0 = bill
        c1 = ship[1] if (ship and ship[0] == r0 and ship[1] > c0) else 10 ** 6
        below = sorted(((r, c, txt(v)) for r, c, v in items if r0 < r <= r0 + 8 and c0 <= c < c1),
                       key=lambda x: (x[0], x[1]))
        if below:
            party = re.sub(r"^\s*name\s*(?:[:\-]+\s*|\s+)", "", below[0][2], flags=re.I).strip()
        for i, (rr, cc, t) in enumerate(below):
            if re.match(r"^\s*address\b", t, re.I):
                after = re.sub(r"^\s*address\s*[:\-]*\s*", "", t, flags=re.I).strip()
                parts = [after] if after else []
                for rr2, cc2, t2 in below[i + 1:]:
                    if cc2 != cc or GSTIN_RE.search(t2.upper()) or re.match(
                        r"^\s*(gstin|state|sr\s*no|product\s*desc|code\b)", t2, re.I
                    ):
                        break
                    if rr2 <= rr + 1:
                        parts.append(t2)
                    else:
                        break
                address = ", ".join(parts).strip()
                break
        for _, _, t in below:
            m = GSTIN_RE.search(t.upper())
            if m:
                gstin = m.group(0)
                break
        if not gstin:
            warnings.append("Party GSTIN not found")
        if gstin:
            state = STATE_CODES.get(gstin[:2], "")
        if not state:
            for i, (_, _, t) in enumerate(below):
                if re.match(r"state", t, re.I):
                    after = t.split(":", 1)[1].strip() if ":" in t else ""
                    state = after or (below[i + 1][2] if i + 1 < len(below) else "")
                    break
    else:
        warnings.append("'Bill to Party' block not found")
    if not party:
        warnings.append("Party name not read")

    pos_raw = find_after_label(items, r"place\s*of\s*supply")
    place_of_supply = txt(pos_raw)

    # ---- Line-item table -----------------------------------------------------
    hdr_row = next((r for r, c, v in items if "productdescription" in norm(v) or norm(v) == "description"), None)
    lines, narration = [], []
    cols = {}
    if hdr_row is None:
        warnings.append("Item table header not found")
    else:
        for r, c, v in items:
            if r != hdr_row:
                continue
            n = norm(v)
            if n.startswith("sr"):
                cols["sr"] = c
            elif "productdescription" in n or n == "description":
                cols["desc"] = c
            elif "hsn" in n or "sac" in n:
                cols["hsn"] = c
            elif "rate" in n:
                cols["rate"] = c
            elif n.startswith("qty") or n.startswith("quantity") or n in ("pcs", "part"):
                cols["qty"] = c
            elif "kg" in n:
                cols["kgs"] = c
            elif n.startswith("amou"):
                cols["amount"] = c
            elif "taxab" in n:
                cols["taxable"] = c
            elif "cgst" in n:
                cols["cgst"] = c
            elif "sgst" in n:
                cols["sgst"] = c
            elif "igst" in n:
                cols["igst"] = c
            elif "inr" in n or (n.startswith("total") and "kg" not in n):
                cols["total"] = c

        # work out % column and Amount column for each tax (sub-header row sits under the tax heading)
        sub = {c: norm(v) for r, c, v in items if r == hdr_row + 1}
        taxcols = {}
        for tax in ("cgst", "sgst", "igst"):
            if tax not in cols:
                continue
            base = cols[tax]
            amt_c = next((c for c in (base, base + 1, base + 2) if "amou" in sub.get(c, "")), base + 1)
            pct_c = next((c for c in (base, base + 1, base + 2) if "%" in sub.get(c, "")), None)
            if pct_c is None:
                pct_c = base if amt_c != base else base - 1
            taxcols[tax] = (pct_c, amt_c)

        row_map = {}
        for r, c, v in items:
            row_map.setdefault(r, {})[c] = v
        last_row = max(row_map) if row_map else hdr_row
        for r in range(hdr_row + 1, last_row + 1):
            rowd = row_map.get(r, {})
            if any(norm(v) == "total" for c, v in rowd.items() if c <= 4):
                break
            sr = to_num(rowd.get(cols.get("sr", 1)))
            sr_ok = sr is not None and float(sr).is_integer()
            amt_here = to_num(rowd.get(cols["taxable"])) if "taxable" in cols else None
            if amt_here is None and "amount" in cols:
                amt_here = to_num(rowd.get(cols["amount"]))
            # an item = numbered row OR a described row that carries an amount (e.g. PACKING CHARGES with blank Sr No)
            if sr_ok or (txt(rowd.get(cols.get("desc"))) and amt_here is not None):
                g = lambda k: to_num(rowd.get(cols[k])) if k in cols else None
                taxable = g("taxable")
                amount = g("amount")
                raw_qty = g("qty") or 0.0
                raw_kgs = g("kgs") or 0.0
                rate = g("rate") or 0.0
                eff_amount = amount if amount is not None else (taxable or 0.0)
                if raw_kgs and rate and abs(raw_kgs * rate - eff_amount) <= max(1.0, abs(eff_amount) * 0.01):
                    qty = raw_kgs
                elif raw_qty and rate and abs(raw_qty * rate - eff_amount) <= max(1.0, abs(eff_amount) * 0.01):
                    qty = raw_qty
                elif "qty" in cols and raw_qty:
                    qty = raw_qty
                elif "kgs" in cols and raw_kgs:
                    qty = raw_kgs
                else:
                    qty = raw_qty or raw_kgs or 0.0
                line = {
                    "sr": int(sr) if sr_ok else len(lines) + 1,
                    "desc": txt(rowd.get(cols.get("desc"))),
                    "hsn": txt(rowd.get(cols.get("hsn"))).replace(".0", ""),
                    "qty": qty,
                    "rate": rate,
                    "amount": eff_amount,
                    "taxable": taxable if taxable is not None else (amount or 0.0),
                    "line_total": g("total"),
                }
                for tax in ("cgst", "sgst", "igst"):
                    if tax in taxcols:
                        p_c, a_c = taxcols[tax]
                        line[tax + "_pct"] = pct(rowd.get(p_c))
                        line[tax + "_amt"] = to_num(rowd.get(a_c)) or 0.0
                    else:
                        line[tax + "_pct"] = 0.0
                        line[tax + "_amt"] = 0.0
                lines.append(line)
            else:
                d = txt(rowd.get(cols.get("desc")))
                if d:
                    narration.append(d)
    if not lines:
        warnings.append("No line items read")

    # ---- Totals block --------------------------------------------------------
    start = hdr_row or 0
    taxable_t, _ = find_total(items, r"total\s*amount\s*before", start)
    cgst_t, cgst_lbl = find_total(items, r"^\s*add\s*:?\s*cgst", start)
    sgst_t, sgst_lbl = find_total(items, r"^\s*add\s*:?\s*sgst", start)
    igst_t, igst_lbl = find_total(items, r"^\s*add\s*:?\s*igst", start)
    round_t, _ = find_total(items, r"^\s*round\s*off", start)
    grand_t, _ = find_total(items, r"total\s*amount\s*after", start)

    def label_rate(lbl):
        m = re.search(r"(\d+(?:\.\d+)?)\s*%", lbl)
        return float(m.group(1)) if m else 0.0

    taxable = taxable_t if taxable_t is not None else round(sum(l["taxable"] for l in lines), 2)
    cgst = cgst_t if cgst_t is not None else round(sum(l["cgst_amt"] for l in lines), 2)
    sgst = sgst_t if sgst_t is not None else round(sum(l["sgst_amt"] for l in lines), 2)
    igst = igst_t if igst_t is not None else round(sum(l["igst_amt"] for l in lines), 2)
    cgst_rate = label_rate(cgst_lbl) or next((l["cgst_pct"] for l in lines if l["cgst_pct"]), 0.0)
    sgst_rate = label_rate(sgst_lbl) or next((l["sgst_pct"] for l in lines if l["sgst_pct"]), 0.0)
    igst_rate = label_rate(igst_lbl) or next((l["igst_pct"] for l in lines if l["igst_pct"]), 0.0)
    if grand_t is None:
        warnings.append("'Total Amount After Tax' not read - calculated")
        grand_t = round(taxable + cgst + sgst + igst + (round_t or 0.0))
    # Round-off is recalculated so the voucher always balances to the paisa
    round_calc = round(grand_t - (taxable + cgst + sgst + igst), 2)

    # ---- Validation ----------------------------------------------------------
    if lines and abs(sum(l["taxable"] for l in lines) - taxable) > 0.01:
        warnings.append("Line taxable total differs from 'Total Amount before Tax'")
    if round_t is not None and abs(round_t - round_calc) > 0.01:
        warnings.append(f"Round-off on sheet ({round_t}) differs from calculated ({round_calc})")
    if cgst_rate and abs(taxable * cgst_rate / 100 - cgst) > 0.51:
        warnings.append("CGST amount does not match rate x taxable value")
    if sgst_rate and abs(taxable * sgst_rate / 100 - sgst) > 0.51:
        warnings.append("SGST amount does not match rate x taxable value")
    if abs(round_calc) > 1:
        warnings.append(f"Round-off is {round_calc} - check totals")

    return {
        "sheet": ws.title, "no": inv_no, "date": inv_date, "party": party, "address": address, "gstin": gstin,
        "state": state, "place_of_supply": place_of_supply,
        "taxable": taxable, "cgst": cgst, "sgst": sgst, "igst": igst,
        "cgst_rate": cgst_rate, "sgst_rate": sgst_rate, "igst_rate": igst_rate,
        "round_sheet": round_t, "round": round_calc, "total": grand_t,
        "narration": narration, "lines": lines, "warnings": warnings,
    }


# ----------------------------------------------------------------------------
# Automatic invoice numbers
# ----------------------------------------------------------------------------
def fy_suffix(d):
    """Indian financial year (Apr-Mar) of a date, e.g. 15-Dec-2026 -> '26-27'."""
    y = d.year if d.month >= 4 else d.year - 1
    return f"{y % 100:02d}-{(y + 1) % 100:02d}"


def assign_invoice_numbers(vouchers):
    if SORT_BY_DATE:
        vouchers.sort(key=lambda v: v["date"])          # stable sort keeps sheet order for same date
    counters = {}
    for v in vouchers:
        v["sheet_no"] = v["no"]
        if not AUTO_INVOICE_NUMBER:
            continue
        suffix = FY_SUFFIX or fy_suffix(v["date"])
        n = counters.get(suffix, START_NUMBER - 1) + 1
        counters[suffix] = n
        v["no"] = f"{n:0{NUMBER_DIGITS}d}/{suffix}"


# ----------------------------------------------------------------------------
# Tally XML
# ----------------------------------------------------------------------------
def xml_header(report_name):
    company = f"<SVCURRENTCOMPANY>{escape(COMPANY_NAME)}</SVCURRENTCOMPANY>" if COMPANY_NAME else ""
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n<ENVELOPE>\n <HEADER>\n'
        '  <TALLYREQUEST>Import Data</TALLYREQUEST>\n </HEADER>\n <BODY>\n  <IMPORTDATA>\n'
        f'   <REQUESTDESC>\n    <REPORTNAME>{report_name}</REPORTNAME>\n'
        f'    <STATICVARIABLES>{company}</STATICVARIABLES>\n   </REQUESTDESC>\n   <REQUESTDATA>\n'
    )


XML_FOOTER = "   </REQUESTDATA>\n  </IMPORTDATA>\n </BODY>\n</ENVELOPE>\n"


def a(x):
    return f"{x:.2f}"


def ledger_entry(name, amount, deemed_positive, is_party=False, bill_ref=None):
    s = "     <ALLLEDGERENTRIES.LIST>\n"
    s += f"      <LEDGERNAME>{escape(name)}</LEDGERNAME>\n"
    s += f"      <ISDEEMEDPOSITIVE>{'Yes' if deemed_positive else 'No'}</ISDEEMEDPOSITIVE>\n"
    if is_party:
        s += "      <ISPARTYLEDGER>Yes</ISPARTYLEDGER>\n"
    s += f"      <AMOUNT>{a(amount)}</AMOUNT>\n"
    if bill_ref:
        s += ("      <BILLALLOCATIONS.LIST>\n"
              f"       <NAME>{escape(bill_ref)}</NAME>\n"
              "       <BILLTYPE>New Ref</BILLTYPE>\n"
              f"       <AMOUNT>{a(amount)}</AMOUNT>\n"
              "      </BILLALLOCATIONS.LIST>\n")
    s += "     </ALLLEDGERENTRIES.LIST>\n"
    return s


def voucher_xml(v):
    d = v["date"].strftime("%Y%m%d")
    narr = f"Invoice No. {v['no']}"
    if v["narration"]:
        narr += " - " + "; ".join(v["narration"])
    s = '    <TALLYMESSAGE xmlns:UDF="TallyUDF">\n'
    s += f'     <VOUCHER VCHTYPE="{escape(VOUCHER_TYPE)}" ACTION="Create" OBJVIEW="Accounting Voucher View">\n'
    s += f"      <DATE>{d}</DATE>\n      <EFFECTIVEDATE>{d}</EFFECTIVEDATE>\n"
    s += f"      <VOUCHERTYPENAME>{escape(VOUCHER_TYPE)}</VOUCHERTYPENAME>\n"
    s += f"      <VOUCHERNUMBER>{escape(v['no'])}</VOUCHERNUMBER>\n"
    s += f"      <REFERENCE>{escape(v['no'])}</REFERENCE>\n"
    s += f"      <PARTYLEDGERNAME>{escape(v['party'])}</PARTYLEDGERNAME>\n"
    s += f"      <BASICBUYERNAME>{escape(v['party'])}</BASICBUYERNAME>\n"
    if v["gstin"]:
        s += f"      <PARTYGSTIN>{escape(v['gstin'])}</PARTYGSTIN>\n"
    if v["state"]:
        s += f"      <PLACEOFSUPPLY>{escape(v['state'])}</PLACEOFSUPPLY>\n"
    s += f"      <NARRATION>{escape(narr)}</NARRATION>\n"
    s += "      <PERSISTEDVIEW>Accounting Voucher View</PERSISTEDVIEW>\n"
    # Party (debit)
    s += ledger_entry(v["party"], -v["total"], True, is_party=True,
                      bill_ref=v["no"] if USE_BILL_ALLOCATIONS else None)
    # Sales (credit)
    s += ledger_entry(SALES_LEDGER, v["taxable"], False)
    if v["cgst"]:
        s += ledger_entry(CGST_LEDGER, v["cgst"], False)
    if v["sgst"]:
        s += ledger_entry(SGST_LEDGER, v["sgst"], False)
    if v["igst"]:
        s += ledger_entry(IGST_LEDGER, v["igst"], False)
    if abs(v["round"]) >= 0.005:
        # negative round-off = debit entry, positive = credit entry
        s += ledger_entry(ROUNDOFF_LEDGER, v["round"], v["round"] < 0)
    s += "     </VOUCHER>\n    </TALLYMESSAGE>\n"
    return s


def masters_xml(parties):
    s = xml_header("All Masters")
    for p in parties.values():
        s += ('    <TALLYMESSAGE xmlns:UDF="TallyUDF">\n'
              f'     <LEDGER NAME="{escape(p["name"], {chr(34): "&quot;"})}" ACTION="Create">\n'
              f'      <NAME.LIST><NAME>{escape(p["name"])}</NAME></NAME.LIST>\n'
              f'      <PARENT>{escape(PARTY_GROUP)}</PARENT>\n'
              '      <ISBILLWISEON>Yes</ISBILLWISEON>\n'
              '      <COUNTRYNAME>India</COUNTRYNAME>\n')
        if p["state"]:
            s += f'      <LEDSTATENAME>{escape(p["state"])}</LEDSTATENAME>\n'
        if p["gstin"]:
            s += (f'      <PARTYGSTIN>{escape(p["gstin"])}</PARTYGSTIN>\n'
                  '      <GSTREGISTRATIONTYPE>Regular</GSTREGISTRATIONTYPE>\n')
        else:
            s += '      <GSTREGISTRATIONTYPE>Unregistered</GSTREGISTRATIONTYPE>\n'
        s += "     </LEDGER>\n    </TALLYMESSAGE>\n"
    if CREATE_FIXED_LEDGERS_IN_MASTERS:
        fixed = [
            (SALES_LEDGER, "Sales Accounts", ""),
            (CGST_LEDGER, "Duties & Taxes", "Central Tax"),
            (SGST_LEDGER, "Duties & Taxes", "State Tax"),
            (IGST_LEDGER, "Duties & Taxes", "Integrated Tax"),
            (ROUNDOFF_LEDGER, "Indirect Expenses", ""),
        ]
        for name, parent, head in fixed:
            s += ('    <TALLYMESSAGE xmlns:UDF="TallyUDF">\n'
                  f'     <LEDGER NAME="{escape(name)}" ACTION="Create">\n'
                  f'      <NAME.LIST><NAME>{escape(name)}</NAME></NAME.LIST>\n'
                  f'      <PARENT>{escape(parent)}</PARENT>\n')
            if head:
                s += f"      <TAXTYPE>GST</TAXTYPE>\n      <GSTDUTYHEAD>{head}</GSTDUTYHEAD>\n"
            s += "     </LEDGER>\n    </TALLYMESSAGE>\n"
    return s + XML_FOOTER


# ----------------------------------------------------------------------------
# Excel output
# ----------------------------------------------------------------------------
FONT = "Arial"
HDR_FILL = PatternFill("solid", start_color="1F4E78")
HDR_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name=FONT, size=10)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = "#,##0.00"


def write_table(wb, title, headers, rows, widths=None, money_cols=(), date_cols=(), pct_cols=()):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font, cell.fill, cell.border = HDR_FONT, HDR_FILL, BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in rows:
        ws.append(row)
    for r in range(2, ws.max_row + 1):
        is_blank = all(ws.cell(row=r, column=c).value in (None, "") for c in range(1, len(headers) + 1))
        if is_blank:
            continue
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r, column=c)
            cell.font, cell.border = BODY_FONT, BORDER
            h = headers[c - 1]
            if h in money_cols:
                cell.number_format = MONEY
            elif h in date_cols:
                cell.number_format = "dd-mm-yyyy"
            elif h in pct_cols:
                cell.number_format = "0.##"
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30
    for i, h in enumerate(headers, 1):
        w = (widths or {}).get(h)
        if w is None:
            longest = max([len(str(h))] + [len(str(ws.cell(row=r, column=i).value or "")) for r in range(2, min(ws.max_row, 80) + 1)])
            w = min(max(longest + 2, 10), 45)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.auto_filter.ref = ws.dimensions
    return ws


def build_audit_sheet(wb, audit):
    rows = []
    for e in audit:
        inv = e["inv"]
        if inv is None:
            rows.append([e["sheet"], "SKIPPED", "", "", "", "", "", 0, None, None, e["note"]])
            continue
        if e["note"]:
            status, notes = "SKIPPED", e["note"]
        elif inv["warnings"]:
            status, notes = "CHECK", "; ".join(inv["warnings"])
        else:
            status, notes = "OK", ""
        rows.append([e["sheet"], status, inv["no"], inv.get("sheet_no", ""), inv["date"], inv["party"],
                     inv["gstin"], len(inv["lines"]), inv["taxable"], inv["total"], notes])
    ws = write_table(wb, "Sheet_Audit",
                     ["Source Sheet", "Status", "Tally Invoice No", "Number in Sheet", "Date", "Party", "GSTIN",
                      "Line Items", "Taxable", "Invoice Total", "Notes"],
                     rows, money_cols={"Taxable", "Invoice Total"}, date_cols={"Date"}, widths={"Notes": 80})
    red = PatternFill("solid", start_color="FFC7CE")
    yellow = PatternFill("solid", start_color="FFEB9C")
    for rr in range(2, ws.max_row + 1):
        cell = ws.cell(row=rr, column=2)
        if cell.value == "SKIPPED":
            cell.fill = red
        elif cell.value == "CHECK":
            cell.fill = yellow
    ok = sum(1 for r in rows if r[1] == "OK")
    ws.cell(row=ws.max_row + 2, column=1, value="Summary").font = Font(name=FONT, bold=True, size=10)
    ws.cell(row=ws.max_row + 1, column=1, value=f"Sheets in workbook: {len(rows)}   OK: {ok}   "
            f"CHECK: {sum(1 for r in rows if r[1] == 'CHECK')}   SKIPPED: {sum(1 for r in rows if r[1] == 'SKIPPED')}")
    return ws


def build_single_sheet_workbook(vouchers, problems, out_path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    parties = OrderedDict()
    seen = {}
    for v in vouchers:
        key = v["party"].upper()
        if key and key not in parties:
            parties[key] = {"name": v["party"], "gstin": v["gstin"], "state": v["state"]}
        seen.setdefault(v["no"], []).append(v["sheet"])

    headers = [
        "Voucher Date", "Voucher Type", "Invoice No", "Reference No",
        "Party Ledger Name", "Address", "Party GSTIN", "Party State", "Place of Supply (State)",
        "Sales Ledger", "Sr No", "Description", "HSN/SAC", "Qty", "Rate", "Amount", "Taxable Value",
        "CGST Ledger", "CGST %", "CGST Amount",
        "SGST Ledger", "SGST %", "SGST Amount",
        "IGST Ledger", "IGST %", "IGST Amount",
        "Line Total", "Round Off Ledger", "Round Off Amount",
        "Invoice Taxable", "Invoice Total", "Narration",
        "Source Sheet", "Invoice No in Sheet", "Status", "Notes",
    ]

    blank_row = [None] * len(headers)
    rows = []
    for idx_v, v in enumerate(vouchers):
        if idx_v > 0 and BLANK_ROWS_BETWEEN_BILLS > 0:
            for _ in range(BLANK_ROWS_BETWEEN_BILLS):
                rows.append(blank_row)
        notes_list = list(v["warnings"])
        if len(seen[v["no"]]) > 1:
            notes_list.append("Duplicate invoice number on sheets: " + ", ".join(seen[v["no"]]))
        status = "CHECK" if notes_list else "OK"
        notes = "; ".join(notes_list)
        narr = f"Invoice No. {v['no']}" + (" - " + "; ".join(v["narration"]) if v["narration"] else "")
        place_of_supply = v["place_of_supply"] or v["state"]
        lines = v["lines"] or [{
            "sr": None, "desc": "", "hsn": "", "qty": None, "rate": None, "amount": None,
            "taxable": None, "cgst_pct": v["cgst_rate"], "cgst_amt": v["cgst"],
            "sgst_pct": v["sgst_rate"], "sgst_amt": v["sgst"],
            "igst_pct": v["igst_rate"], "igst_amt": v["igst"], "line_total": None,
        }]
        for l in lines:
            rows.append([
                v["date"], VOUCHER_TYPE, v["no"], v["no"],
                v["party"], v.get("address", ""), v["gstin"], v["state"], place_of_supply,
                SALES_LEDGER, l["sr"], l["desc"], l["hsn"], l["qty"], l["rate"], l["amount"], l["taxable"],
                CGST_LEDGER, l["cgst_pct"], l["cgst_amt"],
                SGST_LEDGER, l["sgst_pct"], l["sgst_amt"],
                IGST_LEDGER, l["igst_pct"], l["igst_amt"],
                l["line_total"], ROUNDOFF_LEDGER, v["round"],
                v["taxable"], v["total"], narr,
                v["sheet"], v.get("sheet_no", ""), status, notes,
            ])

    for sheet, msg in problems:
        if rows and BLANK_ROWS_BETWEEN_BILLS > 0:
            for _ in range(BLANK_ROWS_BETWEEN_BILLS):
                rows.append(blank_row)
        rows.append([
            None, "", "", "", "", "", "", "", "", "", None, "", "", None, None, None, None,
            "", None, None, "", None, None, "", None, None, None, "", None,
            None, None, "", sheet, "", "SKIPPED", msg,
        ])

    ws = write_table(
        wb, SINGLE_SHEET_NAME, headers, rows,
        date_cols={"Voucher Date"},
        money_cols={
            "Rate", "Amount", "Taxable Value",
            "CGST Amount", "SGST Amount", "IGST Amount",
            "Line Total", "Round Off Amount", "Invoice Taxable", "Invoice Total",
        },
        pct_cols={"CGST %", "SGST %", "IGST %"},
        widths={"Address": 45, "Description": 40, "Narration": 35, "Notes": 60},
    )

    red = PatternFill("solid", start_color="FFC7CE")
    yellow = PatternFill("solid", start_color="FFEB9C")
    status_col = headers.index("Status") + 1
    for rr in range(2, ws.max_row + 1):
        cell = ws.cell(row=rr, column=status_col)
        if cell.value == "SKIPPED":
            cell.fill = red
        elif cell.value == "CHECK":
            cell.fill = yellow

    wb.save(out_path)
    return parties


def build_workbook(vouchers, problems, out_path, audit=()):
    if SINGLE_SHEET_ONLY:
        return build_single_sheet_workbook(vouchers, problems, out_path)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    vh = ["Voucher Date", "Voucher Type", "Voucher Number", "Reference No", "Party Ledger Name",
          "Party GSTIN", "Party State", "Place of Supply (State)", "Sales Ledger", "Taxable Amount",
          "CGST Ledger", "CGST Rate %", "CGST Amount", "SGST Ledger", "SGST Rate %", "SGST Amount",
          "IGST Ledger", "IGST Rate %", "IGST Amount", "Round Off Ledger", "Round Off Amount",
          "Invoice Total", "Narration", "Source Sheet", "Invoice No in Sheet"]
    vrows = []
    for v in vouchers:
        narr = f"Invoice No. {v['no']}" + (" - " + "; ".join(v["narration"]) if v["narration"] else "")
        vrows.append([v["date"], VOUCHER_TYPE, v["no"], v["no"], v["party"], v["gstin"], v["state"], v["state"],
                      SALES_LEDGER, v["taxable"], CGST_LEDGER, v["cgst_rate"], v["cgst"], SGST_LEDGER,
                      v["sgst_rate"], v["sgst"], IGST_LEDGER, v["igst_rate"], v["igst"], ROUNDOFF_LEDGER,
                      v["round"], v["total"], narr, v["sheet"], v.get("sheet_no", "")])
    write_table(wb, "Tally_Vouchers", vh, vrows,
                money_cols={"Taxable Amount", "CGST Amount", "SGST Amount", "IGST Amount", "Round Off Amount", "Invoice Total"},
                date_cols={"Voucher Date"}, pct_cols={"CGST Rate %", "SGST Rate %", "IGST Rate %"})

    lh = ["Source Sheet", "Invoice No", "Sr No", "Description", "HSN/SAC", "Qty", "Rate", "Amount", "Taxable Value",
          "CGST %", "CGST Amount", "SGST %", "SGST Amount", "IGST %", "IGST Amount", "Line Total"]
    lrows = []
    for v in vouchers:
        for l in v["lines"]:
            lrows.append([v["sheet"], v["no"], l["sr"], l["desc"], l["hsn"], l["qty"], l["rate"], l["amount"],
                          l["taxable"], l["cgst_pct"], l["cgst_amt"], l["sgst_pct"], l["sgst_amt"],
                          l["igst_pct"], l["igst_amt"], l["line_total"]])
    write_table(wb, "Line_Items", lh, lrows,
                money_cols={"Rate", "Amount", "Taxable Value", "CGST Amount", "SGST Amount", "IGST Amount", "Line Total"},
                pct_cols={"CGST %", "SGST %", "IGST %"})

    if CREATE_FLAT_SHEET:
        fh = ["Voucher Date", "Invoice No", "Party", "Party GSTIN", "State", "Sr No", "Description", "HSN/SAC",
              "Qty", "Rate", "Amount", "Taxable Value", "CGST %", "CGST Amount", "SGST %", "SGST Amount",
              "IGST %", "IGST Amount", "Line Total", "Invoice Taxable", "Invoice Total"]
        frows = []
        for v in vouchers:
            for l in v["lines"]:
                frows.append([v["date"], v["no"], v["party"], v["gstin"], v["state"], l["sr"], l["desc"], l["hsn"],
                              l["qty"], l["rate"], l["amount"], l["taxable"], l["cgst_pct"], l["cgst_amt"],
                              l["sgst_pct"], l["sgst_amt"], l["igst_pct"], l["igst_amt"], l["line_total"],
                              v["taxable"], v["total"]])
        write_table(wb, "All_Invoices", fh, frows, date_cols={"Voucher Date"},
                    money_cols={"Rate", "Amount", "Taxable Value", "CGST Amount", "SGST Amount", "IGST Amount",
                                "Line Total", "Invoice Taxable", "Invoice Total"},
                    pct_cols={"CGST %", "SGST %", "IGST %"})

    parties = OrderedDict()
    for v in vouchers:
        key = v["party"].upper()
        if key and key not in parties:
            parties[key] = {"name": v["party"], "gstin": v["gstin"], "state": v["state"]}
    prows = [[p["name"], PARTY_GROUP, p["gstin"], p["state"], "Regular" if p["gstin"] else "Unregistered",
              "India", "Yes"] for p in parties.values()]
    write_table(wb, "Party_Ledgers", ["Ledger Name", "Under Group", "GSTIN", "State", "GST Registration Type",
                                      "Country", "Maintain Bill-wise"], prows)

    # Validation
    seen = {}
    for v in vouchers:
        seen.setdefault(v["no"], []).append(v["sheet"])
    chk_rows = []
    for v in vouchers:
        notes = list(v["warnings"])
        if len(seen[v["no"]]) > 1:
            notes.append("Duplicate invoice number on sheets: " + ", ".join(seen[v["no"]]))
        chk_rows.append([v["sheet"], v["no"], v["party"], v["taxable"], v["cgst"] + v["sgst"] + v["igst"],
                         v["round"], v["total"], "CHECK" if notes else "OK", "; ".join(notes)])
    for sheet, msg in problems:
        chk_rows.append([sheet, "", "", None, None, None, None, "SKIPPED", msg])
    ws = write_table(wb, "Validation",
                     ["Source Sheet", "Invoice No", "Party", "Taxable", "Total GST", "Round Off", "Invoice Total", "Status", "Notes"],
                     chk_rows, money_cols={"Taxable", "Total GST", "Round Off", "Invoice Total"},
                     widths={"Notes": 70})
    n = len(vouchers)
    if n:
        r = ws.max_row + 2
        ws.cell(row=r, column=3, value="TOTAL (formula)").font = Font(name=FONT, bold=True, size=10)
        for col in (4, 5, 6, 7):
            L = get_column_letter(col)
            cell = ws.cell(row=r, column=col, value=f"=SUM({L}2:{L}{n + 1})")
            cell.font, cell.number_format = Font(name=FONT, bold=True, size=10), MONEY
        ws.cell(row=r + 1, column=3, value="Invoices read").font = Font(name=FONT, bold=True, size=10)
        ws.cell(row=r + 1, column=4, value=f"=COUNTA(B2:B{n + 1})").font = Font(name=FONT, bold=True, size=10)
        red = PatternFill("solid", start_color="FFC7CE")
        for rr in range(2, ws.max_row + 1):
            if ws.cell(row=rr, column=8).value in ("CHECK", "SKIPPED"):
                ws.cell(row=rr, column=8).fill = red
    build_audit_sheet(wb, audit)
    wb.save(out_path)
    return parties


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def find_input_file():
    """1) command-line argument  2) INPUT_FILE above  3) the only .xlsx next to this script
    4) a file-picker window."""
    if len(sys.argv) > 1:
        return sys.argv[1].strip('"')
    if INPUT_FILE:
        return INPUT_FILE
    here = os.path.dirname(os.path.abspath(__file__))
    skip = {OUTPUT_XLSX.lower()}
    found = [f for f in os.listdir(here)
             if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$") and f.lower() not in skip]
    if len(found) == 1:
        return os.path.join(here, found[0])
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        chosen = filedialog.askopenfilename(title="Select the invoice Excel file",
                                            filetypes=[("Excel files", "*.xlsx *.xlsm")])
        root.destroy()
        return chosen
    except Exception:
        return ""


def main():
    global OUTPUT_XLSX, VOUCHERS_XML, MASTERS_XML
    path = find_input_file()
    if not path or not os.path.exists(path):
        sys.exit(f"Input file not found: {path!r}\nSet INPUT_FILE at the top of the script, "
                 "or run: python tally_converter.py \"C:\\path\\invoices.xlsx\"")
    out_dir = os.path.dirname(os.path.abspath(path))
    OUTPUT_XLSX = os.path.join(out_dir, os.path.basename(OUTPUT_XLSX))
    VOUCHERS_XML = os.path.join(out_dir, os.path.basename(VOUCHERS_XML))
    MASTERS_XML = os.path.join(out_dir, os.path.basename(MASTERS_XML))
    print(f"Reading: {path}")
    wb = openpyxl.load_workbook(path, data_only=True)   # data_only -> reads the calculated values
    vouchers, problems, audit = [], [], []
    for ws in wb.worksheets:
        try:
            inv = parse_sheet(ws)
        except Exception as exc:  # keep going, report at the end
            problems.append((ws.title, f"Error while reading: {exc}"))
            audit.append({"sheet": ws.title, "inv": None, "note": f"Error while reading: {exc}"})
            continue
        if inv is None:
            problems.append((ws.title, "No 'Invoice No' found - sheet skipped"))
            audit.append({"sheet": ws.title, "inv": None, "note": "No 'Invoice No' label found - sheet skipped"})
        elif inv["date"] is None or not inv["party"]:
            msg = "Missing date or party - sheet skipped: " + "; ".join(inv["warnings"])
            problems.append((ws.title, msg))
            audit.append({"sheet": ws.title, "inv": inv, "note": msg})
        else:
            vouchers.append(inv)
            audit.append({"sheet": ws.title, "inv": inv, "note": ""})

    if not vouchers:
        sys.exit("No invoices could be read. Check the sheet layout.")

    assign_invoice_numbers(vouchers)
    parties = build_workbook(vouchers, problems, OUTPUT_XLSX, audit)

    created = [OUTPUT_XLSX]
    if GENERATE_XML:
        with open(VOUCHERS_XML, "w", encoding="utf-8") as f:
            f.write(xml_header("Vouchers"))
            for v in vouchers:
                f.write(voucher_xml(v))
            f.write(XML_FOOTER)
        with open(MASTERS_XML, "w", encoding="utf-8") as f:
            f.write(masters_xml(parties))
        created.extend([VOUCHERS_XML, MASTERS_XML])

    flagged = [v for v in vouchers if v["warnings"]]
    check_where = SINGLE_SHEET_NAME if SINGLE_SHEET_ONLY else "Validation"
    print(f"Invoices read     : {len(vouchers)} of {len(wb.worksheets)} sheets")
    print(f"Unique parties    : {len(parties)}")
    print(f"Total taxable     : {sum(v['taxable'] for v in vouchers):,.2f}")
    print(f"Total GST         : {sum(v['cgst'] + v['sgst'] + v['igst'] for v in vouchers):,.2f}")
    print(f"Total invoice amt : {sum(v['total'] for v in vouchers):,.2f}")
    print(f"Needs checking    : {len(flagged)} invoice(s), {len(problems)} sheet(s) skipped  (see '{check_where}' sheet)")
    print(f"\nCreated: {', '.join(created)}")


if __name__ == "__main__":
    main()