"""
German-Language Invoice Extraction Pipeline
PDF (Rechnung) -> validated, structured CSV / Excel

Extracts header metadata and line items from a German-language invoice,
normalizes Swiss/German number formatting, and validates that the parsed
line items reconcile with the stated net total.
"""
import re
import sys
import pdfplumber
import pandas as pd

# --- German field labels we look for -------------------------------------
HEADER_PATTERNS = {
    "invoice_number": r"Rechnungsnummer:\s*([0-9\-]+)",
    "invoice_date":   r"Rechnungsdatum:\s*([0-9.]+)",
    "delivery_date":  r"Lieferdatum:\s*([0-9.]+)",
    "customer_no":    r"Kundennummer:\s*([A-Z0-9\-]+)",
    "vat_id":         r"USt-IdNr\.?:\s*([A-Z0-9.\-]+)",
    "net_amount":     r"Nettobetrag:\s*([0-9'.,]+)",
    "vat_amount":     r"MwSt[^:]*:\s*([0-9'.,]+)",
    "gross_amount":   r"Gesamtbetrag[^:]*:\s*([0-9'.,]+)",
    "iban":           r"IBAN:\s*([A-Z0-9 ]+?)(?:\s*·|\s*Bank)",
    "due_date":       r"zahlbar bis\s*([0-9.]+)",
}

def to_number(s):
    """Swiss/German amount -> float. 1'234.50 or 1.234,50 -> 1234.50"""
    s = s.strip().replace("'", "").replace(" ", "")
    if "," in s and "." in s:          # 1.234,50  (DE)
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:                      # 1234,50
        s = s.replace(",", ".")
    return float(s)

def extract_header(text):
    out = {}
    for key, pat in HEADER_PATTERNS.items():
        m = re.search(pat, text)
        if not m:
            out[key] = None
            continue
        val = m.group(1).strip()
        if key in ("net_amount", "vat_amount", "gross_amount"):
            val = to_number(val)
        elif key == "iban":
            val = re.sub(r"\s+", " ", val).strip()
        out[key] = val
    return out

ITEM_RE = re.compile(
    r"^(\d+)\s+(.+?)\s+([\d'.,]+)\s+([\d'.,]+)\s+([\d'.,]+)$"
)

def extract_line_items(text):
    """Parse '{pos} {description} {qty} {unit_price} {line_total}' lines."""
    rows = []
    for line in text.splitlines():
        m = ITEM_RE.match(line.strip())
        if not m:
            continue
        rows.append({
            "position":    int(m.group(1)),
            "description": m.group(2).strip(),
            "quantity":    to_number(m.group(3)),
            "unit_price":  to_number(m.group(4)),
            "line_total":  to_number(m.group(5)),
        })
    return rows

def main(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        page = pdf.pages[0]
        text = page.extract_text()
        header = extract_header(text)
        items = extract_line_items(text)

    df_items = pd.DataFrame(items)

    # --- validation: do the line items reconcile with the net total? -----
    computed_net = round(df_items["line_total"].sum(), 2)
    stated_net = header.get("net_amount")
    reconciled = stated_net is not None and abs(computed_net - stated_net) < 0.01

    # --- outputs ---------------------------------------------------------
    df_header = pd.DataFrame([header])
    df_items.to_csv("out_line_items.csv", index=False)
    with pd.ExcelWriter("out_invoice.xlsx") as xl:
        df_header.to_excel(xl, sheet_name="Header", index=False)
        df_items.to_excel(xl, sheet_name="LineItems", index=False)

    # --- report ----------------------------------------------------------
    print("=" * 60)
    print("EXTRACTED HEADER")
    print("=" * 60)
    for k, v in header.items():
        print(f"  {k:15}: {v}")
    print("\n" + "=" * 60)
    print(f"LINE ITEMS ({len(df_items)} rows)")
    print("=" * 60)
    print(df_items.to_string(index=False))
    print("\n" + "=" * 60)
    print("VALIDATION")
    print("=" * 60)
    print(f"  Sum of line items : {computed_net:,.2f}")
    print(f"  Stated net amount : {stated_net:,.2f}")
    print(f"  Reconciled        : {'YES ✓' if reconciled else 'NO ✗'}")
    print("\nSaved: out_line_items.csv, out_invoice.xlsx")

if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "Rechnung_Muster.pdf")
