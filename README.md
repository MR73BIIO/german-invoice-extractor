# German Invoice Extractor
Extracts structured data from German-language invoice PDFs (Rechnungen)
into validated CSV/Excel. Parses header fields, normalizes Swiss/German
number formats, and checks that line items reconcile with the net total.

## Run
    pip install pdfplumber pandas openpyxl
    python extract_invoice.py Rechnung_Muster.pdf
