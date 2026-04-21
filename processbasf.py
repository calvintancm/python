"""
BASF Delivery Order (DO) PDF Extractor
=======================================
Extracts all key fields from BASF Delivery Order PDFs.
Outputs: JSON, Excel (.xlsx), and CSV.

Usage:
    python do_extractor.py <pdf_file>
    python do_extractor.py ./folder_of_pdfs/
    python do_extractor.py DO_*.pdf

Requirements:
    pip install pdfplumber pandas openpyxl
"""

import re
import json
import sys
import os
import glob
from pathlib import Path
from datetime import datetime

try:
    import pdfplumber
except ImportError:
    sys.exit("Missing: pip install pdfplumber")

try:
    import pandas as pd
except ImportError:
    sys.exit("Missing: pip install pandas openpyxl")


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def grep(pattern, text, group=1, default=""):
    m = re.search(pattern, text, re.IGNORECASE)
    return m.group(group).strip() if m else default


def grep_after(label, text, stop_labels=None, default=""):
    idx = text.lower().find(label.lower())
    if idx == -1:
        return default
    after = text[idx + len(label):]
    after = re.sub(r"^\s*[:\-]?\s*", "", after)
    if stop_labels:
        for sl in stop_labels:
            si = after.lower().find(sl.lower())
            if si != -1:
                after = after[:si]
    return " ".join(after.split()).strip()


def clean_address_block(raw):
    lines = []
    for line in raw.strip().splitlines():
        line = line.strip()
        if not line:
            continue
        if re.match(
            r"(Received in Good|Company.s Stamp|_{3,}|\* CONTINUE \*|"
            r"DELIVERY ORDER$|BASF South East|Registration No\.|"
            r"128 Beach Road|Telephone:)",
            line, re.IGNORECASE
        ):
            break
        lines.append(line)
    return " | ".join(lines)


# ─────────────────────────────────────────────────────────────────────────────
# ADDRESS PARSER  (2-column table layout)
# ─────────────────────────────────────────────────────────────────────────────

_RIGHT_COL = re.compile(
    r"\s+(DELIVERY ORDER TYPE|DELIVERY ORDER DATE|DELIVERY ORDER NO\.|"
    r"SALES ORDER NO\.|INTERNAL REF NO\.|CUSTOMER P\.O\.|"
    r"TERM OF PAYMENT|TERM OF DELIVERY|MODE OF TRANSPORT|"
    r"ETA DESTINATION|CREATED BY|TELEPHONE NO\.|PAGE\s*:|"
    r"PRINTED ON|ARRIVAL PORT)\s*[:\-].*$",
    re.IGNORECASE
)


def parse_addresses(full_text):
    bill_lines, ship_lines = [], []
    block_m = re.search(
        r"(BILL TO\s*:\s*\d+.*?)(?=ORIGIN/BATCH NO\.)",
        full_text, re.DOTALL | re.IGNORECASE
    )
    if not block_m:
        return "", ""

    in_bill = in_ship = False
    for line in block_m.group(1).splitlines():
        if re.match(r"BILL TO\s*:", line, re.IGNORECASE):
            in_bill, in_ship = True, False
            continue
        if re.match(r"SHIP TO\s*:", line, re.IGNORECASE):
            in_bill, in_ship = False, True
            continue

        left = _RIGHT_COL.sub("", line).strip()
        if not left:
            continue
        if re.match(r"(TERM OF PAYMENT|TERM OF DELIVERY|PAGE\s*:|PRINTED ON|ARRIVAL PORT)", left, re.IGNORECASE):
            continue

        if in_bill:
            bill_lines.append(left)
        elif in_ship:
            # Strip any trailing PAGE / PRINTED / ARRIVAL noise that wasn't caught
            left = re.sub(r"\s+(PAGE\s*:|PRINTED ON|ARRIVAL PORT).*$", "", left, flags=re.IGNORECASE).strip()
            if not left:
                continue
            ship_lines.append(left)

    return " | ".join(bill_lines), " | ".join(ship_lines)


# ─────────────────────────────────────────────────────────────────────────────
# LINE-ITEM PARSER
# ─────────────────────────────────────────────────────────────────────────────

def parse_line_items(full_text):
    items = []
    seen_keys = set()

    table_sections = re.findall(
        r"ORIGIN/BATCH NO\.\s+PRODUCT\s+UB\s+PLNT/SLOC\s+QTY BY PACK SIZE\s+TOTAL QTY\s*\n"
        r"(.*?)(?=MATERIAL STAGE|ADDITIONAL INSTRUCTIONS|CoA Forward Type|"
        r"TOTAL NUMBER OF PACKAGES|B/L CONSIGNEE|Received in Good|\Z)",
        full_text, re.DOTALL | re.IGNORECASE
    )

    for section in table_sections:
        lines = section.strip().splitlines()
        i = 0
        while i < len(lines):
            line = lines[i].strip()

            row_m = re.match(
                r"^(\S+)\s+"                        # origin
                r"(\d{5,})\s+"                      # product code
                r"(\w+)\s+"                         # UB
                r"(\w+/\w+)\s+"                     # PLNT/SLOC
                r"(\d+\s*[Xx]\s*[\d,\.]+)\s+"      # qty by pack
                r"([\d,\.]+\s*KG)",                 # total qty
                line, re.IGNORECASE
            )

            if row_m:
                origin       = row_m.group(1)
                product_code = row_m.group(2)
                ub           = row_m.group(3)
                plnt_sloc    = row_m.group(4)
                qty_pack     = row_m.group(5).strip()
                total_qty    = row_m.group(6).strip()

                batch_no = product_name = packing = ""

                if i + 1 < len(lines):
                    next_line = lines[i + 1].strip()
                    next_m = re.match(r"^(0*\d{7,})\s+(.*)", next_line)
                    if next_m:
                        batch_no     = next_m.group(1)
                        product_name = next_m.group(2).strip()
                        i += 1

                if i + 1 < len(lines):
                    pk_line = lines[i + 1].strip()
                    if re.match(r"^\d+KG\s+\w+", pk_line, re.IGNORECASE):
                        packing = pk_line
                        i += 1

                key = (batch_no, product_code, qty_pack)
                if key not in seen_keys:
                    seen_keys.add(key)
                    items.append({
                        "origin":           origin,
                        "batch_no":         batch_no,
                        "product_code":     product_code,
                        "product_name":     product_name,
                        "ub":               ub,
                        "plnt_sloc":        plnt_sloc,
                        "qty_by_pack_size": qty_pack,
                        "total_qty":        total_qty,
                        "packing":          packing,
                    })
            i += 1

    customer_material = grep(r"CUSTOMER MATERIAL\s*[:\-]\s*(\S+)", full_text)
    bhkl_so_no        = grep(r"BHKL SO NO\s*[:\-]\s*(\S+)", full_text)
    for item in items:
        item["customer_material"] = customer_material
        item["bhkl_so_no"]        = bhkl_so_no

    return items


# ─────────────────────────────────────────────────────────────────────────────
# MAIN EXTRACTOR
# ─────────────────────────────────────────────────────────────────────────────

def extract_do(pdf_path):
    full_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            full_text += (page.extract_text() or "") + "\n"

    d = {
        "source_file":  os.path.basename(pdf_path),
        "extracted_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

    # Core order fields
    d["delivery_order_no"]   = grep(r"DELIVERY ORDER NO\.\s*[:\-]\s*(\S+)", full_text)
    d["delivery_order_date"] = grep(r"DELIVERY ORDER DATE\s*[:\-]\s*(\S+)", full_text)
    d["delivery_order_type"] = grep(r"DELIVERY ORDER TYPE\s*[:\-]\s*(.+)",  full_text)
    d["sales_order_no"]      = grep(r"SALES ORDER NO\.\s*[:\-]\s*(\S+)",    full_text)
    d["internal_ref_no"]     = grep(r"INTERNAL REF NO\.\s*[:\-]\s*(\S+)",   full_text)
    d["customer_po"]         = grep(r"CUSTOMER P\.O\.\s*[:\-]\s*(\S+)",     full_text)
    d["term_of_payment"]     = grep(r"TERM OF PAYMENT\s*[:\-]\s*(.+)",      full_text)
    d["term_of_delivery"]    = grep(r"TERM OF DELIVERY\s*[:\-]\s*(.+)",     full_text)
    d["mode_of_transport"]   = grep(r"MODE OF TRANSPORT\s*[:\-]\s*(.+)",    full_text)
    d["eta_destination"]     = grep(r"ETA DESTINATION\s*[:\-]\s*(\S+)",     full_text)
    d["arrival_port"]        = grep(r"ARRIVAL PORT\s*[:\-]\s*(.+)",         full_text)
    d["created_by"]          = grep(r"CREATED BY\s*[:\-]\s*(.+)",           full_text)
    d["telephone_no"]        = grep(r"TELEPHONE NO\.\s*[:\-]\s*(.+)",       full_text)

    # SHIP TO number only (e.g. 6334908)
    d["ship_to_no"] = grep(r"SHIP TO\s*[:\-]\s*(\d+)", full_text)

    # Addresses
    d["bill_to"], d["ship_to"] = parse_addresses(full_text)

    # Line items
    d["line_items"] = parse_line_items(full_text)

    # Totals
    d["total_packages"] = grep(r"TOTAL\s+(\d+)\s+PACKAGES", full_text)
    d["total_qty_kg"]   = grep(r"TOTAL\s+\d+\s+PACKAGES\s+([\d,\.]+\s*KG)", full_text)

    # Label notes
    d["ghs_label"]           = "TH GHS LABEL REQUIRED" if "TH GHS LABEL REQUIRED" in full_text else ""
    d["ispm15"]              = grep(r"ISPM15\s*[:\-]\s*(.+)", full_text)
    d["cert_of_origin"]      = grep(r"Certif\. of Origin\s*[:\-]\s*(.+)", full_text)
    d["packages_per_pallet"] = grep(r"PACKAGES PER PALLET\s*[:\-]?\s*\n\s*(\d+)", full_text)

    # Instruction fields
    d["asia_header_text"] = grep_after(
        "Asia Header Text:", full_text,
        stop_labels=["SHIPPING INSTRUCTION:", "FORWARDING INSTRUCTION:"]
    )
    d["shipping_instruction"] = grep_after(
        "SHIPPING INSTRUCTION:", full_text,
        stop_labels=["FORWARDING INSTRUCTION:", "EXTERNAL FORWARDING", "COA TYPE:"]
    )
    d["forwarding_instruction"] = grep_after(
        "FORWARDING INSTRUCTION:", full_text,
        stop_labels=["EXTERNAL FORWARDING INSTRUCTION:", "COA TYPE:"]
    )
    d["external_forwarding_instruction"] = grep_after(
        "EXTERNAL FORWARDING INSTRUCTION:", full_text,
        stop_labels=["COA TYPE:", "ADDITIONAL"]
    )
    d["coa_type"] = grep_after(
        "COA TYPE:", full_text,
        stop_labels=["CoA Forward Type:", "TOTAL NUMBER", "B/L CONSIGNEE", "Received in Good Order"]
    )
    d["coa_forward_type"] = grep_after(
        "CoA Forward Type:", full_text,
        stop_labels=["TOTAL NUMBER", "B/L CONSIGNEE", "ADDITIONAL SHIPPING"]
    )

    # B/L Consignee
    bl_m = re.search(
        r"B/L CONSIGNEE\s*[:\-]?\s*\n(.*?)(?=NOTIFY PARTY|$)",
        full_text, re.DOTALL | re.IGNORECASE
    )
    if bl_m:
        bl_lines = [l.strip() for l in bl_m.group(1).splitlines() if l.strip()]
        # Some company names span 2 lines (e.g. "The Egyptian Ethylene and / Derivatives Co ETHYDCO")
        # Join up to first 2 lines if second line looks like a company name continuation
        if len(bl_lines) >= 2 and not re.match(
            r"^(El-|K\.M|[A-Z]{2,}\s+\d|BANGKOK|SINGAPORE|THAILAND|EGYPT|MALAYSIA)",
            bl_lines[1], re.IGNORECASE
        ):
            d["bl_consignee_name"] = bl_lines[0] + " " + bl_lines[1]
        else:
            d["bl_consignee_name"] = bl_lines[0] if bl_lines else ""
        d["bl_consignee_address"] = clean_address_block(bl_m.group(1))
    else:
        d["bl_consignee_name"]    = ""
        d["bl_consignee_address"] = ""

    # Notify Party 1
    np_m = re.search(
        r"NOTIFY PARTY\s*1\s*[:\-]?\s*\n(.*?)(?=NOTIFY PARTY\s*2|Received in Good|$)",
        full_text, re.DOTALL | re.IGNORECASE
    )
    d["notify_party_1"] = clean_address_block(np_m.group(1)) if np_m else ""

    return d


# ─────────────────────────────────────────────────────────────────────────────
# OUTPUT
# ─────────────────────────────────────────────────────────────────────────────

# KEY fields appear first and are highlighted yellow in Excel
KEY_FIELDS = [
    "delivery_order_no",
    "delivery_order_date",
    "sales_order_no",
    "ship_to_no",
    "eta_destination",
    "bl_consignee_name",
]

SUMMARY_FIELDS = KEY_FIELDS + [
    "source_file",
    "delivery_order_type",
    "internal_ref_no",
    "customer_po",
    "term_of_payment",
    "term_of_delivery",
    "mode_of_transport",
    "arrival_port",
    "created_by",
    "telephone_no",
    "bill_to",
    "ship_to",
    "total_packages",
    "total_qty_kg",
    "ghs_label",
    "ispm15",
    "cert_of_origin",
    "packages_per_pallet",
    "asia_header_text",
    "shipping_instruction",
    "forwarding_instruction",
    "external_forwarding_instruction",
    "coa_type",
    "coa_forward_type",
    "bl_consignee_address",
    "notify_party_1",
    "extracted_at",
]

LINE_ITEM_FIELDS = [
    "delivery_order_no",
    "delivery_order_date",
    "sales_order_no",
    "ship_to_no",
    "eta_destination",
    "bl_consignee_name",
    "origin",
    "batch_no",
    "product_code",
    "qty_by_pack_size",
]


def save_excel(records, out_path):
    from openpyxl.styles import PatternFill, Font, Alignment
    yellow = PatternFill("solid", fgColor="FFFF00")
    bold   = Font(bold=True)

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        # Sheet 1: DO Summary
        df_sum = pd.DataFrame(
            [{f: r.get(f, "") for f in SUMMARY_FIELDS} for r in records],
            columns=SUMMARY_FIELDS
        )
        df_sum.to_excel(writer, sheet_name="DO Summary", index=False)

        # Sheet 2: Line Items
        item_rows = []
        for r in records:
            for item in r.get("line_items", []):
                row = {f: r.get(f, "") for f in KEY_FIELDS}
                row.update(item)
                item_rows.append(row)

        # Columns that must be stored as TEXT to preserve leading zeros
        TEXT_COLS = {"batch_no", "product_code", "delivery_order_no",
                     "sales_order_no", "ship_to_no"}

        if item_rows:
            df_items = pd.DataFrame(item_rows, columns=LINE_ITEM_FIELDS)
            df_items.to_excel(writer, sheet_name="Line Items", index=False)

        # Formatting + force text cells AFTER writing
        for sheet_name, sheet in writer.sheets.items():
            for cell in sheet[1]:
                cell.font = bold
                cell.alignment = Alignment(wrap_text=False)
                if cell.value in KEY_FIELDS:
                    cell.fill = yellow

            # Find which column letters correspond to TEXT_COLS
            text_col_letters = set()
            for cell in sheet[1]:
                if cell.value in TEXT_COLS:
                    text_col_letters.add(cell.column_letter)

            # Re-write those cells as explicit text strings (prefix with @-style)
            from openpyxl.styles import numbers as xl_numbers
            for row in sheet.iter_rows(min_row=2):
                for cell in row:
                    if cell.column_letter in text_col_letters and cell.value is not None:
                        # Store as string and apply Text number format
                        cell.value = str(cell.value)
                        cell.number_format = "@"   # "@" = Excel Text format

            for col in sheet.columns:
                max_w = max((len(str(c.value or "")) for c in col), default=10)
                sheet.column_dimensions[col[0].column_letter].width = min(max_w + 4, 55)

    print(f"  -> Excel: {out_path}")


def save_csv(records, out_path):
    rows = []
    for r in records:
        for item in r.get("line_items", []):
            row = {f: r.get(f, "") for f in KEY_FIELDS}
            row.update(item)
            rows.append(row)
    df = pd.DataFrame(rows, columns=LINE_ITEM_FIELDS)
    for col in ["batch_no", "product_code", "delivery_order_no", "sales_order_no", "ship_to_no"]:
        if col in df.columns:
            df[col] = df[col].astype(str)
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"  -> CSV:   {out_path}")


def save_json(records, out_path):
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)
    print(f"  -> JSON:  {out_path}")


# ─────────────────────────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────────────────────────

def main():
    # Parse arguments: [input_path(s)] [output_folder (optional)]
    args = sys.argv[1:] if len(sys.argv) > 1 else ["."]
    
    # STRIP ANY QUOTES FROM ARGUMENTS (fixes C# double-quoting issues)
    args = [arg.strip('"').strip("'") for arg in args]
    
    # Debug: print received arguments
    print(f"DEBUG: Received {len(args)} argument(s):")
    for i, arg in enumerate(args):
        print(f"  arg[{i}]: [{arg}]")
    print()
    
    # Determine if last argument is output folder
    output_folder = None
    input_args = args
    
    if len(args) >= 2:
        last_arg = args[-1]
        if not last_arg.lower().endswith('.pdf'):
            potential_output = Path(last_arg)
            if potential_output.is_dir() or not potential_output.exists():
                output_folder = potential_output
                input_args = args[:-1]
    
    # Default to current directory if no input argument provided
    if not input_args:
        input_args = ["."]
    
    seen_paths = set()
    pdf_files = []
    
    for arg in input_args:
        p = Path(arg)
        if p.is_dir():
            candidates = sorted(p.glob("*.pdf")) + sorted(p.glob("*.PDF"))
        else:
            candidates = [p]
        for c in candidates:
            resolved = c.resolve()
            if resolved not in seen_paths:
                seen_paths.add(resolved)
                pdf_files.append(c)
    
    if not pdf_files:
        print("No PDF files found. Usage:")
        print("  python do_extractor.py                           # process all PDFs in current folder")
        print("  python do_extractor.py ./folder/                 # process all PDFs in a folder")
        print("  python do_extractor.py file.pdf                  # process a single PDF")
        print("  python do_extractor.py file.pdf C:\\output       # process PDF and save to C:\\output")
        print("  python do_extractor.py ./folder/ C:\\output      # process folder and save to C:\\output")
        sys.exit(1)
    
    pdf_files = sorted(pdf_files, key=lambda p: p.name.lower())
    
    print(f"Found {len(pdf_files)} PDF file(s) — processing in filename order:")
    for p in pdf_files:
        print(f"  {p.name}")
    print()
    
    records = []
    for pdf in pdf_files:
        if not pdf.exists():
            print(f"[WARN] Not found: {pdf}")
            continue
        print(f"Processing: {pdf.name}")
        try:
            data = extract_do(str(pdf))
            records.append(data)
            print(f"  DO#: {data['delivery_order_no']} | "
                  f"Date: {data['delivery_order_date']} | "
                  f"Sales Order: {data['sales_order_no']} | "
                  f"Ship-To#: {data['ship_to_no']} | "
                  f"ETA: {data['eta_destination']} | "
                  f"B/L: {data['bl_consignee_name']} | "
                  f"Items: {len(data['line_items'])}")
        except Exception as e:
            print(f"  [ERROR] {pdf.name}: {e}")
            raise
    
    if not records:
        print("No records extracted.")
        sys.exit(1)
    
    # Determine output directory with error handling
    if output_folder:
        try:
            out_dir = output_folder.resolve()
            print(f"DEBUG: Resolved output path: [{out_dir}]")
            out_dir.mkdir(parents=True, exist_ok=True)
            print(f"Using specified output folder: {out_dir}")
        except OSError as e:
            print(f"[ERROR] Cannot create output directory: {output_folder}")
            print(f"[ERROR] Details: {e}")
            sys.exit(1)
    else:
        out_dir = pdf_files[0].parent.resolve()
        print(f"Using default output folder: {out_dir}")
    
    stems = [Path(r["source_file"]).stem for r in records]
    base = "_".join(stems) if len(stems) <= 3 else f"{stems[0]}_and_{len(stems)-1}_more"
    
    save_json(records,  out_dir / f"{base}.json")
    save_excel(records, out_dir / f"{base}.xlsx")
    save_csv(records,   out_dir / f"{base}.csv")
    
    print(f"\nDone - {len(records)} DO(s) processed.")
    print(f"Output files:")
    print(f"  - {out_dir / f'{base}.json'}")
    print(f"  - {out_dir / f'{base}.xlsx'}")
    print(f"  - {out_dir / f'{base}.csv'}")

if __name__ == "__main__":
    main()