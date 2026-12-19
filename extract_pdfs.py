"""Extract structured invoice & statement records to styled Excel (.xlsx), CSV, and JSON."""

from __future__ import annotations

import argparse
import csv
import json
import re
from pathlib import Path

MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def normalize_date(raw: str) -> str:
    s = raw.strip()
    if m := re.match(r"^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$", s):
        return f"{int(m[1]):04d}-{int(m[2]):02d}-{int(m[3]):02d}"
    if m := re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", s):
        return f"{int(m[3]):04d}-{int(m[1]):02d}-{int(m[2]):02d}"
    if m := re.match(r"^(\d{2})-(\d{2})-(\d{4})$", s):
        return f"{int(m[3]):04d}-{int(m[2]):02d}-{int(m[1]):02d}"
    if m := re.match(r"^([A-Za-z]{3})\s+(\d{1,2}),?\s+(\d{4})$", s):
        mm = MONTH_MAP.get(m[1].lower(), 1)
        return f"{int(m[3]):04d}-{mm:02d}-{int(m[2]):02d}"
    return s


def read_pdf_text(path: Path) -> str:
    if path.suffix.lower() == ".pdf":
        try:
            import pdfplumber  # type: ignore
        except ImportError as exc:
            raise RuntimeError("Install pdfplumber (`pip install -r requirements.txt`) to parse .pdf files.") from exc
        with pdfplumber.open(path) as pdf:
            return "\n\n".join(page.extract_text() or "" for page in pdf.pages)
    return path.read_text(encoding="utf-8")


def parse_records(raw_text: str) -> list[dict]:
    chunks = [c.strip() for c in re.split(r"\n(?=\[Page|INVOICE|INV|TXN-|BOL-)|\n{2,}", raw_text) if c.strip()]
    records: list[dict] = []

    for chunk in chunks:
        id_m = re.search(r"(?:#|TXN-|BOL-)[A-Za-z0-9*-]+", chunk)
        date_m = re.search(
            r"\b(?:\d{4}[/-]\d{1,2}[/-]\d{1,2}|\d{1,2}/\d{1,2}/\d{4}|\d{2}-\d{2}-\d{4}|[A-Za-z]{3}\s+\d{1,2},?\s+\d{4})\b",
            chunk,
        )
        money_matches = re.findall(r"\$\s?([\d,]+(?:\.\d{2})?)", chunk)
        if not id_m and not money_matches:
            continue

        vendor_explicit = re.search(r"Vendor:\s*([^|\n]+)", chunk, re.IGNORECASE)
        vendor_pipe = re.search(r"\|\s*([^|\n]+?)\s*(?:\||--)", chunk)
        if vendor_explicit:
            vendor = vendor_explicit.group(1).strip()
        elif vendor_pipe:
            vendor = vendor_pipe.group(1).strip()
        else:
            vendor = "Unknown Counterparty"

        amount = float(money_matches[-1].replace(",", "")) if money_matches else 0.0
        flagged = bool(re.search(r"MISSING", chunk, re.IGNORECASE))

        records.append({
            "ref_id": id_m.group(0) if id_m else f"REC-{len(records) + 1:03d}",
            "counterparty": vendor,
            "date": normalize_date(date_m.group(0)) if date_m else "",
            "amount_usd": round(amount, 2),
            "audit_status": "Review Needed" if flagged else "Verified",
        })
    return records


def export_csv(records: list[dict], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = ["ref_id", "counterparty", "date", "amount_usd", "audit_status"]
    with out_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(records)


def export_xlsx(records: list[dict], out_path: Path) -> None:
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extracted Invoices"
    headers = ["Ref ID", "Counterparty", "Date (ISO)", "Amount (USD)", "Audit Status"]
    ws.append(headers)

    hdr_fill = PatternFill("solid", fgColor="0F766E")
    hdr_font = Font(bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = hdr_fill
        cell.font = hdr_font

    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    warn_fill = PatternFill("solid", fgColor="FEF3C7")

    for rec in records:
        ws.append([rec["ref_id"], rec["counterparty"], rec["date"], rec["amount_usd"], rec["audit_status"]])
        row_idx = ws.max_row
        ws.cell(row=row_idx, column=4).number_format = "$#,##0.00"
        status_cell = ws.cell(row=row_idx, column=5)
        status_cell.fill = ok_fill if rec["audit_status"] == "Verified" else warn_fill

    ws.freeze_panes = "A2"
    for col in ws.columns:
        max_len = max(len(str(c.value or "")) for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 42)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract structured invoice/statement data to Excel, CSV, and JSON.")
    parser.add_argument("--input", type=Path, default=Path("sample_data/raw_invoices.txt"))
    parser.add_argument("--output", type=Path, default=Path("sample_data/extracted_invoices.csv"))
    args = parser.parse_args()

    raw_text = read_pdf_text(args.input)
    records = parse_records(raw_text)
    export_csv(records, args.output)
    export_xlsx(records, args.output.with_suffix(".xlsx"))
    args.output.with_suffix(".json").write_text(json.dumps(records, indent=2), encoding="utf-8")
    print(f"[DONE] Extracted {len(records)} records -> {args.output}, .xlsx, .json")


if __name__ == "__main__":
    main()
