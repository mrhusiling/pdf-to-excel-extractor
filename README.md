[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# PDF-to-Excel Invoice & Statement Extractor

[![CI](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml)
[![Live Demo](https://img.shields.io/badge/Interactive_Demo-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io/#demo-pdf)
[![NDA Privacy](https://img.shields.io/badge/Privacy-NDA_Masked_(**)-0B132B?style=flat-square)](https://github.com/mrhusiling)

> **Turn unstructured multi-page supplier invoices, bank statements, and customs manifests into reconciled, styled Excel workbooks—without manual copy-pasting.**

---

## Live Execution & Deliverable Preview

![Live Execution Demo](assets/demo.gif)

### Before (Raw Multi-Page PDF Text) → After (Styled Excel Deliverable)

![Before and After Preview](assets/preview.png)

> **NDA Privacy Notice:** All sample vendor names, tax IDs, and reference codes are masked with `**` to reflect strict client confidentiality standards.

---

## Who Needs This & Client Pain Points

| Typical Client | Manual Bottleneck | Automated Outcome |
| :--- | :--- | :--- |
| **Wholesale & Operations Teams** | Copy-pasting 100–500 supplier PDFs per month with inconsistent layouts and date formats (`MM/DD` vs `DD-MM`) | Extracts all invoices in seconds into 1 ISO-standardized `.xlsx` workbook |
| **Bookkeepers & Finance Ops** | Manually spotting missing Tax IDs or unverified line totals across 50-page statements | Isolates incomplete records with explicit `Review Needed` color-coded audit flags |
| **Freight & Logistics Brokers** | Re-typing BOL numbers, HS codes, and declared values from customs manifests | Generates both formatted `.xlsx` sheets and strict `.json` payloads |

---

## Features & Pipeline Architecture

```mermaid
flowchart LR
    A["Multi-Page PDF / Raw Text"] --> B["Chunk & Layout Anchor Parser"]
    B --> C["ISO Date & Currency Normalizer"]
    C --> D{"Missing Tax ID / Ref?"}
    D -- "No" --> E["Status: Verified"]
    D -- "Yes" --> F["Status: Review Needed"]
    E & F --> G["Styled .xlsx + utf-8-sig .csv + .json"]
```

- **Multi-Format Date Normalization:** Converts `12/04/2026`, `Dec 05, 2026`, `07-12-2026`, and `2026/12/06` into uniform ISO `YYYY-MM-DD`.
- **Styled `openpyxl` Deliverable:** Frozen top header, `$#,##0.00` typed numeric currency formatting, auto-fitted column widths, and green/amber status highlighting.
- **Excel-Safe Encoding:** Exports `utf-8-sig` (BOM) CSVs so special characters and leading symbols open cleanly in Microsoft Excel.
- **Audit Flags Over Silent Drops:** Incomplete documents are never silently omitted—they are surfaced clearly in `audit_status`.

---

## Core Code Highlights

```python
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

        flagged = bool(re.search(r"MISSING", chunk, re.IGNORECASE))
        records.append({
            "ref_id": id_m.group(0) if id_m else f"REC-{len(records) + 1:03d}",
            "counterparty": vendor,
            "date": normalize_date(date_m.group(0)) if date_m else "",
            "amount_usd": round(float(money_matches[-1].replace(",", "")) if money_matches else 0.0, 2),
            "audit_status": "Review Needed" if flagged else "Verified",
        })
    return records
```

---

## Quick Start & Automated Tests

```bash
pip install -r requirements.txt
python extract_pdfs.py
# Parse a real PDF file:
python extract_pdfs.py --input path/to/invoices.pdf --output out/invoices.csv
# Run unit tests:
python -m unittest discover -s tests -v
```

---

## Want to Test This on Your Own PDFs?

Send 1–2 representative PDFs (or masked samples) and your target columns via [mrhusiling.github.io](https://mrhusiling.github.io/#estimator) to get a **free 20-row sample preview** before ordering.
