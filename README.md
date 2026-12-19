# PDF-to-Excel Invoice & Statement Extractor

[![CI](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml)

**Author:** Raymond Hu ([github.com/mrhusiling](https://github.com/mrhusiling)) | **Interactive Demo:** [mrhusiling.github.io/#demo-pdf](https://mrhusiling.github.io/#demo-pdf)

Deterministic Python pipeline that parses multi-page PDFs (via `pdfplumber`) or raw text dumps into **styled Excel (`.xlsx`)**, `utf-8-sig` **CSV**, and **JSON**, with automatic ISO date normalization and missing-field audit flags.

## Features

- Multi-format date normalization (`12/04/2026`, `Dec 05, 2026`, `07-12-2026` → `YYYY-MM-DD`)
- Styled `openpyxl` Excel export (frozen header, currency formatting `$#,##0.00`, status color coding, auto column widths)
- Explicit `Review Needed` audit flags instead of silently dropping incomplete documents

## Quick Start

```bash
pip install -r requirements.txt
python extract_pdfs.py
python -m unittest discover -s tests -v
```

## Sample Output (`sample_data/extracted_invoices.csv` & `.xlsx`)

> Note: Sample entity names and IDs are masked with `**` to demonstrate NDA-compliant privacy handling.

| ref_id | counterparty | date | amount_usd | audit_status |
| :--- | :--- | :--- | ---: | :--- |
| `#2026-08**` | Ac\*\* Su\*\*\*\* Co. | `2026-12-04` | 583.20 | Verified |
| `#2026-0842` | No\*\*\*\*\*\*\* Lo\*\*\*\*\*\*\* LLC | `2026-12-05` | 1248.40 | Verified |
| `#2026-0843` | Ap\*\* Pa\*\*\*\*\*\*\* Corp | `2026-12-06` | 890.50 | Review Needed |
| `#2026-0844` | Bl\*\*\*\*\*\* Te\*\* Partners | `2026-12-07` | 2150.00 | Verified |
| `#2026-0845` | Ha\*\*\*\* Cu\*\*\*\* Print | `2026-12-09` | 415.75 | Verified |
