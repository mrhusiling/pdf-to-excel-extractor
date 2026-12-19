[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

<div dir="rtl">

# أداة استخراج فواتير وكشوف حسابات PDF إلى Excel

</div>

[![CI](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml)
[![Live Demo](https://img.shields.io/badge/Interactive_Demo-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io/#demo-pdf)

<div dir="rtl">

> **حوّل فواتير الموردين متعددة الصفحات وكشوف الحسابات البنكية وبيانات الشحن غير المنظمة إلى ملفات Excel منسقة وملفات CSV و JSON بدقة عالية دون نسخ ولصق يدوي.**

---

## عرض التنفيذ الحي ومعاينة النتائج

</div>

![Live Execution Demo](assets/demo.gif)

<div dir="rtl">

### قبل المعالجة (نص PDF غير منظم) ← بعد المعالجة (ملف Excel منسق)

</div>

![Before and After Preview](assets/preview.png)

<div dir="rtl">

> **ملاحظة الخصوصية (NDA):** تم إخفاء جميع أسماء الشركات والأرقام الضريبية والمعرفات بالرمز `**` التزاماً بمعايير سرية بيانات العملاء.

---

## لمن هذا الحل وما المشكلات التي يعالجها؟

| الفئة المستهدفة | المشكلة اليدوية | النتيجة المؤتمتة |
| :--- | :--- | :--- |
| **فرق المشتريات والعمليات** | نسخ 100–500 فاتورة PDF شهرياً مع اختلاف تنسيقات التواريخ والصفحات | استخراج جميع الفواتير خلال ثوانٍ إلى ملف `.xlsx` موحد بتواريخ ISO |
| **المحاسبون ومراقبو الحسابات** | البحث يدوياً عن الأرقام الضريبية الناقصة أو المبالغ غير المطابقة | تمييز السجلات الناقصة تلقائياً بحالة `Review Needed` بلون تحذيري |
| **شركات الشحن والخدمات اللوجستية** | إعادة كتابة أرقام بوالص الشحن وأكواد HS من ملفات PDF | توليد ملفات Excel منسقة مع مخرجات JSON جاهزة للربط البرمجي |

---

## المزايا ومخطط سير العمل

</div>

```mermaid
flowchart LR
    A["Multi-Page PDF / Raw Text"] --> B["Chunk & Layout Anchor Parser"]
    B --> C["ISO Date & Currency Normalizer"]
    C --> D{"Missing Tax ID / Ref?"}
    D -- "No" --> E["Status: Verified"]
    D -- "Yes" --> F["Status: Review Needed"]
    E & F --> G["Styled .xlsx + utf-8-sig .csv + .json"]
```

<div dir="rtl">

- **توحيد التواريخ تلقائياً:** تحويل مختلف الصيغ (`12/04/2026`, `Dec 05, 2026`, `07-12-2026`) إلى صيغة ISO القياسية `YYYY-MM-DD`.
- **تصدير Excel احترافي عبر `openpyxl`:** تجميد صف العناوين، تنسيق العملات `$#,##0.00`، ضبط عرض الأعمدة تلقائياً، وتلوين حالة التدقيق.
- **ترميز آمن لـ Excel:** تصدير CSV بترميز `utf-8-sig` (BOM) لضمان عدم تلف النصوص عند الفتح.
- **عدم تجاهل السجلات الناقصة:** يتم وسم أي سجل ناقص بدلاً من حذفه بصمت.

---

## مقتطف من الكود الأساسي

</div>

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

<div dir="rtl">

---

## التشغيل السريع والاختبارات

</div>

```bash
pip install -r requirements.txt
python extract_pdfs.py
python -m unittest discover -s tests -v
```

<div dir="rtl">

---

## هل ترغب في تجربة مجانية على ملفاتك؟

أرسل 1–2 ملف PDF تجريبي عبر [mrhusiling.github.io](https://mrhusiling.github.io/#estimator) واحصل على **معاينة مجانية من 20 صفاً** قبل الطلب.

</div>
