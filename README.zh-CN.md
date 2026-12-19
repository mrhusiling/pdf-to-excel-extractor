[English](README.md) | [简体中文](README.zh-CN.md) | [العربية](README.ar.md)

# PDF 发票与账单结构化提取器

[![CI](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml/badge.svg)](https://github.com/mrhusiling/pdf-to-excel-extractor/actions/workflows/ci.yml)
[![Live Demo](https://img.shields.io/badge/在线交互演示-mrhusiling.github.io-059669?style=flat-square)](https://mrhusiling.github.io/#demo-pdf)

> **把杂乱的多页供应商发票、银行对账单与物流报关单 PDF，一键提取为带样式的成品 Excel（`.xlsx`）、CSV 与 JSON，彻底告别人工复制粘贴。**

---

## 执行过程演示与成品预览

![Live Execution Demo](assets/demo.gif)

### 转换前后对比（Before 原始文本 → After 成品 Excel）

![Before and After Preview](assets/preview.png)

> **隐私脱敏说明**：演示图与样例数据中的公司名称、税号、单号均使用 `**` 脱敏，真实客户文件绝不公开展示。

---

## 适用客户与解决的业务痛点

| 目标客户群体 | 人工痛点 | 自动化收益 |
| :--- | :--- | :--- |
| **贸易/批发运营团队** | 每月手动整理 100~500 份不同排版供应商 PDF，日期格式混乱（美式月/日 vs 欧式日/月） | 几秒钟统一提取并标准化为 ISO `YYYY-MM-DD` 的 Excel 总表 |
| **财务记账与审核人员** | 几十页账单里肉眼排查漏税号、金额对不上的单据极其费时 | 自动标黄 `Review Needed` 稽核状态，异常单据一眼定位 |
| **跨境物流与货代** | 重复抄录提单号、HS 编码与申报货值 | 同步产出格式化 `.xlsx` 与标准 `.json` 接口数据 |

---

## 核心功能与处理流程

```mermaid
flowchart LR
    A["多页 PDF / 原始文本流"] --> B["分块与版面锚点解析"]
    B --> C["ISO 日期与货币数值标准化"]
    C --> D{"是否缺失税号/参考号?"}
    D -- "否" --> E["状态: Verified"]
    D -- "是" --> F["状态: Review Needed"]
    E & F --> G["带样式 .xlsx + utf-8-sig .csv + .json"]
```

- **多格式日期自动归一**：支持 `12/04/2026`、`Dec 05, 2026`、`07-12-2026`、`2026/12/06` 自动转为标准 `YYYY-MM-DD`。
- **成品级 `openpyxl` Excel 导出**：首行冻结、`$#,##0.00` 货币数字格式、列宽自适应、状态自动绿/黄填充。
- **Excel 防乱码编码**：CSV 默认使用 `utf-8-sig`（带 BOM），双击打开不乱码。
- **异常留痕不静默丢弃**：缺字段文档不会悄悄漏掉，而是明确写入 `audit_status` 提醒人工复核。

---

## 核心代码片段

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

## 快速运行与单元测试

```bash
pip install -r requirements.txt
python extract_pdfs.py
python -m unittest discover -s tests -v
```

---

## 想先用你的真实 PDF 测试效果？

访问 [mrhusiling.github.io](https://mrhusiling.github.io/#estimator) 发送 1~2 份样例文件与目标列名，即可先免费获得 **20 行试做预览**。
