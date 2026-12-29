# Excel & Power Query Reporting Automation

**Portfolio case 02 | Asaduzzaman | Fictional data**

Business question: how can recurring sales reports remain accurate when invoice files contain duplicate IDs, cancellations, inconsistent text and invalid values?

![Excel refresh and dashboard demonstration](preview.jpg)

## Workflow
Invoice data and product/target tables → normalize and validate using Power Query M → accepted data and separate quality log → dynamic Excel KPI formulas and charts.

| Baseline row classification | Count |
|---|---:|
| Input invoices | 1,829 |
| Accepted | 1,785 |
| Duplicate | 21 |
| Excluded/cancelled | 15 |
| Review | 8 |

Baseline net sales: $625,500.27; return value: $9,472.60; full target: $643,440. In a prior native Windows Excel refresh demonstration, appending the specified test invoice raised accepted invoices to 1,786 and net sales by $104.50; removing it restored the baseline. The screenshot shows the append-test state, not the baseline. Native Power Query rounds away from zero; the historical unconnected snapshot uses an earlier rounding basis.

## Files and reproducibility
- Excel_Power_Query_Connected.xlsx is the authoritative native connected workbook. The original unconnected workbook is included only as a rebuild template.
- Three M files implement the native Power Query steps. The CSV and workbook use fictional records.
- The activation script creates a separate copy and checks baseline, append and rollback in Windows Excel. Review the script and follow the approved local policy; never disable protection. See README.txt.
- Native_Excel_Validation.json records the Windows desktop baseline, append and rollback PASS. The public copy removes only the original machine-specific workbook path and last-modified-by metadata. Power Query mashup, formulas, cached values and all other workbook parts are unchanged. Cached baseline values were rechecked after sanitation; a fresh native refresh of the metadata-scrubbed copy was not rerun on the cloud computer.

Public walkthrough: [LinkedIn](https://www.linkedin.com/feed/update/urn:li:activity:7543385353659830272/).

No live employer data, external workbook links or macros are needed.
