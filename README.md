<div align="center">

# 📒 Income Statement

### Python cleaning pipeline and Power BI P&L model for a two company group

![Python](https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-3.0-150458?logo=pandas&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-data_prep-217346?logo=microsoftexcel&logoColor=white)
![SAGE](https://img.shields.io/badge/SAGE-source-00D639)
![Power BI](https://img.shields.io/badge/Power_BI-DAX-F2C811)
![Claude](https://img.shields.io/badge/Claude-pipeline_code-D97757?logo=anthropic&logoColor=white)

<p align="center">
  <a href="#-overview">Overview</a> ·
  <a href="#-dashboard-video-preview">Dashboard Video Preview</a> ·
  <a href="#-pipeline">Pipeline</a> ·
  <a href="#-account_mappingcsv">Account Mapping</a> ·
  <a href="#-output-schema">Output Schema</a> ·
  <a href="#-built-in-checks">Built in Checks</a> ·
  <a href="#-money-handling">Money Handling</a> ·
  <a href="#-key-decisions">Key Decisions</a> ·
  <a href="#-classification-by-account-code-never-by-name-category-or-sign">Classification</a> ·
  <a href="#-the-power-bi-model">Power BI model</a> ·
  <a href="#-setup--run">Setup &amp; Run</a> ·
  <a href="#-limitations--next-steps">Limitations</a> ·
  <a href="#-repo-contents">Repo Contents</a>
</p>


| Net turnover | Companies | Accounts | P&L categories | Rows | Period |
|:-:|:-:|:-:|:-:|:-:|:-:|
| **€15.3M** | **2** | **93** | **14** | **2,700** | **2024–2025** |

</div>

## 📌 Overview

Four SAGE exports, one per company and year, where a **five level hierarchy lives inside a single description column**. The pipeline keeps only leaf account rows, recalculates every total instead of trusting the printed ones, reshapes twelve month columns into one row per account per month, merges the four files, translates account and category names to English, and loads the result into a Power BI star schema with EBITDA, EBIT and Net Income as explicit measures.

**Stack:** Python 3.11+, pandas, openpyxl, Power BI (DAX, Power Query). Source system: SAGE.

## 🎬 Dashboard Video Preview

**Expenses Vs Turnover page**

https://github.com/user-attachments/assets/d79d0b69-207d-4692-b928-7c93031ed1e4

**Expenses page**

https://github.com/user-attachments/assets/52cab251-4559-4063-9bcc-d8e3bb447bbc

**Incomes page**

https://github.com/user-attachments/assets/d661c540-5dc9-4fa9-a235-d3cb521d3edd

## 🔄 Pipeline

```mermaid
flowchart LR
    R["📄 4 SAGE exports<br/>2 companies x 2024/2025"] --> P1["① Parse & merge<br/>step1_merged.csv"]
    MAP["📖 account_mapping.csv<br/>128 rows"] --> P3
    P1 --> P2["② Scale amounts<br/>step2_scaled.csv"]
    P2 --> P3["③ Translate & pseudonymise<br/>income_statement.csv"]
    P3 --> PBI["📊 Power BI<br/>star schema, 3 pages"]
```

Each stage writes its own file, so any step can be inspected independently rather than debugging one opaque transformation.

**Row classification by regex, not by indentation.** One P&L category carries an extra sub level that shifts the indentation of every row beneath it, so counting leading spaces misclassifies rows. Rows are identified by their content instead, for example `^\d{9}\s` for an account line. Subtotals A to D, category and group headers, and the `Totales` column are all dropped, so every total in the model is recomputed from the detail.

**Sensitive labels are renamed and amounts scaled in the source workbooks**, by hand, before any processing. The published figures show real proportions and trends, not real euros.

## 🗂️ `account_mapping.csv`

The manual translation layer, 128 rows, one per original Spanish account per company.

| Column | Meaning |
|:--|:--|
| `company` | `h` or `s` |
| `source_code` | original 9 digit account code, as it appears in the export |
| `source_name` | original Spanish account name |
| `target_code` | final account code used in the output |
| `account_name_en` | final English name, or pseudonym |

To fix a translation or a pseudonym, edit this file. No Python change is needed. If an account is missing, the script stops and names it.

## 🧾 Output Schema

| Column | Example |
|:--|:--|
| `company` | `h` |
| `date` | `3/1/2024` (March 2024) |
| `category` | `Staff costs` |
| `account_group` | `640` |
| `account_code` | `640000001` |
| `account_name` | `wages and salaries` |
| `amount` | `-30212.56` |

## ✅ Built in checks

The script **stops and saves nothing** if any of these fail. Two are raised during translation, two run after it:

| Check | Catches |
|:--|:--|
| `CATEGORY_TRANSLATION` lookup | a P&L category with no English translation, named in the error |
| `account_mapping.csv` lookup | an account missing from the mapping, listed with its company and Spanish name |
| `check_totals_match()` | monthly totals per company drifting by more than **€1** before and after processing, which means a row was lost or duplicated |
| `check_no_duplicates()` | the same account appearing twice for one company and month, which happens when two Spanish accounts are mapped to the same target code |

A pipeline that silently produces a slightly wrong P&L is worse than one that refuses to run.

The account mapping merge also uses `validate="many_to_one"`, so pandas itself raises if the mapping file contains the same account twice. That is the failure mode that would otherwise duplicate rows without any visible symptom.

## 💶 Money handling

Amounts are processed with `Decimal`, not floats, and rounded with `ROUND_HALF_UP`.

```python
exact_value = Decimal(str(value)) * SCALING_FACTOR
rounded = exact_value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
```

Python's built in `round()` uses banker's rounding, which rounds a trailing 5 to the nearest even digit. On money that is the wrong convention: an exact result of `-528.905` becomes `-528.90` instead of the `-528.91` an accountant expects. Over 2,700 rows those cents accumulate into a visible discrepancy against the printed statement.

## 🧠 Key Decisions

| Decision | Why / how |
|:--|:--|
| **Three stages, three files** | Parse, scale, translate. Each output is written to disk, so a discrepancy can be traced to one stage instead of to the whole script. |
| **Every total recalculated** | Subtotal rows and the `Totales` column are discarded rather than read. If the source's own arithmetic is wrong, the model does not inherit it. |
| **Regex over indentation** | Indentation is not reliable in this export. Content patterns are. |
| **Expense or income by account code, never by name, category or sign** | See the section below. This is the single decision the whole model rests on. |
| **Mapping outside the code** | Translations and pseudonyms live in a CSV, auditable and editable without touching Python. |
| **One account code for the same thing across both companies** | The two companies use different codes for the same concept. The mapping harmonises them, so for example the second company's cement account is given the first company's cement code. Without that, no measure can compare the two companies on the same line, and the group view falls apart. |
| **Company and year passed in, never inferred** | `INPUT_FILES` states the company and year for each workbook explicitly, so the script never parses them out of a file name. A renamed file fails loudly instead of silently mislabelling two years of data. |
| **Decimal, not float, for every amount** | See the money handling section. |

## 🧭 Classification: by account code, never by name, category or sign

The first version of several measures (`Total Expenses`, `Selected Expenses`, `Total Incomes`, `Selected Incomes`) classified accounts by listing account names, or by checking whether a balance came out positive or negative. Both approaches are wrong, and the data contains the counterexamples that prove it.

**A name does not identify a type.** The name `other finance costs` exists under **12 different account codes**: one is a genuine expense (`669000001`), the other eleven are income (`763000004` to `763000014`). Filtering by name merged them silently, with no visible symptom.

**A sign does not identify a type either.** An account's classification cannot depend on how its balance happens to net out in a given period. Two real cases from this dataset:

| Account | Coded as | Current balance |
|:--|:--|--:|
| `changes in inventories of raw materials` | Expense (group 6) | **+16,425.59** |
| `changes in inventories of finished goods` | Income (group 7) | **−13,100.05** |

Both are correct. An expense coded account can net positive and an income coded one can net negative, depending on the period and on the direction of the adjustment.

**The data already carried the right answer.** Under the Spanish chart of accounts, codes starting with **6 are expenses** and **7 are income**. That classification is fixed per account, independent of date range, selection or sign. The model derives `AccountType` from `account_code` once, in the account dimension, and every measure reads it from there.

> **The rule, as written in the model documentation:** never classify expense against income by category name, account name, or current period sign. Always use `AccountType`, derived from `account_code`, so it stays correct regardless of which date range or selection is active.

**Signed and absolute versions, side by side.** Summary cards use `ABS()`, because a clean positive magnitude is what a card should show. Row level tables use signed versions (`Selected Expenses (Signed)`, `Selected Incomes (Signed)`), so a finished goods inventory decrease shows as −13,100 rather than +13,100 and the row keeps its real direction.

**Consequence for the reader.** The Incomes page shows a €6,328 line labelled "other finance costs". The label is inherited from the source chart of accounts and is not corrected in the mapping, because renaming eleven accounts means reprocessing and revalidating the whole model. The figures are correct, because classification never used that name in the first place.

## 📊 The Power BI model

Star schema: a fact table of account × month × company, an account dimension, and a DAX calendar. Accounts are classified as expense or income by chart of accounts prefix.

**Three pages:**

| Page | Question |
|:--|:--|
| **Expenses** | Every expense account ranked by amount and share, filterable by category, company and month |
| **Exp / Turnover** | How much of net turnover a given cost category consumes. A different question from the first page, and the more useful one for judging whether a cost is sustainable |
| **Incomes** | The same breakdown for income accounts |

**KPIs.** EBITDA, EBIT and Net Income are explicit DAX measures built from P&L categories, with margins over net turnover and the euro drop between each level shown. They are visible on all three pages.

**A free text notes panel** on every page, added at the directors' request, to replace the handwritten notes they used to make on the printouts.

> [!IMPORTANT]
> **A deliberate design decision worth explaining: the KPI row does not react to the filters below it.**
>
> The top row answers "how is this company actually doing?". It is the fixed reference you compare everything against, so it has to stay still. The section below is a lens: it exists to isolate a slice of costs and look at it. If both moved together, the fixed point that makes the comparison meaningful would be gone.
>
> The trade off is real: the two sections are built from slightly different populations, so a reader who expects them to reconcile exactly will find a small gap. That is a communication problem, to be handled with a note or a tooltip, not a calculation error.

**Validation.** Total incomes minus total expenses equals net income, to the euro: €16.01M − €13.24M = €2.77M. Line percentages were checked against the original printed SAGE statement.

![Star schema of the Power BI model](dashboard/schema_model_screenshot.png)

## 🚀 Setup & Run

```bash
pip install pandas openpyxl
python build_income_statement.py
```

`build_income_statement.py` and `account_mapping.csv` sit together, with the four SAGE exports in `input/`. File names must match the `INPUT_FILES` list at the top of the script. An `output/` folder is created with the three CSVs.

The four source workbooks are not published.

## 🚧 Limitations & Next Steps

**Known limitations**

- **Known open issue in the mapping.** `account_mapping.csv` maps HORMIGONES 2025 account group 763 (investment fund gains) to the same pseudonym codes all year. The source actually switches fund codes partway through the year, January to August against September to December, so **53 rows** carry a different code and name than a literal copy of that split would. Flagged, not resolved.
- **"Other finance costs" reads as a cost name on the Incomes page.** Explained in full under classification above. The totals are correct; only the inherited label is misleading. Decided: documented rather than renamed, because renaming eleven accounts means reprocessing the pipeline and revalidating the model.
- **December distorts any partial period.** Corporate tax, inventory adjustments and the bad debt write off are booked once a year, in December. January to November 2025 shows a 25.7% net margin; the full year shows 19.6%. Use full years for Net Income and read partial ranges as "before tax".
- **Amounts are scaled.** Proportions, ratios and trends are real. The euro figures are not.
- **Monthly granularity only, and no automatic refresh.** One off extraction from SAGE.
- **No automated tests.** The four built in checks run at execution time; nothing tests the parsing logic itself.
- **Two of the four checks use `assert`**, so they are stripped if the script is ever run with `python -O`. They should be explicit raises like the other two. Noted, not yet changed.
- **`date` is built as a string**, by concatenating month, day and year, rather than as a real datetime. It works because Power BI parses it, but it carries no type guarantee and is locale dependent on the way in. It should be a proper date.
- **A missing month column raises a `KeyError` on an unhelpful line.** The script assumes all twelve Spanish month columns are present in every workbook.

**Next steps**

- [ ] Resolve the 763 account group split with the accountant rather than guessing.
- [ ] Add tests for the row classification regex and the reshape step.
- [ ] Replace the two `assert` checks with explicit raises.
- [ ] Build `date` as a real datetime instead of a concatenated string.
- [ ] Automate the SAGE extraction so the model refreshes without manual exports.

## 📁 Repo Contents

```text
income-statement/
├── build_income_statement.py      # the full pipeline: parse, scale, translate
├── account_mapping.csv            # 128 rows: Spanish account -> English name / pseudonym
├── input/                         # the 4 SAGE exports, not published
├── output/
│   ├── step1_merged.csv           # 4 files in one table, one row per account per month
│   ├── step2_scaled.csv        # amounts scaled
│   └── income_statement.csv       # translated and pseudonymised, the model's source
├── dashboard/
│   ├── income_statement.pbix      # the Power BI model
│   └── images/                    # page captures, before/after of the raw export
└── docs/
    ├── DASHBOARD.md               # Power BI model guide: schema, measures, KPI logic
    └── ENGINEERING.md             # pipeline detail: parsing rules, checks, mapping
```

---

<sub>*Data note: real accounting records from two companies, published with written permission signed and stamped by the company. Amounts were scaled and labels identifying third parties were renamed by hand, so the figures show real proportions and trends rather than real euros. The two company names are real.*</sub>
