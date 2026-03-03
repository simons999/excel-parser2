# Swedish Startup Financial Data Extractor

A browser-based tool for batch-processing Swedish company financial data exported from [Business Retriever](https://www.retriever.info/). Upload multiple `.xlsx` files, get a clean structured CSV ready for analysis in Python, R, or Excel.

> **Note:** This tool is specifically designed for Business Retriever's business report Excel exports. It does not extract all data available in those files — it targets the fields needed for DuPont analysis, along with supporting financial data that is commonly useful alongside it.

---

## Use Case

Business Retriever exports one Excel file per company. If you're analysing a portfolio of Swedish startups or companies, manually consolidating dozens of files is tedious and error-prone. This tool automates that — drop in a folder of exports, and get a single tidy CSV with one row per company per year, covering the financial metrics relevant for DuPont-based analysis.

It's built for researchers, analysts, and students who need structured financial panel data on Swedish companies for statistical analysis, survival modelling, or growth analysis.

---

## What It Extracts

The tool does not attempt to extract every field in the Business Retriever report. It selects the fields required for a DuPont decomposition (ROE, net profit margin, asset turnover, leverage) and pulls in supplementary data — income statement items, balance sheet totals, and a few operational metrics — that are typically useful in the same analysis context.

Each row in the output represents one company-year and includes:

**Key ratios**
- ROE, operating margin, net profit margin, gross margin
- Asset turnover, soliditet (equity ratio), debt ratio
- Kassalikviditet (quick ratio), räntetäckningsgrad (interest coverage)
- EBITDA, working capital, revenue per employee

**Income statement**
- Revenue, net revenue, EBIT, personnel costs, net income

**Balance sheet**
- Total assets, total equity, cash, short- and long-term debt, bank debt

**Other**
- Dividends, employee count

**Derived / computed**
- `leverage` — equity multiplier (total assets / total equity)
- `retention_ratio` — 1 − (dividends / net income)
- `sgr` — Sustainable Growth Rate (ROE × retention ratio)
- `excess_growth` — revenue growth minus SGR
- `dupont_valid` — checks whether net profit margin × asset turnover × leverage ≈ reported ROE (within 5 pp)
- `completeness` — count of non-null core DuPont fields (0–5)

---

## How It Works

1. **Upload** — drag and drop `.xlsx` files or a whole folder. Accepts Business Retriever exports with a `Bokslutsdata` sheet.
2. **Parse** — each file is read in-browser using [SheetJS](https://sheetjs.com/). The parser extracts company metadata (name, Swedish org number, industry branch) and financial data across all available years.
3. **Merge Koncern / Bolaget** — Business Retriever can export both standalone (`Bolaget`) and consolidated group (`Koncern`) data for the same company. The tool automatically picks the best source per year: Koncern is preferred when it has operational revenue, otherwise Bolaget is used.
4. **Validate** — a DuPont decomposition check flags rows where the calculated ROE differs significantly from the reported value, helping catch data quality issues.
5. **Export** — download a CSV or copy to clipboard for direct paste into Excel or a data tool.

The **Data Quality tab** in the results section summarises:
- Companies with low data completeness
- DuPont validation failures
- Companies with only 1–2 years of data
- Sparse data warnings (>50% null fields)

---

## Setup

### Browser (no install required)

Just open `index.html` in any modern browser. No server, no dependencies.

```
open index.html
```

### Node.js modules

`parser.js` and `grouper.js` are also available as standalone CommonJS modules if you want to use the parser programmatically.

**Install dependencies:**
```bash
npm install
```

**Usage:**
```js
const fs = require('fs');
const { groupFiles } = require('./grouper');

const files = ['company_a.xlsx', 'company_b.xlsx'].map(name => ({
  buffer: fs.readFileSync(name),
  fileName: name,
}));

const rows = groupFiles(files);
console.log(rows);
```

---

## Input Format

Files must be `.xlsx` exports from Business Retriever with a sheet named **`Bokslutsdata`**. Files without this sheet are skipped with a warning.

---

## Output CSV Columns

`company_id`, `company_name`, `year`, `roe`, `operating_margin`, `net_profit_margin`, `asset_turnover`, `soliditet`, `leverage`, `revenue_growth`, `net_income`, `dividends`, `revenue`, `total_assets`, `total_equity`, `employees`, `debt_ratio`, `ebit`, `personnel_costs`, `retention_ratio`, `sgr`, `kassalikviditet`, `rantetackningsgrad`, `gross_margin`, `return_on_assets`, `revenue_per_employee`, `net_revenue`, `ebitda`, `cash`, `short_term_debt`, `long_term_debt`, `bank_debt_short`, `bank_debt_long`, `working_capital`, `dupont_check`, `dupont_valid`, `completeness`, `excess_growth`, `data_source`
