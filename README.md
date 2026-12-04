# Power BI Report Auto-Documenter

**Turn any Power BI file into complete technical documentation in seconds: from the data source and native SQL all the way to the visuals, filters and performance recommendations.**

![Python](https://img.shields.io/badge/python-3.7%2B-blue)
![Dependencies](https://img.shields.io/badge/core%20dependencies-none%20(stdlib%20only)-brightgreen)
![Offline](https://img.shields.io/badge/runs-100%25%20offline-success)
![License](https://img.shields.io/badge/license-MIT-lightgrey)

Documenting a Power BI report by hand means opening Power Query, copying every SQL query, listing every measure, clicking through every visual and filter pane, and then guessing where the performance problems are. On a real enterprise report this takes days and is out of date the next sprint.

`pbi_documenter.py` does it automatically. Point it at a `.pbix`, `.pbit` or `.pbip` file and it produces a searchable HTML document, an Excel workbook, Markdown and JSON.

![Overview](docs/images/overview.png)

---

## Table of contents
- [What it documents](#what-it-documents)
- [Quick start](#quick-start)
- [Installation](#installation)
- [Usage](#usage)
- [Supported inputs](#supported-inputs)
- [Outputs](#outputs)
- [Feature tour](#feature-tour)
- [Performance analysis](#performance-analysis)
- [Privacy & security](#privacy--security)
- [How it works](#how-it-works)
- [Limitations](#limitations)
- [Roadmap](#roadmap)
- [Project structure](#project-structure)
- [License](#license)

---

## What it documents

```
SOURCE ──► POWER QUERY ──► NATIVE SQL ──► TABLES / COLUMNS ──► RELATIONSHIPS
   ──► MEASURES (DAX) ──► RLS / CALC GROUPS ──► PAGES ──► VISUALS ──► FILTERS
   ──► BOOKMARKS ──► FINDINGS ──► PERFORMANCE PLAN
```

| Layer | What you get |
|---|---|
| **Data sources** | Every connector, server, database, file path and URL, with Power Query parameters resolved to their values |
| **Power Query (M)** | Each query's applied steps, transformations (merge, append, group by, pivot…), query dependencies and full M code |
| **Native SQL** | Every SQL statement written in *Transform Data*, broken down into tables, joins (type, keys, full ON condition), CTEs, subqueries, WHERE/HAVING, GROUP BY, CASE logic, window functions, with a complexity rating and SQL review notes |
| **SQL tables & attributes** | One catalogue of every table/view used in native SQL. Expand a table to see each column taken from it, how it is used (selected / join key / filter / group by / calculation), the name it is returned as and the **model column it lands in** |
| **Semantic model** | Tables with star-schema role (fact, dimension, bridge, measure table, field parameter…), storage mode, columns, calculated columns, hierarchies |
| **Measures (DAX)** | DAX code, complexity rating, detected patterns (time intelligence, virtual relationships, SWITCH(TRUE())…), dependency chain and full **lineage back to source columns and data sources** |
| **Joins at every layer** | Model relationships, Power Query merges/appends, joins inside native SQL, and DAX lookups / virtual relationships |
| **Security & logic** | Row-level security roles and their DAX filters, calculation groups |
| **Pages** | **Purpose and plain-English description** of every page, the business questions it answers, KPIs, breakdowns, slicers and navigation |
| **Visuals** | Fields per well, a logic summary ("Shows [Sales] by Store[Region] where…"), optional complexity rating and **detected workarounds** (bookmark toggles, overlapping visuals, measure-driven formatting, field parameters, visual calculations…) |
| **Filters** | Report-, page-, drillthrough-, visual-level filters and slicers, each with the exact condition applied and hidden/locked status |
| **Insights** | Best-practice findings with a recommended fix, plus possibly unused measures/columns |
| **Performance** | A scorecard per area, a prioritised **optimisation plan** (P1/P2/P3), page-load estimates and, optionally, **measured timings** from Performance Analyzer |

---

## Quick start

```bash
# 1. download pbi_documenter.py
# 2. run it (a file picker opens if you give no file)
python pbi_documenter.py

# or pass a file directly
python pbi_documenter.py "C:\Reports\Sales.pbix"
```

The documentation is written to a `<ReportName>_documentation` folder next to the report and the HTML opens in your browser.

> ⚠️ **Windows tip:** run the command at the normal `C:\...>` prompt, **not** inside Python's `>>>` prompt. If you see `>>>`, type `exit()` first.

---

## Installation

The core tool uses **only the Python standard library** (Python 3.7+). Three optional packages add capabilities:

| Package | Adds | Install |
|---|---|---|
| `pbixray` | Reads the compressed semantic model, Power Query and native SQL inside **.pbix** files | `python -m pip install --user pbixray` |
| `openpyxl` | Excel (`.xlsx`) output (otherwise CSV files) | `python -m pip install --user openpyxl` |
| `sqlglot` | Pretty-formats native SQL and cross-checks table names | `python -m pip install --user sqlglot` |

```bash
python -m pip install --user -r requirements.txt   # all optional packages
python pbi_documenter.py --check                    # shows what is installed
```

**Can't install packages (locked-down work laptop)?** Open the report in Power BI Desktop → **File → Export → Power BI template** and run the tool on the `.pbit` file. A template contains the full model and every query, with no data, and needs no extra packages.

If `pip` fails with SSL or proxy errors on a corporate network, ask IT for the internal package mirror and use `--index-url <mirror>` or `--proxy http://<proxy>:<port>`.

---

## Usage

```bash
python pbi_documenter.py [files...] [options]
```

| Option | Description |
|---|---|
| *(no file)* | Opens a file picker |
| `-o, --out DIR` | Output folder (default: `<file>_documentation` next to the input) |
| `--formats html,xlsx,md,json` | Choose output formats (default: all four) |
| `--perf FILE.json` | Performance Analyzer export: adds measured timings (auto-detected if saved as `<Report>_PerformanceData.json` next to the report) |
| `--redact` | Masks server names, databases, URLs and file paths (use before sharing) |
| `--no-visual-rating` | Skip the visual complexity rating |
| `--include-auto-date` | Include hidden `LocalDateTable_*` auto date tables |
| `--all-filters` | Also list auto-created visual filters that have no condition |
| `--no-open` | Don't open the HTML when finished |
| `--check` | Show installed optional packages and exit |
| `--version` | Show version |

**Examples**

```bash
python pbi_documenter.py Sales.pbit -o C:\Docs --formats html,xlsx
python pbi_documenter.py a.pbix b.pbit c.pbip          # several files at once
python pbi_documenter.py Sales.pbix --perf PerformanceData.json
python pbi_documenter.py Sales.pbix --redact           # safe to share
python pbi_documenter.py examples/demo_project/Demo.pbip   # try the included demo
```

---

## Supported inputs

| Input | Model | Report | Extra packages |
|---|---|---|---|
| `.pbit` (template) | ✅ full | ✅ | none |
| `.pbip` project / folder (TMDL or `model.bim`, legacy or **PBIR** report) | ✅ full | ✅ | none |
| `*.SemanticModel` folder, `model.bim` | ✅ full | n/a | none |
| `.pbix` | ✅ with `pbixray` | ✅ always | `pbixray` for the model |
| Thin report (live connection) | connection details | ✅ | none |

Both report formats are supported: the legacy `Report/Layout` JSON and the newer **PBIR** (enhanced report format) folder structure.

---

## Outputs

| File | Best for |
|---|---|
| `*_documentation.html` | Reading and sharing: a single self-contained page with sidebar navigation, search box and sortable columns on every table, expandable code and attribute lists |
| `*_documentation.xlsx` | Filtering and auditing: one sheet per section (CSV files if `openpyxl` isn't installed) |
| `*_documentation.md` | Git repos and wikis (Azure DevOps, Confluence, GitHub) |
| `*_documentation.json` | Feeding other tools / automation |

Sample outputs are in [`sample_output/`](sample_output/). Open the HTML files in a browser.

---

## Feature tour

### Native SQL: tables & attributes
Every table used in native SQL, with an expandable list of the attributes taken from it and the model column each one lands in.

![SQL tables and attributes](docs/images/sql_tables_attributes.png)

### Native SQL breakdown
Each statement is broken down into tables, joins, filters, grouping and logic, with a complexity rating and review notes. For example, it flags a `WHERE` condition that silently turns a `LEFT JOIN` into an `INNER JOIN`, functions on columns that stop indexes being used, `SELECT *`, `NOLOCK` and stored procedures whose logic isn't visible.

![Native SQL](docs/images/native_sql.png)

### Page purpose & description
What each page is designed for, inferred from its visuals, measures, slicers, filters and headings, plus the business questions it answers.

![Page purpose](docs/images/page_purpose.png)

### Visuals, logic and workarounds
![Visuals](docs/images/visuals.png)

### Performance scorecard
![Performance](docs/images/performance.png)

---

## Performance analysis

Two layers of analysis:

**1. Design analysis (always on):** rules covering native SQL, Power Query/refresh, the semantic model, DAX, visuals, filters and parameters. Examples:
- SQL predicates that can't use indexes, joins on calculated expressions, `SELECT *`, `DISTINCT` hiding fan-out joins
- Steps after a native query that stop query folding, row-by-row custom function calls, missing incremental refresh
- Auto date/time, bi-directional and many-to-many relationships, calculated columns, unused columns, and the largest high-cardinality columns (with `pbixray`)
- Complex measures used in many visuals, `FILTER(ALL(table))`, `IFERROR`, nested iterators, complex RLS
- Too many visuals or slicers per page, wide tables, measure-based visual filters, text-search filters

Each item gets a **priority** (P1 do first / P2 next / P3 when time allows), the **expected impact**, the **effort** and a **specific technique** to apply. Each area gets a score out of 100 so you can see **which area needs improvement**.

**2. Measured timings (optional):** in Power BI Desktop, go to **Optimize → Performance analyzer → Start recording → Refresh visuals → Export**. Save the file as `<ReportName>_PerformanceData.json` next to the report (or pass `--perf`). You then get DAX query, visual display and waiting time per visual, slowest first, and slow visuals are added to the optimisation plan.

---

## Privacy & security

- ✅ **100% offline.** The script has no network code at all: no HTTP, sockets or uploads. It was tested with networking blocked and documented .pbix, .pbit and .pbip files successfully.
- ✅ **Metadata only.** It reads queries, SQL, DAX and layout; it never reads the rows of your data.
- ✅ **Self-contained output.** The HTML loads no external scripts, fonts or images.
- ✅ **Temporary file** (.pbix only): extracted to the OS temp folder and deleted immediately.
- ⚠️ The output **does** contain sensitive metadata (server names, SQL, file paths). Use `--redact` before sharing, and be aware that output written inside a OneDrive/SharePoint-synced folder will be synced by that client. Use `-o` to choose a local folder.
- ⚠️ `pip install` downloads packages once; no report content is ever sent.

The included [`.gitignore`](.gitignore) prevents report files (`*.pbix`, `*.pbit`), Performance Analyzer exports and generated documentation from being committed by accident.

---

## How it works

```mermaid
flowchart LR
    A[.pbix / .pbit / .pbip] --> B{Container reader<br/>zip or folder}
    B --> C[Model loader<br/>DataModelSchema · model.bim · TMDL · pbixray]
    B --> D[Report loader<br/>Layout JSON · PBIR]
    B --> E[DataMashup<br/>Power Query package]
    C --> F[Analyzer]
    D --> F
    E --> F
    F --> G[M parser<br/>sources · steps · merges · navigation]
    F --> H[SQL analyser<br/>tables · joins · attributes · lineage]
    F --> I[DAX analyser<br/>refs · lineage · complexity]
    F --> J[Report analyser<br/>visuals · filters · page purpose]
    F --> K[Performance engine<br/>rules · scorecard · timings]
    G & H & I & J & K --> L[Writers<br/>HTML · Excel · Markdown · JSON]
```

- **Model** is read from `DataModelSchema` (.pbit), `model.bim` / TMDL (.pbip), or the XPress9-compressed `DataModel` via `pbixray` (.pbix), and normalised into one structure.
- **Report** is read from the legacy `Report/Layout` JSON or the PBIR folder format; semantic-query expressions are rendered as readable conditions such as `Store[Region] IN ("East", "West")`.
- **Native SQL** is parsed by a built-in, dependency-free analyser that masks strings and quoted identifiers, splits clauses at parenthesis depth 0, resolves aliases across scopes (CTEs, derived tables, correlated subqueries) and traces output columns back to base table columns.
- **Complexity and performance scores** are transparent rule-based heuristics (documented in [`docs/SCORING.md`](docs/SCORING.md)) designed to prioritise review, not to replace profiling.

---

## Limitations

- Only the SQL text inside the report is analysed: the logic of **stored procedures and database views** isn't visible without a database connection.
- The SQL analyser is pattern-based. Standard SQL Server / Oracle / Snowflake / Teradata / PostgreSQL queries are handled well; very unusual vendor syntax may be partially analysed (this is noted in the output, never a crash).
- Page purposes and descriptions are generated from metadata: review the wording before publishing.
- "Possibly unused" objects only consider the report being documented; other reports on a shared semantic model may use them.
- Files protected by a sensitivity label (encrypted) must be unprotected or exported as `.pbit` first.

---

## Roadmap

- [ ] Optional read-only database connection to document views, stored procedures and source column data types
- [ ] Diagram output (star schema and lineage graphs)
- [ ] Compare two versions of a report (change log between releases)
- [ ] Power BI Service / Fabric workspace scanning via REST API
- [ ] Import of VertiPaq Analyzer / DAX Studio server timings

---

## Project structure

```
Power-BI-Report-Auto-Documenter/
├── pbi_documenter.py          # the tool (single file, stdlib only)
├── requirements.txt           # optional packages
├── examples/
│   └── demo_project/          # PBIP demo: several sources, native SQL, Snowflake, ODBC, stored procedure
├── sample_output/             # generated documentation (HTML / Excel / Markdown)
├── docs/
│   ├── SCORING.md             # how complexity & performance scores are calculated
│   └── images/                # screenshots used in this README
├── CHANGELOG.md
├── LICENSE
└── .gitignore
```

The `Store Sales` sample output was generated from Microsoft's public [Power BI Desktop samples](https://github.com/microsoft/powerbi-desktop-samples). The `Demo` project is synthetic.

---

## License

MIT, see [LICENSE](LICENSE).

Issues and pull requests are welcome.
