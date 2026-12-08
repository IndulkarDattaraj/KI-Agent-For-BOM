# Datasheet Agent — Architecture Documentation

**Application:** Datasheet Agent · **Version:** 1.0.0
**Type:** Offline desktop application (Windows), self-contained, no paid APIs, no account.

This document describes how the application is built, how data flows through it, the
concurrency model, and every interface it exposes. It is written from the source code in
`app/` and is intended for developers who maintain or extend the tool.

---

## 1. Overview

Datasheet Agent reads a Bill of Materials (BOM), finds the datasheet PDF for each component
on the public internet, **verifies that the part number is actually printed inside the PDF**,
saves the PDF and a Markdown copy, and produces a results table (in the window and as reports).

Design principles enforced by the code:

- **Free & offline-capable runtime.** Ships with its own Python; no installation. The only
  external dependency at run time is HTTPS access to public search engines and vendor sites.
- **Evidence-based results.** A downloaded PDF is only accepted after `verify_pdf` confirms
  the part number (or its family) appears inside it. Wrong PDFs are rejected, not saved.
- **No silent failures.** Every component ends with a status and a human-readable reason;
  every URL that was tried is logged in `search_details.txt`.
- **Separation of concerns.** Reading, searching/verifying, converting, orchestration, and the
  UI are independent modules that communicate through plain data classes.

---

## 2. Technology stack & dependencies

| Area | Technology |
|------|-----------|
| Language / runtime | Python **3.12** (bundled Windows runtime under `runtime/`) |
| GUI | Tkinter + `ttk`, themed with **sv-ttk** (Sun Valley / Windows 11 look) |
| Excel / spreadsheets | `openpyxl` 3.1.5, `xlrd` 2.0.2, `pyxlsb` 1.0.10 |
| Word / PowerPoint | `python-docx` 1.2.0, `python-pptx` 1.0.2 |
| PDF text & layout | `pdfplumber` 0.11.11 (+ `pdfminer.six`), `pypdfium2` 5.15.2 |
| HTTP | `requests` 2.34.2, `truststore` 0.10.5 (OS certificate store) |
| HTML parsing | `beautifulsoup4`, `lxml` 6.2.1 |
| Web search | `ddgs` 9.16.1 (+ `primp`) — keyless meta-search |
| Imaging | `Pillow` 13.0.0 |

All components are open-source and free for commercial use. No library requires a licence key,
account, or paid API. The exact bundled versions are the ones listed above (see
`runtime/Lib/site-packages`).

---

## 3. Package layout

```
DatasheetAgent/
├── START Datasheet Agent.bat     Launcher (no console window; pythonw)
├── START (show errors).bat       Diagnostic launcher (console; shows errors)
├── HOW TO USE.txt                End-user guide
├── ARCHITECTURE.md               This document
├── Example BOM.xlsx              Sample input
├── Licenses/                     Third-party licence notices
├── runtime/                      Bundled Python 3.12 + all libraries (standalone)
├── Results/                      Output (created at run time)
├── logs/                         Log file (created at run time)
└── app/                          Application source (≈3,800 lines)
    ├── main.py          GUI (Tkinter) + background worker + event pump
    ├── pipeline.py      Job orchestration, caching, report writers
    ├── searcher.py      Search + download + verification engine
    ├── bom_reader.py    BOM parsing for all file formats
    ├── converter.py     PDF → Markdown conversion
    ├── manufacturers.py Manufacturer domains, abbreviations, host lists
    └── utils.py         Logging, text/filename helpers, paths, locks
```

---

## 4. Module reference

### 4.1 `utils.py` — shared helpers
- `APP_NAME`, `APP_VERSION` — identity constants.
- `setup_logging()` / `log` — a file logger at `logs/datasheet_agent.log`, auto-trimmed at
  ~5 MB. If the program folder is read-only, logging falls back to the OS temp folder.
- `clean_text(value)` — normalises any cell value to a clean one-line string (Unicode NFKC,
  removes NBSP/zero-width, collapses whitespace, treats `nan/none/n-a/-/tbd` as empty).
- `norm_key(s)` — upper-case, accent-stripped, letters+digits only. Used everywhere to compare
  part numbers and headers.
- `safe_filename(name, max_len=120)` — makes a cross-platform-safe file name (strips illegal
  characters, guards Windows reserved names such as `CON`, `COM1`).
- `open_path(path)` — opens a file/folder with the OS default application.
- `default_output_dir()` — `Results` next to the program; if not writable, falls back to
  `Documents/Datasheet Agent Results`.
- `PDFIUM_LOCK` — a global `RLock`. **`pypdfium2` is not thread-safe**, so all PDF text
  extraction is serialised through this lock.

### 4.2 `bom_reader.py` — BOM parsing
Turns any supported file into a list of components. Format-independent: every file is first
converted to a list of `Table` objects (rows of text cells), then headers are detected and
columns are mapped to fields.

**Data classes**
- `Table(name, rows)` — one sheet/table as text rows.
- `Component` — one extracted part. Fields: `mpn`, `manufacturer`, `description`, `value`,
  `package`, `quantity`, `references`, `datasheet_url`, `supplier_pn`, `cpn`, `alternates`,
  `dnp`, `source`, `found_by`, and `part_manufacturers` (per-part-number manufacturer map).
  Key helpers: `manufacturer_for(pn)`, `key` (dedup key), `display_name`, `searchable`.
- `TableMapping(header_row, columns, headers, alt_mpn_cols)` — which column is which field.
- `BomResult(path, tables, mappings, components, mode, messages)` — the parse result;
  `mode` ∈ `"columns" | "heuristic" | "empty"`.
- `BomReadError` — raised with a plain-language message for the user.

**File-type dispatch** (`read_tables`, by magic bytes, not extension):

| Detected content | Reader | Formats |
|---|---|---|
| `%PDF` | `_read_pdf` | PDF (text or ruled/positional tables) |
| `PK` (ZIP) | `_read_xlsx` / `_read_xlsb` / `_read_docx` / `_read_pptx` / `_read_odf` | .xlsx/.xlsm, .xlsb, .docx, .pptx, .ods/.odt |
| `\xd0\xcf\x11\xe0` (OLE) | `_read_xls`, or LibreOffice convert | .xls, and .doc/.ppt if LibreOffice is installed |
| HTML / Excel-2003 XML | `_read_html` / `_read_excel2003_xml` | SAP-style HTML exports, SpreadsheetML |
| CSV / TSV / TXT | `_read_text` | delimited text (delimiter sniffed) |
| Image magic bytes | `_ocr_image` → **raises** `BomReadError` | pictures/scans are rejected with guidance |

> Scanned/image-only PDFs and photographs are **not** processed — they raise a `BomReadError`
> asking for the original document. There is no OCR in this build.

**Header & field recognition**
- `match_field(header)` → `(field, score)`. Recognises English **and** German column names for
  `mpn`, `manufacturer`, `description`, `value`, `package`, `quantity`, `references`,
  `datasheet`, `supplier_pn`, and `cpn` (customer/internal part number, e.g. `CPN`,
  `Customer Part Number`, `Artikelnummer`, `Sachnummer`).
- `detect_mapping(table)` scores candidate header rows and assigns each column to its best field.
- `_guess_mapping_without_header(table)` handles header-less tables by finding the most
  part-number-like column.

**Extraction** (`_components_from_table`)
- Splits multi-part cells (`"ABC1; XYZ2"`, `"ABC1 / XYZ2"`) via `split_part_numbers_mfr`,
  capturing a manufacturer short-code written after a part number (e.g. `".../VIS"`).
- `resolve_manufacturer(short, field)` expands a short code (`VIS`, `WÜR`, `KAC`) to a full name
  using the BOM's manufacturer column and the `ABBREVIATIONS` table.
- Detects **DNP** ("do not populate", "nicht bestückt", etc.), falls back to the Value column for
  KiCad/Altium-style BOMs, and skips repeated headers and total/summary rows.
- `merge_duplicates` combines identical parts (sums quantities, merges designators/fields).

**Public API:** `read_bom(path) → BomResult`, `remap_bom(bom, chosen)` (apply user column
choices), `parse_manual_parts(text) → list[Component]` (the "paste part numbers" box),
`extract_components`, `merge_duplicates`.

### 4.3 `manufacturers.py` — vendor knowledge
Static data plus small lookups used to rank results and confirm matches:
- `MANUFACTURERS` — ~100 manufacturers mapping aliases → official domains.
- `ABBREVIATIONS` — short codes → full names.
- `TRUSTED_HOSTS` (authorised distributors, e.g. Mouser, Digi-Key), `AGGREGATOR_HOSTS`
  (datasheet-collector sites, ranked lower), `BLOCKED_HOSTS` (social/marketplace, excluded).
- `_OCTOPART_SLUGS` + `octopart_slugs(manufacturer)` — manufacturer slugs for Octopart lookups.
- Helpers: `domains_for`, `all_manufacturer_domains`, `name_tokens` (words that confirm a
  manufacturer inside a PDF).

### 4.4 `searcher.py` — find, download, verify
The core engine. Everything here is read-only network work plus PDF inspection.

**Data classes:** `Verification(ok, confidence, score, pages, title, reason, mfr_hit)`,
`FindResult(status, confidence, pdf_bytes, url, pages, notes, tried)`, `Stopped` (cooperative
cancellation).

**HTTP:** `make_session()` builds a `requests.Session` with retries, honouring the system proxy
(`trust_env=True`) and the OS certificate store (via `truststore`, injected in `main.py`). Limits:
`MAX_PDF_BYTES` = 80 MB, `MAX_HTML_BYTES` = 5 MB. Rotating `USER_AGENTS`.

**`WebSearch`** — keyless meta-search with automatic fallback:
1. `ddgs` across backends `google,bing,yahoo,yandex,duckduckgo,brave,mojeek`;
2. Bing RSS; 3. DuckDuckGo HTML.
Each engine has a failure counter; a dead engine is skipped until all reset. `MIN_INTERVAL`
= **1.1 s** between searches (plus 0–0.4 s jitter), enforced by `_wait_turn`. A `must_contain`
filter drops result sets that don't mention the part number/family.

**`verify_pdf(data, comp) → Verification`** — the trust gate. Extracts text with `pypdfium2`
(under `PDFIUM_LOCK`) and classifies:

| Confidence | Condition |
|---|---|
| **High** | the complete part number is printed **and** the part/family appears on the first pages |
| **Medium** | full number printed but only deep in the document (possible catalogue), **or** the part **family** is printed (ordering suffix not shown) with supporting evidence |
| **Low** | only a partial/short match, or a generic part with no unique datasheet |
| `""` (reject) | not a PDF, damaged, no text (scanned), or the part number is absent |

Scoring rewards exact matches, repeated occurrences, a manufacturer-name hit (`name_tokens`),
and datasheet-like wording; short part numbers (≤4 chars) require extra evidence. Alternates are
checked too. The per-part manufacturer (`comp.manufacturer_for`) is used so the correct vendor is
matched when a row lists several.

**`DatasheetFinder.find(comp) → FindResult`** — tries sources in order, keeping the
best-verified PDF and stopping as soon as a **High** match is found:
1. **BOM datasheet link** (`comp.datasheet_url`), and any PDF links on that page.
2. **Direct manufacturer links** (`_direct_candidates`) — Texas Instruments
   `ti.com/lit/ds/symlink/<code>.pdf`, trying generic-code variants (per-part manufacturer only).
3. **Octopart datasheet entries** (`_octopart_pdfs`) for each exact part number that has a known
   manufacturer — Octopart assigns one datasheet per part, which upgrades a family-only match to
   Medium. Rate-limited to ≤1 request/second across all workers; disables itself after repeated
   403/429.
4. **Web search** (`_queries` → `WebSearch`) — ranked by `_rank_url`: official manufacturer
   domain first (+60), then other known vendor / trusted distributor, `.pdf` and "datasheet" in
   the URL/title add points, aggregator sites are penalised, blocked hosts excluded. For each
   result it downloads a `.pdf` directly or opens a product page and extracts its PDF links
   (`_pdf_links_from_page`, including PDF URLs embedded in page scripts).

`internet_check()` is a quick reachability probe used before a run and by diagnostics.

### 4.5 `converter.py` — PDF → Markdown
`convert_pdf_to_markdown(pdf_path, md_path, meta) → (ok, message)`. Engine order:
1. **`_convert_pdfplumber`** (primary) — a layout-aware converter: headings by font size,
   full-grid **and** rule-only tables rendered as Markdown tables, bullet/bold detection,
   repeating header/footer removal, and two-column page handling.
2. **`_convert_plain`** (fallback) — page-by-page plain text if layout analysis fails.

Each file begins with a YAML front-matter block (part number, manufacturer, source URL,
confidence, date) and an intro. A scanned/no-text PDF produces a Markdown file containing a note
only and returns `ok = False`. Conversion is pure `pdfplumber` (MIT) — no OCR. Diagrams/graphics
are not reproduced (they remain in the PDF).

### 4.6 `pipeline.py` — orchestration, cache, reports
- `ItemResult` — per-component result: `status`, `confidence`, `pdf_path`, `md_path`, `url`,
  `pages`, `notes`, `tried`, `finished`.
- `Library` — a shared `_Library/` cache with `index.json`, keyed by `Component.key`. A datasheet
  is downloaded once; later runs (and later rows) reuse it. Re-running a BOM fills only the gaps.
- `Job` — runs the whole batch. Up to **8** workers (default **6**) via `ThreadPoolExecutor`.
  Per component (`_process`): check the library → `DatasheetFinder.find` → save the PDF to
  `Datasheets_PDF/` (status *Found*, i.e. High/Medium) or `_NEEDS_REVIEW/` (status *Needs review*,
  i.e. Low) → convert to Markdown. Only High/Medium results are written to the `Library` cache.
  UI callbacks (`on_item`, `on_log`) report progress. `stop` (an `Event`) cancels cooperatively.
- **Shared view helpers** (used by both the window and the HTML report so they always agree):
  `status_label(item)` → `Success` if a PDF was saved else `Manual Check Required`;
  `verification_text(item)` → e.g. `exact: 'LM358DR' found in PDF` / `unverified: only '…' found`;
  `source_label(item)` → `existing file` (from cache) / `manufacturer (<name>)` / `distributor (…)`
  / `web`.
- **Report writers:** `_write_excel` (REPORT.xlsx, summary + detail sheets, clickable links),
  `_write_markdown` (REPORT.md), `_write_html` (REPORT.html — searchable, filterable, sortable
  table matching the in-app columns), plus `search_details.txt`.
- `convert_pdfs(...)` — a standalone helper to convert existing PDFs to Markdown without searching.

### 4.7 `main.py` — graphical user interface
A single-window Tkinter app (`App`), themed with sv-ttk (falls back to the `clam` theme if the
theme is unavailable). Layout: header bar → controls card (Choose BOM / paste box / START / Stop /
progress) → stat tiles (Components / Success / Manual check) → results table → footer
(View Results / Open folder / Remove selected).

The results **table** has the columns: `# · CPN · Description · Status · Matched MPN ·
Manufacturer · Verification · Source · PDF File · Markdown File`. Rows are colour-coded live
(green = Success, red = Manual check, blue = searching). Double-clicking a row opens its datasheet.
At startup, `truststore.inject_into_ssl()` enables the OS certificate store; a global Tk error
handler writes to the log and shows a dialog.

---

## 5. End-to-end data flow

```mermaid
flowchart TD
    A[BOM file or pasted parts] --> B[bom_reader.read_bom]
    B -->|list of Component| C[GUI: review table]
    C -->|START| D[pipeline.Job.run]
    D --> E{Library cache hit?}
    E -->|yes| H[Reuse cached PDF]
    E -->|no| F[searcher.DatasheetFinder.find]
    F --> F1[BOM link] --> V
    F --> F2[Direct manufacturer link] --> V
    F --> F3[Octopart entry] --> V
    F --> F4[Web search + rank] --> V
    V[verify_pdf: part number inside PDF?] -->|High/Medium| H
    V -->|reject| F
    H --> G[Save PDF -> Datasheets_PDF or _NEEDS_REVIEW]
    G --> I[converter: PDF -> Markdown]
    I --> J[ItemResult]
    J --> K[Reports: REPORT.html / .xlsx / .md / search_details.txt]
    J --> L[GUI table updates live]
```

---

## 6. Concurrency & threading model

```mermaid
flowchart LR
    UI[Tk main thread] -- queue.Queue --> UI
    UI -->|START| W[1 worker thread: Job.run]
    W --> P[ThreadPoolExecutor: up to 8 workers]
    P --> T1[Worker 1: own DatasheetFinder]
    P --> T2[Worker 2: own DatasheetFinder]
    P --> Tn[Worker n: own DatasheetFinder]
```

- The **Tk GUI runs on the main thread only.** All work happens on background threads; results
  reach the UI through a `queue.Queue` polled every 100 ms (`App._poll`). Tk widgets are never
  touched from worker threads.
- `Job.run` launches a `ThreadPoolExecutor`. Each worker thread gets **its own**
  `DatasheetFinder` (via `threading.local`), hence its own `WebSearch` and HTTP session.
- **Search throttle is per worker** (`MIN_INTERVAL` = 1.1 s in each `WebSearch`), so up to
  `workers` search streams run in parallel, each spacing its own requests.
- **Octopart throttle is global** — a class-level lock allows ≤1 Octopart request/second across
  all workers, and self-disables after repeated 403/429.
- **PDF text extraction is globally serialised** through `PDFIUM_LOCK` (pypdfium2 is not
  thread-safe); downloads and conversions still overlap.
- Cancellation is cooperative: the shared `stop` `Event` raises `Stopped` at check points; the
  report is still written.

---

## 7. Interfaces

### 7.1 User interface (GUI)
`main.py` — choose a BOM file or paste part numbers, START/Stop, live colour-coded table, stat
tiles, and three result actions (**View Results** opens REPORT.html; **Open folder**; **Remove
selected**).

### 7.2 File-system interface
- **Input:** a BOM file (Excel/CSV/Word/PowerPoint/PDF/ODS/HTML/TXT) or typed part numbers.
- **Output (per run), under `Results/<JobName>_<date>_<time>/`:**

  | Artifact | Content |
  |---|---|
  | `Datasheets_PDF/` | verified datasheet PDFs (status *Found* — High/Medium confidence) |
  | `Datasheets_Markdown/` | the same datasheets as `.md` files |
  | `_NEEDS_REVIEW/` | Low-confidence PDFs + `.md` to check by hand |
  | `REPORT.html` | interactive results table (search / filter / sort) |
  | `REPORT.xlsx` | Excel report (summary + per-component detail, clickable links) |
  | `REPORT.md` | the same report in Markdown |
  | `search_details.txt` | every URL tried per component and why it was accepted/rejected |

- **Shared cache:** `Results/_Library/` (datasheets + `index.json`), reused across all runs.
- **Logs:** `logs/datasheet_agent.log` (or OS temp if the folder is read-only).

### 7.3 Network interface
Outbound **HTTPS only**. No inbound ports, no telemetry. Honours the system proxy and the OS
certificate store (works behind corporate TLS inspection). Hosts contacted:
- search engines via `ddgs` (backends: Google, Bing, Yahoo, Yandex, DuckDuckGo, Brave, Mojeek),
  plus Bing-RSS and DuckDuckGo-HTML fallbacks,
- `octopart.com`,
- manufacturer and authorised-distributor sites from which PDFs are downloaded.

Only part numbers (and, for generic parts, descriptions) are sent as search queries; **the BOM
file itself is never uploaded.**

### 7.4 Launchers
- `START Datasheet Agent.bat` → `runtime\pythonw.exe -E -s app\main.py` (no console window).
- `START (show errors).bat` → `runtime\python.exe` (console; prints any start-up error).

### 7.5 Internal (programmatic) API
The modules are usable as a library: `bom_reader.read_bom`, `bom_reader.parse_manual_parts`,
`pipeline.Job(...).run()`, `pipeline.convert_pdfs(...)`, `searcher.DatasheetFinder(...).find(...)`,
`searcher.verify_pdf(...)`, `converter.convert_pdf_to_markdown(...)`.

---

## 8. Status & confidence model

**Internal status** (`ItemResult.status`, see `STATUS_ORDER`): `Found`, `Found (library)`,
`Needs review`, `Not found`, `Skipped`, `Error`, `Stopped`.
**Confidence** (from `verify_pdf`): `High`, `Medium`, `Low`, `""`.

**Displayed status** (window and REPORT.html), via `status_label` — the rule is simply *was a PDF
saved?*:

| Displayed | Meaning | Source statuses |
|---|---|---|
| **Success** (green) | a datasheet PDF was saved | `Found` (High/Medium), `Found (library)`, and `Needs review` (Low — the file is also copied to `_NEEDS_REVIEW/`) |
| **Manual Check Required** (red) | no datasheet saved; needs a human | `Not found`, `Error`, `Skipped`, `Stopped` |

> Note: a Low-confidence match is displayed as **Success** because a file was produced, but it is
> additionally placed in `_NEEDS_REVIEW/` and its Verification text flags it as unverified — so a
> reviewer can still find and check it.

The **Verification** column reads `exact: '<MPN>' found in PDF` (High) or
`unverified: only '<token>' found in PDF` (Medium/partial). The **Source** column reads
`existing file`, `manufacturer (<name>)`, `distributor (<host>)`, or `web`.

---

## 9. Configuration & extension points

- **Add a manufacturer / domain:** add a line to `MANUFACTURERS` in `manufacturers.py`
  (aliases → domains). This improves ranking and in-PDF verification automatically.
- **Add a short-code:** add to `ABBREVIATIONS`.
- **Add a direct-link pattern:** extend `DatasheetFinder._direct_candidates` (currently TI).
- **Speed vs. coverage:** `Job(workers=…)` (≤8) and `WebSearch.MIN_INTERVAL` (seconds) are the two
  levers. Lower delay / more workers = faster but higher risk of search-engine rate-limiting.
- **Recognise another CPN header:** add the header text to the `cpn` branch of `match_field`.
- **Download size caps / timeouts:** `MAX_PDF_BYTES`, `MAX_HTML_BYTES`, and the `_get` timeouts in
  `searcher.py`.

---

## 10. Error handling & resilience

- BOM parsing raises `BomReadError` with a plain-language message shown to the user (bad format,
  password-protected, scanned image, damaged file).
- One failing component never stops the batch: `Job.run` isolates each item; an unexpected error
  marks that row `Error` and continues. The reports are always written, even after a crash or Stop.
- Network failures, dead links, and blocked downloads are caught per URL and logged; the finder
  moves on to the next candidate.
- Search engines failing or rate-limiting trigger automatic fallback to other engines; persistent
  failure is reported as "no search results received".
- A global Tk exception handler logs the traceback and shows a dialog instead of crashing silently.

---

## 11. Runtime & startup sequence

1. A launcher starts `runtime\pythonw.exe app\main.py` (bundled Python 3.12; nothing installed).
2. `main.main()` sets Windows DPI awareness, injects the OS certificate store (`truststore`), and
   creates the `App` window (sv-ttk theme).
3. The user selects a BOM (or pastes parts); `bom_reader.read_bom` parses it on a background
   thread and the table fills.
4. On **START**, `internet_check` runs, then a `Job` processes all components across the thread
   pool, emitting live updates to the UI queue.
5. On completion the reports are written and the window offers **View Results** (REPORT.html).

---

*End of document. All statements above reflect the source in `app/` for Datasheet Agent 1.0.0.*
