# xls-to-md 📄➜🤖

> **Convert XLS, XLSX, CSV and Google Sheets into clean, structured Markdown — optimised for RAG pipelines and LLM ingestion.**

[![Python](https://img.shields.io/badge/python-3.10%2B-blue?logo=python)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)

---

## What it does

`xls-to-md` transforms spreadsheet data — whether stored locally or in Google Sheets — into a predictable Markdown document structure that AI agents and retrieval systems can parse reliably.

Most RAG pipelines ingest plain text or Markdown. Raw spreadsheet exports break LLM context windows with:

- `NaN` / `None` / `NaT` tokens that add noise without meaning
- Embedded `\n` and `\r\n` inside cells that shatter table alignment
- No structural anchors, making chunking strategies unreliable

`xls-to-md` solves all three problems in a single command.

---

## Why the output is ideal for AI

| Problem in raw data | How `xls-to-md` fixes it |
|---|---|
| `NaN`, `NaT`, `None` tokens pollute the context | Replaced with `""` before rendering |
| Embedded newlines inside cells break GFM tables | Stripped via `str.replace(r"[\r\n]+", " ")` |
| No document structure for chunkers | H1 → H2 → bullets → table → `---` hierarchy |
| Multiple sheets produce one unstructured blob | Each sheet gets its own H2 section with row/column metadata |
| LLM doesn't know what file was ingested | Provenance metadata embedded in H1 header |

The generated document works with **heading-based**, **delimiter-based**, and **sliding-window** chunking strategies out of the box.

---

## Output structure

```markdown
# report.xlsx

> **3 table(s) processed** — source: `report.xlsx` | converted for RAG pipeline ingestion.

## Sales Q1

- **Linhas:** 120
- **Colunas:** 8

| product   | region   |   revenue |
|:----------|:---------|----------:|
| Widget A  | LATAM    |   9450.00 |
| Widget B  | NA       |  12300.50 |

---

## Sales Q2
...
```

---

## Installation

```bash
# 1. Clone the repository
git clone https://github.com/<your-org>/xls-to-md.git
cd xls-to-md

# 2. Create and activate a virtual environment (recommended)
python -m venv .venv
source .venv/bin/activate      # macOS / Linux
.venv\Scripts\activate         # Windows

# 3. Install dependencies
pip install -r requirements.txt

# 4. (Google Sheets only) Install Google API libraries
pip install -r requirements-google.txt
```

### Dependencies

| Package | Purpose |
|---|---|
| `pandas` | DataFrame engine for CSV / Excel parsing |
| `openpyxl` | Reader for `.xlsx` (Excel Open XML) |
| `xlrd` | Reader for legacy `.xls` (Excel Binary) |
| `tabulate` | Backend for `pandas.DataFrame.to_markdown()` |
| `google-auth-oauthlib` | OAuth 2.0 flow for Google Sheets |
| `google-api-python-client` | Google Sheets API v4 client |
| `google-auth-httplib2` | HTTP transport for Google auth |

---

## Usage

### CLI reference

```
usage: xls-to-md [-h] (-i FILE | -d DIR | -s URL) -o DIR

options:
  -h, --help            show this help message and exit
  -i, --input FILE      Single source file (.csv, .xls, or .xlsx).
  -d, --input-dir DIR   Directory of spreadsheet files (processed recursively).
  -s, --sheet-url URL   Google Sheets URL. Requires credentials.json in the
                        current working directory.
  -o, --output-dir DIR  Destination directory where .md files will be written.
```

The flags `-i`, `-d`, and `-s` are **mutually exclusive** — choose exactly one per run.

---

### Mode 1 — Single file

```bash
python xls_to_md_converter.py -i data/report.xlsx -o output/
# → output/report.md
```

---

### Mode 2 — Batch directory

Processes all `.csv`, `.xls`, and `.xlsx` files found **recursively** inside the directory.

```bash
python xls_to_md_converter.py -d data/ -o output/
# → output/sales.md, output/costs.md, output/summary.md, ...
```

Each file produces one `.md` file. Corrupt or unreadable files are **logged and skipped** — the rest of the batch continues.

---

### Mode 3 — Google Sheets

#### Prerequisites: `credentials.json`

> [!IMPORTANT]
> This mode requires a Google Cloud OAuth 2.0 client credentials file placed in the **current working directory** as `credentials.json`.

📖 **Full step-by-step setup guide: [docs/GOOGLE_SETUP.md](docs/GOOGLE_SETUP.md)**

**Quick summary:**

1. Go to [Google Cloud Console](https://console.cloud.google.com/) → **APIs & Services** → **Library**.
2. Enable the **Google Sheets API**.
3. Go to **APIs & Services** → **Credentials** → **Create Credentials** → **OAuth 2.0 Client ID**.
4. Choose **Desktop app**, download the JSON file, and rename it to `credentials.json`.
5. Place `credentials.json` in the directory where you run the command.

On the **first run**, a browser window opens for you to authorise access. The token is cached in `token.json` — subsequent runs are silent (auto-refresh).

> [!NOTE]
> `token.json` contains your OAuth access token. Add both files to `.gitignore` to avoid committing credentials.

```bash
# Convert a public or private Google Sheet
python xls_to_md_converter.py \
    -s "https://docs.google.com/spreadsheets/d/<SPREADSHEET_ID>/edit" \
    -o output/
# → output/<SPREADSHEET_ID>.md
```

---

### Python API

```python
from pathlib import Path
from xls_to_md_converter import (
    process_file_to_markdown,
    process_local_directory,
    authenticate_google,
    extract_google_sheets_data,
    clean_dataframe,
    generate_markdown_output,
    DataIngestionError,
)

# Single file
try:
    process_file_to_markdown("data/inventory.xlsx", "output/inventory.md")
except DataIngestionError as e:
    print(f"Could not process file: {e}")

# Batch directory
process_local_directory(
    input_dir=Path("data/"),
    output_dir=Path("output/"),
)

# Google Sheets
service = authenticate_google()
sheets  = extract_google_sheets_data(service, "https://docs.google.com/...")
cleaned = {name: clean_dataframe(df) for name, df in sheets.items()}
generate_markdown_output(cleaned, output_dir=Path("output/"), original_filename="my_sheet")
```

---

## Architecture

```
main()                          ← CLI router (3 mutually exclusive modes)
│
├── Mode A: process_file_to_markdown()       ← single-file orchestrator
│       │
│       ├── extract_data()                   ← reads CSV / XLS / XLSX
│       ├── clean_dataframe()                ← NaN→"" | \n/\r→" "
│       └── generate_markdown_output()       ← renders + writes .md
│
├── Mode B: process_local_directory()        ← batch orchestrator
│       │                                    ← rglob discovery
│       └── (same E→C→G pipeline per file)   ← fault-tolerant loop
│
└── Mode C: authenticate_google()            ← OAuth 2.0 flow
        + extract_google_sheets_data()       ← Sheets API v4 batchGet
        + clean_dataframe()
        + generate_markdown_output()
```

### Custom exception

`DataIngestionError` is raised for:
- File/directory not found
- Unsupported extension
- Corrupt or password-protected file
- Google Sheets API errors
- Unparseable Spreadsheet URL

The CLI catches it and prints a human-friendly message — **no stack trace** shown to end users.

---

## Supported sources

| Source | Format | How |
|---|---|---|
| `.csv` | Comma-Separated Values | `pandas.read_csv` |
| `.xlsx` | Excel Open XML | `openpyxl` engine |
| `.xls` | Legacy Excel Binary | `xlrd` engine |
| Google Sheets | Any sheet via URL | Sheets API v4 `batchGet` |

---

## Security notes

- `credentials.json` — contains your Google Cloud client secret. **Never commit this file.**
- `token.json` — contains your OAuth access token. **Never commit this file.**

Add both to `.gitignore`:

```gitignore
credentials.json
token.json
```

---

## Contributing

1. Fork the repository
2. Create a feature branch: `git checkout -b feat/my-feature`
3. Commit your changes: `git commit -m "feat: add my feature"`
4. Open a Pull Request

---

## License

MIT © 2024 — see [LICENSE](LICENSE) for details.
