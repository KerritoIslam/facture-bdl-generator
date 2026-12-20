# Monthly Invoice & Delivery Note Generator

A single-file Python command-line tool that generates monthly invoice and delivery note Excel workbooks for an Algerian wholesale business. It supports fast interactive product entry, multiple small invoices per month, session persistence, spreadsheet baselines, and an optional Gemini/Ollama-assisted workflow for turning handwritten notes into structured JSON.

The terminal interface and generated documents are in French.

## Features

- **Interactive CLI dashboard** with product menu, current small invoice, and live monthly totals.
- **Tolerant product entry** using fuzzy matching for typos, abbreviations, and Arabic/Latin aliases.
- **Unusual quantity warnings** to catch accidental entries such as `3500` instead of `35`.
- **Monthly aggregation** across numbered small invoices (`petites factures`) into one invoice and one delivery note.
- **Excel output** with formulas for line amounts and totals, configurable VAT, and TTC amount written in French words.
- **Session persistence** to `output/session_MM_YYYY.json` with resume support.
- **Existing `.xlsx` import** as starting quantities (reads `Produit` and `Qté` columns).
- **Gemini JSON workflow**: import structured notes from a file or pasted multi-line JSON, with Arabic/Latin normalization to the exact product catalog.
- **JSON test reports**: generate an Excel workbook split by date to verify extracted items and quantities before importing.
- **Round-trip editing**: edit the test workbook in Excel and convert it back to JSON.
- **Optional local AI parsing** through Ollama with automatic fallback to offline fuzzy parsing.

## Requirements

- Python 3.9+ (tested with Python 3.14)
- `openpyxl>=3.1`
- Optional: [Ollama](https://ollama.com) with the configured local model for the `ai` command

## Installation

From the repository root:

```bash
python -m venv venv
```

Activate the virtual environment:

```powershell
# Windows (PowerShell)
.\venv\Scripts\Activate.ps1
```

```bash
# macOS / Linux
source venv/bin/activate
```

Install dependencies:

```bash
pip install -r requirements.txt
```

On Windows, you can also invoke the virtual environment interpreter directly:

```powershell
.\venv\Scripts\python.exe facture_bdl_generator.py
```

## Usage

```bash
python facture_bdl_generator.py
```

At startup, choose:

1. Start from scratch (asks for month and year).
2. Resume an existing `.json` session or load an `.xlsx` file as baseline quantities.

### Quick Entry

Product names are matched fuzzily and are tolerant of common misspellings. Separate multiple entries with commas:

```text
guedila 35
1 35, 2 218
ifrut 36, manba 1,5 218
```

- A trailing number is treated as the quantity.
- A leading menu number can be used instead of a product name.
- If a name is ambiguous, the CLI offers candidate products.
- Unusual quantities trigger a confirmation prompt.

### Session Commands

| Command | Description |
| --- | --- |
| `n` | Move to the next small invoice |
| `u` | Undo the last line |
| `a` | View all small invoices |
| `v [n]` | View/edit invoice `n` |
| `c [n]` | Copy invoice `n` into a new invoice |
| `j [file]` | Import JSON from a file or pasted multi-line input |
| `t [file]` | Test JSON and generate an Excel verification report |
| `x [file]` | Convert a test `.xlsx` workbook back to JSON |
| `ai <text>` | Parse free text with local Ollama (preview before adding) |
| `w` | Save the session |
| `h` | Show help |
| `s` | Finish and generate the final invoice and delivery note |

Inside `v [n]` edit mode:

- Type an invoice number to switch to it.
- `p` / `n` moves to the previous / next invoice.
- `q <line> <qty>` changes a quantity.
- `d <line>` deletes a line.
- `+ <product> <qty>` adds a line.
- `b` returns to the main session.

### Command-Line Options

| Option | Description |
| --- | --- |
| `--template` | Generate blank invoice and delivery note templates in `templates/` |
| `--test-json [FILE]` | Parse a JSON file (or prompt for pasted JSON if omitted) and generate a test report workbook |
| `--xlsx-to-json FILE` | Convert a test report workbook back into Gemini-schema JSON |

## JSON Workflow (Gemini)

The repository includes `prompt_gemini.txt`, a ready-to-use prompt for extracting handwritten order notes from images with Gemini.

The expected JSON schema is:

```json
[
  {
    "date": "18/10/26",
    "items": [
      { "name": "JUS (24 BT)", "qte": 7 },
      { "name": "IFRUIT 0,33", "qte": 15 }
    ]
  }
]
```

`date` uses `DD/MM/YY` or `null`. `name` must be an exact product name from the `PRODUCTS` catalog in `facture_bdl_generator.py`. Unknown date values are treated as unknown; unknown product names are reported rather than silently invented.

### 1. Test the JSON Before Importing

In-session:

```text
t
t path/to/notes.json
```

Or from the command line:

```bash
python facture_bdl_generator.py --test-json path/to/notes.json
```

This writes `output/test_json_<timestamp>.xlsx` without modifying the current bill. The workbook contains:

- `Détail` — date, product, quantity, TTC unit price, TTC amount, and subtotals per note/date.
- `Par date` — product × date quantity pivot with TTC totals per date.

Unknown products are highlighted in yellow instead of being dropped.

### 2. Convert the Test Workbook Back to JSON

After reviewing or editing quantities in Excel, convert the `Détail` sheet back:

In-session:

```text
x
x output/test_json_<timestamp>.xlsx
```

Or from the command line:

```bash
python facture_bdl_generator.py --xlsx-to-json output/test_json_<timestamp>.xlsx
```

This writes `output/json_from_<source_name>.json`. Edited quantities are preserved, `Date inconnue` becomes `null`, and unknown product labels are kept as-is.

### 3. Import JSON into the Bill

In-session:

```text
j path/to/notes.json
```

Or type `j` and paste multi-line JSON directly. A blank line cancels the paste. Each note becomes a new numbered small invoice; if a date is present, it is stored and displayed with the invoice in `v` and `a`. Arabic names, transliterations, abbreviations, and variants such as `water big`, `ماء 1.5ل`, or `حمود كانيطة` are mapped to the exact `PRODUCTS` names.

## Optional Local AI Parsing

The `ai <text>` command can parse free-form text with a local Ollama model. It never adds items without showing a preview and asking for confirmation, and AI results are validated against the product catalog.

Install Ollama, pull the model, then use the command:

```bash
ollama pull qwen2.5:1.5b
```

```text
ai gedila trente cinq, ifrut 36
```

If Ollama is unavailable, the CLI automatically falls back to the offline fuzzy parser. Settings are at the top of `facture_bdl_generator.py`:

- `AI_ENABLED`
- `OLLAMA_URL` (default `http://localhost:11434`)
- `OLLAMA_MODEL` (default `qwen2.5:1.5b`; e.g. `qwen2.5:7b` for better accuracy)
- `AI_TIMEOUT`

## Configuration

Edit the configuration section at the top of `facture_bdl_generator.py`:

| Setting | Purpose |
| --- | --- |
| `COMPANY` | Business name, address, registration numbers, and city |
| `CLIENT` | Client name and address shown on documents |
| `TVA_RATE` | VAT rate (default `0.19`) |
| `PRODUCTS` | Ordered product catalog: exact display name → TTC unit price |
| `OUTPUT_DIR` | Output directory (default `output`) |
| `UNUSUAL_FACTOR` / `UNUSUAL_ABS` | Thresholds for unusual quantity warnings |

Product order defines menu numbers and Excel row order. When adding or renaming products, keep exact names synchronized across:

- `PRODUCTS` in `facture_bdl_generator.py`
- `_ALIAS_GROUPS` / `_guess_catalog` in `facture_bdl_generator.py`
- The catalog in `prompt_gemini.txt`

## Output Files

| File | Description |
| --- | --- |
| `output/facture_MM_YYYY.xlsx` | Final monthly invoice |
| `output/bon_de_livraison_MM_YYYY.xlsx` | Final monthly delivery note |
| `output/session_MM_YYYY.json` | Saved session (resume with startup option 2) |
| `output/test_json_<timestamp>.xlsx` | JSON verification workbook |
| `output/json_from_<name>.json` | JSON exported from a test workbook |
| `templates/facture_template.xlsx` | Blank invoice template (`--template`) |
| `templates/bdl_template.xlsx` | Blank delivery note template (`--template`) |

## Project Structure

```text
.
├── facture_bdl_generator.py   # Main CLI and Excel generation logic
├── prompt_gemini.txt          # Extraction prompt for handwritten note images
├── requirements.txt           # Python dependencies
├── facture_template.xlsx      # Shipped invoice template
├── bdl_template.xlsx          # Shipped delivery note template
└── README.md
```

## Notes

- All monetary values are in Algerian dinars (DZD) and configured as TTC prices.
- The tool is designed for Windows terminals but uses standard Python libraries and works on macOS/Linux as well.
- Generated files are written to `output/`; this directory is excluded from version control by `.gitignore`.
