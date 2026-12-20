# AGENTS.md

Single-file Python CLI (French UI) that generates monthly invoice (`facture_*.xlsx`) and delivery note (`bon_de_livraison_*.xlsx`) Excel files from interactive product/quantity entry. No tests, lint config, or git repo.

## Environment & running

- `venv/` exists (Python 3.14) with `openpyxl` installed; if missing, run `.\venv\Scripts\python.exe -m pip install openpyxl`. Always invoke the venv interpreter explicitly.
- Run: `.\venv\Scripts\python.exe facture_bdl_generator.py`
- Regenerate blank templates: `.\venv\Scripts\python.exe facture_bdl_generator.py --template` (writes to `templates/`, not the root). Root `facture_template.xlsx` / `bdl_template.xlsx` are shipped copies; `files.zip` and `files2.zip` are stale distribution snapshots of the same files — do not treat them as source.
- The app is fully interactive (`input()`, ANSI clear-screen, French prompts) and blocks until completed; there is no non-interactive/test mode. For quick logic checks, import functions directly (e.g. `parse_items`, `resolve`, `build_facture`, `build_bdl`) with the venv interpreter.

## Architecture

- All logic is in `facture_bdl_generator.py`; no packages or modules.
- Config at top of file: `PRODUCTS` (OrderedDict name -> TTC price), `COMPANY`, `CLIENT`, `TVA_RATE`, `OUTPUT_DIR` (`output/`), `AI_ENABLED`, `OLLAMA_MODEL`, unusual-quantity thresholds.
- Data model: `history` list of `{id, facture, product, qty}` is the single source of truth. `facture` 0 (`BASELINE`) holds quantities imported from an existing `.xlsx`; positive numbers are "petites factures". `compute_totals` aggregates per product across all factures; final invoice/BL and `output/session_MM_YYYY.json` are built from these totals.
- `save_session` runs after every command; resuming via `.json` restores month/year/history; resuming via `.xlsx` reads `Produit`/`Qté` columns (`read_quantities_from_xlsx`) and treats them as baseline.
- `--template` builds templates from `build_facture(..., template=True)` / `build_bdl(..., template=True)` (blank quantities, all products listed).
- In-session `j [path]` / `json` / `import` loads Gemini-style JSON (`[{date, items:[{name, qte}]}]`) from a file or pasted multi-line input. `parse_json_notes` normalizes notes, `resolve_catalog` maps Arabic/Latin aliases to exact `PRODUCTS` names (alias table + water/Hamoud rules + fuzzy fallback), and `import_notes` creates one new petite facture per note (storing optional `date` in history entries; displayed in `v`/`a`).
- In-session `t [path]` / `test` / `test-json` or CLI `--test-json [path]` runs the same JSON parsing/mapping without touching session history and writes `output/test_json_<timestamp>.xlsx` (`build_json_test`): sheet `Détail` lists rows grouped/split by date with subtotals, sheet `Par date` pivots quantities by product × date with TTC totals; unknown products are highlighted yellow rather than dropped.
- In-session `x [path]` / `xjson` / `from-xlsx` / `xlsx-to-json` or CLI `--xlsx-to-json <path>` reads the `Détail` sheet back (`read_json_test_xlsx`) and writes Gemini-schema JSON to `output/json_from_<xlsx stem>.json` (`write_json_notes`); subtotal rows delimit notes, `Date inconnue` becomes `null`, and edited Qté cells are preserved.

## Conventions / quirks

- Product names in UI/Excel are matched by fuzzy French token matching (`norm`, `score_product`, `resolve`); `PRODUCTS` order defines menu numbers and sheet row order. When adding products, keep exact names in `PRODUCTS` since invoices, imported files, and AI validation all compare against it.
- `ai <text>` calls local Ollama at `http://localhost:11434` with `qwen2.5:1.5b` (must be pulled separately) and always falls back to offline `parse_items` if Ollama is unavailable; AI output is validated against `PRODUCTS`.
- Sheets are written with formulas for line amounts (`=C*D`) and totals; TTC written-in-words uses the custom French number code (`number_to_french_words`), not a library.
- Windows-specific: `os.system("")` enables ANSI; stdout is reconfigured to UTF-8; output paths use `os.path.join` and `os.makedirs(..., exist_ok=True)` before saving.
- `prompt_gemini.txt` is the canonical extraction prompt sent to Gemini; its catalog must use exact `PRODUCTS` names and stay in sync with `_ALIAS_GROUPS` / `_guess_catalog`.
- Documentation is `README.md` (English, user-facing); keep it in sync if changing commands/config or dependencies (`requirements.txt`).
