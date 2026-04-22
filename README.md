# 🧹 Excel Cleaner

Web app for structural cleaning of Excel files before MDM ingestion
(one header row, then data, no blanks, no merges, no footer totals).

## What it does

- **Analyzes** the structure of messy files: detects titles, empty rows/cols, separator columns, merged cells, footers with totals.
- **Before/after preview** with color-coded highlights.
- **Remembers templates** per filename pattern (regex). Next upload → auto-clean.
- **Detects structure changes** and asks for confirmation before updating the template.
- **Advanced templates (transformers)** — predefined cleaning logic for known file types.
  The app auto-detects the file type by filename, picks the right transformer,
  and produces MDM-ready output with no user configuration. Currently supported:
  - `Benavides / Buenavides Daily Sales` — CSV, cleans totals row + scientific-notation codes + currency, adds Date from Año/Mes/Día
  - `Rabbit Monthly Inventory` — xlsx, transposes cities from columns to rows, fills down supplier, adds Date from filename
  - `El Duero Monthly Sales` — xlsx, picks Spanish-month sheet, resolves formulas to values, cleans #REF! leftovers, adds Date from sheet name
  - `Guadalajara Quarterly Report` — xlsx, unpivots total × monthly% into one row per month, adds Date from sheet name quarter
- **Batch mode** — drop 10+ files at once, see a status dashboard, bulk-clean the ones that match templates, review the rest individually.
- **Original backups** (30 days by default).
- **Cleaning report** — in-app preview + downloadable `.txt`. For batches, a combined `report.txt` inside the ZIP.

## Local run

```bash
pip install -r requirements.txt
streamlit run app.py
```

Open `http://localhost:8501` in a browser.

Data (templates + backups) lives under `./data/`:
- `data/templates/<user>/<name>.json` — saved templates
- `data/backups/YYYYMMDD/<user>__<ts>__<file>.xlsx` — originals

## Flows

### Single file
1. Upload one `.xlsx` — app matches it against saved templates.
2. **Template matches, structure OK** → auto-clean → result-first screen with downloads.
3. **No template OR structure changed** → review screen with collapsible summary + manual adjustment → confirm → result.

### Batch (2+ files)
1. Upload multiple files via drag & drop.
2. Dashboard shows status buckets: ✅ Ready / ⚠️ Changed / 🆕 New.
3. One-click "Clean all ready" handles matching files instantly.
4. "Review →" on Changed/New opens a single-file review, then returns to the batch.
5. When done, download everything as one ZIP (cleaned files + combined report).

## Architecture (designed for portability)

```
app.py                     Streamlit UI + router
cleaning/
├── analyzer.py            detect structure of dirty file
├── operations.py          execute cleaning (basic cleanup)
├── merged_cells.py        merge handling per zone
├── diff.py                compare against template
├── batch.py               batch state management
└── transformers/          advanced per-file-type cleaning
    ├── base.py            FileTransformer interface + TransformerResult
    ├── helpers.py         Spanish months, date extraction, currency, scientific notation
    ├── registry.py        list of all transformers + auto-detection
    ├── benavides.py       Benavides Daily Sales (CSV)
    ├── rabbit.py          Rabbit Monthly Inventory (xlsx, unpivot cities)
    ├── el_duero.py        El Duero Monthly Sales (xlsx, formula → value)
    └── guadalajara.py     Guadalajara Quarterly (xlsx, split total × monthly%)
templates/
├── model.py               Template, SheetConfig, MergeRules
├── matcher.py             filename ↔ template match
└── regex_suggester.py     auto-suggest regex + plain-English explanation
platform_layer/            ⚠️ environment-dependent layer
├── config.py              env → backend selection
├── storage.py             abstract + LocalStorage
└── auth.py                abstract + LocalAuth
ui/
├── components.py          reusable (sheet editor, summaries)
├── preview_view.py        before/after with color coding
├── diff_view.py           structure diff display
└── report_view.py         cleaning reports (single + batch)
data/                      local storage (gitignored)
```

### Adding a new transformer

To add cleaning logic for a new file type:

1. Create `cleaning/transformers/your_filename.py` with a class inheriting from `FileTransformer`.
2. Implement `matches(filename)` (typically a regex) and `transform(file_bytes, filename) -> TransformerResult`.
3. Register the instance in `cleaning/transformers/registry.py` in the `TRANSFORMERS` list.

Each transformer keeps its tweakable parameters (sheet name, column names, regex patterns) in a `CONFIG` dict at the top of the module — edit that, not the logic, when the file format changes.

### `platform_layer/`

The only layer that changes per environment. Rest of the code uses only `get_storage()` and `get_current_user()`.

Switch environment via `APP_ENV`:
- `APP_ENV=local` (default) → `LocalStorage`, `LocalAuth`
- `APP_ENV=azure` → `AzureBlobStorage`, `AzureADAuth` (TBD)
- `APP_ENV=databricks` → `DatabricksVolumeStorage`, `DatabricksAuth` (TBD)

## Deployment — what's left to add

### Databricks Apps (preferred)

Create `app.yaml`:
```yaml
command: ["streamlit", "run", "app.py"]
env:
  - name: APP_ENV
    value: databricks
```

Implement `DatabricksVolumeStorage` in `platform_layer/storage.py` using Databricks SDK (writes to Unity Catalog Volume). User identity is available in request headers:
- `X-Forwarded-User`
- `X-Forwarded-Email`

### Azure App Service

Dockerfile + container. `APP_ENV=azure`. Storage via Azure Blob + Managed Identity, auth via Azure AD middleware (or App Service Easy Auth).

## Known limitations (MVP)

- `.xlsx`, `.xlsm`, and `.csv` supported.
- CSV: auto-detects delimiter (`,` `;` `|` `\t`) and encoding (UTF-8, Windows-1250, ISO-8859-2).
- CSV output preserves the source delimiter; files are written as UTF-8 with BOM (Excel-friendly).
- Multi-sheet: template remembers required sheets; extras are skipped.
- "Per team" scope: currently per user. Easy extension in `LocalStorage.list_templates`.
- Data types: this version focuses on STRUCTURE. Date/number format cleaning is a later iteration.

## Environment variables

```bash
export APP_ENV=local                      # local | azure | databricks
export APP_DATA_DIR=./data                # directory for local mode
export APP_BACKUP_DAYS=30                 # backup retention
export APP_LOCAL_USER=jan_kowalski        # local-mode user
export APP_LOCAL_TEAM=sales_analytics     # local-mode team
```

