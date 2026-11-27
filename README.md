# Lineage Viewer

Turn an Excel lineage sheet into **one interactive, offline HTML file**: column-level lineage from source to
consumption, plus an ERD of the model, in the spirit of dbdiagram.

```
Excel template (.xlsx)  ──►  lineage_build.py  ──►  <workbook>_Viewer.html
  Lineage sheet, plus          validates, fills          single file: share it by mail / Teams / SharePoint,
  optional detail sheets       gaps, lays out            opens in any browser, no internet needed
```

## Features

| View | What it does |
|---|---|
| **Lineage** | Source → Stage → Bronze → Silver → Gold, drawn in layer swimlanes. Every arrow is one source column → one target column, coloured by transformation type and styled by role (primary, fallback, input, join key, filter). |
| **Trace** | Click any column to see where it comes from and where it goes: upstream / both / downstream, depth 1, 2 or all, and **Isolate** to redraw only that chain. |
| **Model** | ERD with PK / BK / FK badges, crow's-foot relationships, group frames and an optional summary of lineage flow between tables. |
| **Grid** | All lineage rows: sortable and searchable. Click a row to trace it. |
| **Checks** | Problems found in the workbook when the HTML was built. |

Also: three field modes (All / Keys / Tables); filters by layer, group, system, transformation, role and table;
find with `/`; drag tables; zoom; minimap; and a detail panel for every column and table.
Exports: **SVG, PNG, CSV, DBML (model) and DBML (model + lineage)** for dbdiagram.io.

## Quick start

Requires **Python 3.8+** and `openpyxl`, which the launcher installs if it's missing.

**Windows:** double-click `Build_Lineage_Viewer.bat`. Pick a workbook from the list (this folder and `examples/`),
then press Enter to accept the HTML name, or type your own. You can also drag a workbook onto the `.bat`.

**Command line**
```bash
pip install -r requirements.txt

python lineage_build.py                                   # interactive: pick workbook(s), name the HTML
python lineage_build.py examples/Lineage_Template_Sample.xlsx      # -> examples/Lineage_Template_Sample_Viewer.html
python lineage_build.py a.xlsx b.xlsx -o All_Masters.html # several workbooks merged into one viewer
python lineage_build.py my.xlsx --fill                    # also writes my_filled.xlsx (see "Enrich")
python lineage_build.py my.xlsx --title "Customer Lineage" --json model.json
```
On macOS / Linux, use `./build_lineage_viewer.sh` the same way.

## The Excel template

Start from `examples/Lineage_Template_Sample.xlsx`; its `Read_Me` sheet explains every column.
**Only the `Lineage` sheet is required.** Everything else is optional detail.

| Sheet | Required? | Purpose |
|---|---|---|
| `Lineage` | **yes** | One row = one source column feeding one target column. |
| `Tables` | optional | Layer, group (ERD frame), system, description, header colour for a table. |
| `Columns` | optional | Key (`PK` / `BK`), data type, not-null, business name, description, PII, history (`SCD2`…). |
| `Relationships` | optional | Only for an ERD link that lineage can't show, or to change cardinality (default `n-1`). |
| `Lists` | optional | Dropdown values and colours: layers, transformation types, roles, systems. |

### Lineage sheet

| Column | Example | Notes |
|---|---|---|
| `target_table` | `silver.ent_customer` | Full SQL name: `database.table`. |
| `target_column` | `email` | |
| `source_table` | `bronze_crm.customer` | Leave blank for generated / constant values. |
| `source_column` | `email` | |
| `transform_type` | `Conditional` | `Direct`, `Standardise`, `Derive`, `Conditional`, `Lookup`, `Aggregate`, `Generated`, `Constant`, `To confirm`. Blank → `Direct`, or `Derive` if a rule is written. |
| `role` | `Primary` | `Primary`, `Fallback`, `Input`, `Join key`, `Filter`. Blank → `Primary`. |
| `priority` | `1` | Order of `Primary` / `Fallback` sources. |
| `rule` | `CRM email when present` | Free text; shown on hover and in the detail panel. |
| `note` | `open question for the business` | Free text. |

**A column with several sources** gets several rows, for example:

```
target                 source                               transform    role       priority
ent_customer.email     bronze_crm.customer.email            Conditional  Primary    1
ent_customer.email     bronze_ecom.customer.email           Conditional  Fallback   2
ent_customer.email     bronze_ecom.customer.customer_id     Lookup       Input
```

### What is filled in automatically
- **Tables and columns** named in `Lineage` are created; the other sheets only add detail.
- **Layer** comes from `Lists › Layers › table_pattern`, a regex such as `^silver\.`. A table that only ever appears as a source gets the first layer.
- **ERD relationships** come from lineage rows with role `Join key`, or transform `Lookup` + role `Primary` from a `PK` / `BK` column. These draw dashed in the ERD.
- **Defaults:** blank transform and blank role, as described in the table above.

### Enrich
`--fill`, or answering **y** in the interactive run, writes `<workbook>_filled.xlsx`. It's a copy with every auto-created table and column listed on the `Tables` / `Columns` sheets, highlighted, ready for you to add keys, types and descriptions.

### Dropdowns
Add new values directly under the existing ones on `Lists`, with no blank rows; the dropdowns grow automatically.
For a workbook made with an older template, run `python tools/upgrade_dropdowns.py old.xlsx`.

## Client logo
Put `logo.svg`, `logo.png` or `logo.jpg` in `logo/`. It's embedded in the HTML, so the shared file carries it.
Logo files are git-ignored.

## Sharing the result
The generated HTML is fully self-contained: data, logo and layout engine are all inside the one file, with nothing
loaded from the internet. It opens in Edge, Chrome or Firefox. Layout positions you drag are not saved; **Auto-arrange** restores the layout.

## Repository layout
```
lineage_build.py              builder: reads the workbook, validates, writes the HTML
lineage_viewer_template.html  viewer (HTML / CSS / JS); the builder injects data + ELK into it
Build_Lineage_Viewer.bat      Windows launcher
build_lineage_viewer.sh       macOS / Linux launcher
requirements.txt
examples/                     sample workbook (dummy data)
tools/make_sample_template.py regenerates the sample / a blank template
tools/upgrade_dropdowns.py    makes an old workbook's dropdowns grow with Lists
logo/                         put the client logo here (not committed)
vendor/                       ELK.js layout engine (EPL-2.0)
```

## Customising
- **Colours, layers, transformation types, roles:** edit the `Lists` sheet. No code change needed.
- **Arrowhead size:** `markerWidth` / `markerHeight` in `lineage_viewer_template.html`.
- **Title:** `--title "..."`.

## Third-party
[ELK.js](https://github.com/kieler/elkjs) 0.9.3, under the Eclipse Public License 2.0 (`vendor/LICENSE-ELK.md`).
