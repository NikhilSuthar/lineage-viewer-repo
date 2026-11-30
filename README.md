<div align="center">

# 🔗 Lineage Viewer

### See where every column comes from, in one HTML page you can share with anyone.

You describe your data flow in **Excel**, double-click one file, and get a **beautiful, interactive lineage and data-model view**.<br>
No server, no install for viewers, no internet needed. Just one HTML file.

![Tracing a Gold column back to its source](docs/images/01_lineage_trace.png)

</div>

---

## ✨ What you get

| | |
|---|---|
| 🧭 **Column-level lineage** | Every arrow shows one column flowing into another, across Source → Bronze → Silver → Gold. |
| 🎨 **Colour tells the story** | Green = moved as-is, purple = derived, orange = lookup, red = aggregated, and more. |
| 🔍 **Click to trace** | Click any column to see everything upstream and downstream of it. **Isolate** shows just that chain. |
| 🗂️ **Data model (ERD)** | Tables, keys and relationships, grouped like dbdiagram.io. |
| 🌗 **Light and dark mode** | One click, top-right. |
| 📤 **Export** | PNG / SVG for slides, CSV for Excel, DBML for dbdiagram.io. |
| ✉️ **Share one file** | Email it, put it on Teams or SharePoint. It opens in any browser. |

---

## 🚀 How to use it, in 3 steps

### Step 1: Fill in the Excel

Open **`examples/Lineage_Template_Sample.xlsx`**, save a copy, and fill the **Lineage** sheet.
That's the only sheet you must fill. **One row = one column flowing into another.**

![The Lineage sheet](docs/images/07_excel_lineage_sheet.png)

| Column | What to write | Example |
|---|---|---|
| **target_table** | The table being loaded, with its database | `silver.ent_customer` |
| **target_column** | The column being loaded | `email` |
| **source_table** | Where the value comes from | `bronze_crm.customer` |
| **source_column** | The source column | `email` |
| transform_type | How it changes *(dropdown, optional)* | `Direct`, `Derive`, `Lookup`… |
| role | Main source or backup *(dropdown, optional)* | `Primary`, `Fallback`… |
| priority | Order when there are backups | `1`, `2` |
| rule | The logic, in plain words | `CRM email, else web-shop email` |
| note | Anything else, e.g. open questions | |

> 💡 **Tips**
> - A column with **two sources**? Add **two rows**.
> - A **generated** value (key, timestamp)? Leave the source blank and choose `Generated`.
> - **Don't know the source yet?** Choose `To confirm`. It shows as a dashed amber line.
> - The **Tables** and **Columns** sheets are optional. Use them only to add keys, data types, descriptions or groups.

### Step 2: Build the HTML

**On Windows**, double-click **`Build_Lineage_Viewer.bat`** and answer the questions:

```
Workbooks in C:\...\lineage-viewer:
   1. examples\Lineage_Template_Sample.xlsx
   2. workbooks\My_Customer_Lineage.xlsx
Pick a number, several (e.g. 1,3) or A for all: 2
Output HTML name [My_Customer_Lineage_Viewer.html]:          ← press Enter, or type a name
Also write a copy of the workbook ... to enrich? [y/N]:       ← press Enter

Tables 17 | columns 92 | relationships 5 | lineage rows 80
Checks: 0 errors, 0 warnings
Wrote My_Customer_Lineage_Viewer.html
```

- **Shortcut:** drag your Excel file onto `Build_Lineage_Viewer.bat`. It builds straight away.
- **Where to keep workbooks:** in the **`workbooks/`** folder. It's never pushed to git, so client data stays private.
- **Requirement:** Python 3.8 or later on the PC that builds. The first run installs the one library it needs.

### Step 3: Open and share

Double-click the HTML file. Done. ✅
To share it, **send only the HTML file**. Everything is inside it.

---

## 🖱️ Using the viewer

### Trace any column
Click a column. The panel on the right shows **where it comes from**, the rule, and **what it feeds**.
Use **Upstream / Downstream / Depth** at the top to widen or narrow the trace, and **Isolate** to hide everything else.

![Column detail](docs/images/02_column_detail.png)

### See the data model
The **Model** tab shows tables, keys (`PK`, `BK`, `FK`) and relationships, with crow's-foot lines and group frames.

![Model view](docs/images/03_model_erd.png)

### Big picture or full detail
Use **All / Keys / Tables** at the top:

- **All:** every field.
- **Keys:** only keys and linked fields.
- **Tables:** one box per table, with a number on each line showing how many columns flow between them.

![Tables view](docs/images/04_tables_view.png)

### Dark mode
Click **☾ / ☀** in the top bar. The viewer remembers your choice.

![Dark mode](docs/images/05_dark_mode.png)

### Export
| Export option | Use it for |
|---|---|
| **Diagram as SVG / PNG** | PowerPoint, Word, Confluence (always on a white background) |
| **DBML – model** | Paste into [dbdiagram.io](https://dbdiagram.io) |
| **DBML – model + lineage** | Same, plus every lineage link |
| **Lineage as CSV** | Excel |

<img src="docs/images/06_export_menu.png" width="420" alt="Export menu">

### Handy shortcuts
| Key | Does |
|---|---|
| `/` | Find a table or column |
| `Esc` | Clear the selection |
| `+` `-` `0` | Zoom in, out, fit |
| `L` | Re-arrange the layout |
| Mouse wheel / drag | Zoom / move around; drag a table by its header |

Other tabs:
- **Filters (☰):** filter by layer, group, system, transformation, role or table. **Reset filters** brings everything back.
- **Grid:** every lineage row as a searchable table.
- **Checks:** anything that looks wrong in your Excel.

---

## 🎨 Make it yours

| I want to… | Do this |
|---|---|
| Add my **client's logo** | Put `logo.png`, `logo.svg` or `logo.jpg` in the **`logo/`** folder, then rebuild. It's packed into the HTML. *(Logos are not pushed to git.)* |
| Change **colours** or add a **transformation type / layer / system** | Edit the **Lists** sheet in Excel. Add new values right under the last one, and the dropdowns pick them up. |
| Have **layers filled in automatically** | On **Lists › Layers**, set a `table_pattern`, e.g. `^silver\.`. Every table starting with `silver.` becomes Silver. |
| Change the **title** | `python lineage_build.py my.xlsx --title "Customer Lineage"` |
| **Combine** several workbooks | Pick several numbers in the menu, or `python lineage_build.py a.xlsx b.xlsx -o All.html` |
| Get a list of **every table and column** to describe | Answer **y** to the "enrich" question. You get a copy of your Excel with them all listed on the Tables / Columns sheets. |

---

## ❓ FAQ

<details>
<summary><b>Do the people I share it with need Python or anything installed?</b></summary>

No. They only need a browser (Edge, Chrome or Firefox). Python is needed only on the PC that **builds** the HTML.
</details>

<details>
<summary><b>Does the HTML need internet?</b></summary>

No. Data, styles, logo and the layout engine are all inside the file.
</details>

<details>
<summary><b>How do the relationship lines in the Model tab appear without me drawing them?</b></summary>

They're read from your Lineage rows: a row with role `Join key`, or a `Lookup` from a key column, becomes a relationship. For anything else, add a row to the optional **Relationships** sheet.
</details>

<details>
<summary><b>The dropdowns in my old Excel don't show new values.</b></summary>

Run `python tools/upgrade_dropdowns.py MyOld.xlsx`. It fixes the dropdowns and keeps your data.
</details>

<details>
<summary><b>I moved tables around and it's messy.</b></summary>

Click **⟲ Auto-arrange**, or press `L`.
</details>

---

## 📁 What's in this repository

```
Build_Lineage_Viewer.bat      ← double-click this (Windows)
build_lineage_viewer.sh         same for Mac / Linux
examples/                       sample Excel with dummy data, start here
workbooks/                      put your own Excel files here (not pushed to git)
logo/                           put your client logo here (not pushed to git)
lineage_build.py                the builder (Excel → HTML)
lineage_viewer_template.html    the look and behaviour of the viewer
tools/                          helper scripts (make a fresh template, fix old dropdowns)
docs/images/                    screenshots used in this README
vendor/                         ELK.js layout engine
```

<details>
<summary><b>Command-line reference</b></summary>

```bash
pip install -r requirements.txt
python lineage_build.py                                  # interactive: pick workbook(s), name the HTML
python lineage_build.py my.xlsx                          # -> my_Viewer.html next to the workbook
python lineage_build.py a.xlsx b.xlsx -o All.html        # merge several workbooks
python lineage_build.py my.xlsx --fill                   # also writes my_filled.xlsx to enrich
python lineage_build.py my.xlsx --title "Customer Lineage" --json model.json
python tools/make_sample_template.py new_template.xlsx   # regenerate the sample workbook
python tools/upgrade_dropdowns.py old.xlsx               # make old dropdowns grow with Lists
```
</details>

---

<sub>Diagram layout by <a href="https://github.com/kieler/elkjs">ELK.js</a> (Eclipse Public License 2.0, see <code>vendor/LICENSE-ELK.md</code>).</sub>
