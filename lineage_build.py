#!/usr/bin/env python3
"""
lineage_build.py - turn a Lineage Template workbook into one interactive HTML viewer.

    python lineage_build.py                       # asks: pick workbook(s) from this folder, then the HTML name
    python lineage_build.py MyLineage.xlsx        # writes MyLineage_Viewer.html next to the workbook
    python lineage_build.py a.xlsx b.xlsx -o all.html   # several workbooks are merged into one viewer
    python lineage_build.py a.xlsx -o out.html --json model.json

Input  : workbook with sheets Tables, Columns, Relationships, Lineage, Lists (see Read_Me sheet).
         Sheets are found by name, columns by header text - order does not matter.
Output : a single offline HTML file (layout engine ELK.js is embedded; no internet needed).
         Validation findings are printed and shown in the viewer's "Checks" tab.

Nothing project-specific lives in this script: colours, layers, transform types and roles
all come from the workbook's Lists sheet.

Requires: Python 3.8+, openpyxl
"""
import argparse
import datetime as dt
import json
import os
import re
import sys
from collections import defaultdict, OrderedDict

try:
    import openpyxl
except ImportError:
    sys.exit("openpyxl is required:  pip install openpyxl")

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "lineage_viewer_template.html")
ELK_JS = os.path.join(HERE, "vendor", "elk.bundled.js")

SHEETS = {
    "tables": ("Tables", ["table_name"]),
    "columns": ("Columns", ["table_name", "column_name"]),
    "relationships": ("Relationships", ["from_table", "from_column", "to_table", "to_column"]),
    "lineage": ("Lineage", ["target_table", "target_column"]),
}
# Lists sheet: header text that starts each list block -> key in the model
LIST_KEYS = {"layer": "layers", "transform_type": "xforms", "role": "roles", "system": "systems"}

DEFAULT_LISTS = {   # used only if a workbook has no Lists sheet
    "layers": [{"name": "Source", "color": "#64748B", "order": 0}, {"name": "Bronze", "color": "#B7791F", "order": 2},
               {"name": "Silver", "color": "#2563EB", "order": 3}, {"name": "Gold", "color": "#CA8A04", "order": 4}],
    "xforms": [{"name": "Direct", "color": "#16A34A", "line": "solid", "meaning": ""}],
    "roles": [{"name": "Primary", "line": "solid", "meaning": ""}],
    "systems": [],
}


def s(v):
    if v is None:
        return ""
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def k(v):
    """Join key: case-insensitive, trimmed."""
    return s(v).lower()


def find_sheet(wb, name):
    for ws in wb.worksheets:
        if ws.title.strip().lower() == name.lower():
            return ws
    return None


def read_rows(ws, required):
    """Find the header row (first row containing all required headers) and return list of dict rows."""
    rows = list(ws.iter_rows(values_only=True))
    for i, r in enumerate(rows[:15]):
        hdr = [k(c) for c in r]
        if all(x in hdr for x in required):
            out = []
            for j, rr in enumerate(rows[i + 1:], start=i + 2):
                d = {hdr[c]: s(rr[c]) for c in range(min(len(hdr), len(rr))) if hdr[c]}
                d["_row"] = j
                if any(v for kk, v in d.items() if kk not in ("_row", "check")):
                    out.append(d)
            return out
    return None


def read_lists(ws):
    if ws is None:
        return DEFAULT_LISTS
    grid = [[s(c) for c in r] for r in ws.iter_rows(values_only=True)]
    out = {}
    for ri, row in enumerate(grid[:10]):
        for ci, val in enumerate(row):
            key = LIST_KEYS.get(val.lower())
            if not key or key in out:
                continue
            # header block = contiguous non-empty header cells to the right
            hdr = []
            cj = ci
            while cj < len(row) and row[cj]:
                hdr.append(row[cj].lower())
                cj += 1
            items = []
            for rr in grid[ri + 1:]:
                if ci >= len(rr) or not rr[ci]:
                    break
                d = {h: (rr[ci + n] if ci + n < len(rr) else "") for n, h in enumerate(hdr)}
                item = {"name": d.get(val.lower(), "")}
                for h in hdr[1:]:
                    item[h] = d[h]
                if "color" in item and item["color"] and not item["color"].startswith("#"):
                    item["color"] = "#" + item["color"]
                if "order" in item:
                    try:
                        item["order"] = int(float(item["order"]))
                    except ValueError:
                        item["order"] = len(items)
                items.append(item)
            out[key] = items
    for key, val in DEFAULT_LISTS.items():
        out.setdefault(key, val)
    return out


class Issues:
    def __init__(self):
        self.items = []

    def add(self, level, sheet, row, msg, wbname=""):
        self.items.append({"level": level, "sheet": sheet, "row": row, "msg": msg, "book": wbname})


def load(paths, issues):
    tables, columns, rels, lineage = OrderedDict(), OrderedDict(), [], []
    lists = None
    for p in paths:
        book = os.path.basename(p)
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        lst = read_lists(find_sheet(wb, "Lists"))
        if lists is None:
            lists = lst
        else:   # merge lists by name
            for key, items in lst.items():
                names = {i["name"].lower() for i in lists[key]}
                lists[key] += [i for i in items if i["name"].lower() not in names]
        data = {}
        for key, (sheet, req) in SHEETS.items():
            ws = find_sheet(wb, sheet)
            if ws is None:            # only Lineage is required
                if key == "lineage":
                    issues.add("error", sheet, "", f"Sheet '{sheet}' not found", book)
                data[key] = []
                continue
            rows = read_rows(ws, req)
            if rows is None:
                issues.add("error", sheet, "", f"Header row with {', '.join(req)} not found", book)
                rows = []
            data[key] = rows

        for r in data["tables"]:
            tk = k(r.get("table_name"))
            if not tk:
                continue
            if tk in tables:
                issues.add("warn", "Tables", r["_row"], f"Duplicate table '{r['table_name']}' - first one kept", book)
                continue
            name = r["table_name"]
            db = r.get("database", "") or (name.rsplit(".", 1)[0] if "." in name else "")
            tables[tk] = {"id": tk, "name": name, "layer": r.get("layer", ""), "database": db,
                          "group": r.get("group", ""), "system": r.get("system", ""), "description": r.get("description", ""),
                          "color": ("#" + r["header_color"].lstrip("#")) if r.get("header_color") else "", "columns": []}
        for r in data["columns"]:
            tk, ck = k(r.get("table_name")), k(r.get("column_name"))
            if not tk or not ck:
                continue
            key = (tk, ck)
            if key in columns:
                issues.add("warn", "Columns", r["_row"], f"Duplicate column {r['table_name']}.{r['column_name']}", book)
                continue
            keyv = (r.get("key") or r.get("pk") or "").upper()
            columns[key] = {"table": tk, "id": ck, "name": r["column_name"], "type": r.get("data_type", ""),
                            "pk": keyv in ("PK", "Y", "YES"), "bk": keyv == "BK", "nn": r.get("not_null", "").upper().startswith("Y"),
                            "bn": r.get("business_name", ""), "desc": r.get("description", ""),
                            "pii": r.get("pii", "").upper().startswith("Y"), "hist": r.get("history", ""), "implicit": False,
                            "_tname": r["table_name"]}
        for r in data["relationships"]:
            rels.append({"id": r.get("rel_id") or f"R{len(rels) + 1}", "ft": k(r["from_table"]), "fc": k(r["from_column"]),
                         "tt": k(r["to_table"]), "tc": k(r["to_column"]), "card": r.get("cardinality", "n-1") or "n-1",
                         "name": r.get("name", ""), "_row": r["_row"], "book": book})
        for r in data["lineage"]:
            lineage.append({"tt": k(r["target_table"]), "tc": k(r["target_column"]), "st": k(r.get("source_table")),
                            "sc": k(r.get("source_column")), "xf": r.get("transform_type", ""), "role": r.get("role", ""),
                            "prio": r.get("priority", ""), "rule": r.get("rule", ""), "note": r.get("note", ""),
                            "_row": r["_row"], "book": book,
                            "_names": {k(r["target_table"]): r["target_table"], k(r.get("source_table")): r.get("source_table", ""),
                                       (k(r["target_table"]), k(r["target_column"])): r["target_column"],
                                       (k(r.get("source_table")), k(r.get("source_column"))): r.get("source_column", "")}})
    return tables, columns, rels, lineage, lists or DEFAULT_LISTS


def layer_for(name, lists, is_target):
    """Layer of a table that is not on the Tables sheet: first Lists layer whose table_pattern
    (regex, case-insensitive) matches the name; otherwise the first layer for pure sources."""
    for l in lists["layers"]:
        pat = str(l.get("table_pattern") or "").strip()
        if pat:
            try:
                if re.search(pat, name, re.I):
                    return l["name"]
            except re.error:
                pass
    if not is_target and lists["layers"]:
        return min(lists["layers"], key=lambda x: x.get("order", 0))["name"]
    return ""


def validate(tables, columns, rels, lineage, lists, issues):
    layer_names = {i["name"].lower() for i in lists["layers"]}
    xf_names = {i["name"].lower(): i["name"] for i in lists["xforms"]}
    role_names = {i["name"].lower(): i["name"] for i in lists["roles"]}
    targets = {r["tt"] for r in lineage}

    for t in tables.values():
        if not t["layer"]:
            t["layer"] = layer_for(t["name"], lists, t["id"] in targets)
        if t["layer"] and t["layer"].lower() not in layer_names:
            issues.add("warn", "Tables", "", f"{t['name']}: layer '{t['layer']}' not in Lists")

    auto_t, auto_c = [], []

    def ensure_col(tk, ck, tname="", cname=""):
        """Tables / columns named in Lineage or Relationships but not described are created automatically."""
        if tk not in tables:
            name = tname or tk
            db = name.rsplit(".", 1)[0] if "." in name else ""
            tables[tk] = {"id": tk, "name": name, "layer": layer_for(name, lists, tk in targets), "database": db,
                          "group": "", "system": "", "description": "", "color": "", "columns": [], "auto": True}
            auto_t.append(tk)
        if (tk, ck) not in columns:
            columns[(tk, ck)] = {"table": tk, "id": ck, "name": cname or ck, "type": "", "pk": False, "bk": False, "nn": False,
                                 "bn": "", "desc": "", "pii": False, "hist": "", "implicit": True, "_tname": tables[tk]["name"]}
            auto_c.append((tk, ck))

    for r in rels:
        ensure_col(r["ft"], r["fc"])
        ensure_col(r["tt"], r["tc"])

    seen = set()
    by_target = defaultdict(list)
    for r in lineage:
        nm = r.pop("_names", {})
        ensure_col(r["tt"], r["tc"], nm.get(r["tt"], ""), nm.get((r["tt"], r["tc"]), ""))
        if r["st"] or r["sc"]:
            if not (r["st"] and r["sc"]):
                issues.add("error", "Lineage", r["_row"], "source_table and source_column must both be filled (or both blank)")
                r["st"] = r["sc"] = ""
            else:
                ensure_col(r["st"], r["sc"], nm.get(r["st"], ""), nm.get((r["st"], r["sc"]), ""))
        if r["xf"]:
            if r["xf"].lower() in xf_names:
                r["xf"] = xf_names[r["xf"].lower()]
            else:
                issues.add("warn", "Lineage", r["_row"], f"transform_type '{r['xf']}' not in Lists")
        else:   # default: no rule -> moved as-is, with a rule -> derived
            r["xf"] = xf_names.get("derive" if r["rule"] else "direct", "Derive" if r["rule"] else "Direct")
        if r["role"]:
            if r["role"].lower() in role_names:
                r["role"] = role_names[r["role"].lower()]
            else:
                issues.add("warn", "Lineage", r["_row"], f"role '{r['role']}' not in Lists")
        elif r["st"]:
            r["role"] = "Primary"
        if r["role"] == "Fallback" and not r["prio"]:
            issues.add("warn", "Lineage", r["_row"], "Fallback without priority")
        key = (r["tt"], r["tc"], r["st"], r["sc"], r["role"])
        if key in seen:
            issues.add("warn", "Lineage", r["_row"], "Duplicate lineage row")
        seen.add(key)
        by_target[(r["tt"], r["tc"])].append(r)

    if auto_t or auto_c:
        issues.add("info", "Tables / Columns", "", f"{len(auto_t)} table(s) and {len(auto_c)} column(s) taken from Lineage "
                   f"(not described on the Tables / Columns sheets) - run with --fill to add them to a copy of the workbook")
    for tk in auto_t:
        if not tables[tk]["layer"]:
            issues.add("warn", "Tables", "", f"{tables[tk]['name']}: layer unknown - add it to Tables, or a table_pattern on Lists > Layers")
    # columns of a mapped table (one that is a target somewhere) that have no lineage row
    for (tk, ck), c in columns.items():
        if tk in targets and (tk, ck) not in by_target and not c["implicit"]:
            issues.add("info", "Columns", "", f"{tables[tk]['name']}.{c['name']} has no lineage row")

    # cycles at column level
    graph = defaultdict(set)
    for r in lineage:
        if r["st"] and r["sc"] and (r["st"], r["sc"]) != (r["tt"], r["tc"]):
            graph[(r["st"], r["sc"])].add((r["tt"], r["tc"]))
    WHITE, GREY, BLACK = 0, 1, 2
    color = defaultdict(int)
    sys.setrecursionlimit(10000)

    def dfs(n, path):
        color[n] = GREY
        for m in graph[n]:
            if color[m] == GREY:
                cyc = path[path.index(m):] + [m] if m in path else [n, m]
                issues.add("error", "Lineage", "", "Cycle: " + " -> ".join(f"{a}.{b}" for a, b in cyc))
            elif color[m] == WHITE:
                dfs(m, path + [m])
        color[n] = BLACK
    for n in list(graph):
        if color[n] == WHITE:
            dfs(n, [n])


def derive_relationships(tables, columns, rels, lineage, lists, issues):
    """ERD relationships read from Lineage (the Relationships sheet is optional):
       - role 'Join key'        : the target column holds the key of the source table
       - Lookup + role Primary  : the target column takes its value from a PK / BK of the source table
    Rows on the Relationships sheet win (same from / to columns)."""
    have = {(r["ft"], r["fc"], r["tt"], r["tc"]) for r in rels}
    n = 0
    for r in lineage:
        if not r["st"] or r["st"] == r["tt"]:
            continue
        src = columns.get((r["st"], r["sc"]))
        if not src:
            continue
        role, xf = r["role"].lower(), r["xf"].lower()
        keyed = src["pk"] or src["bk"]
        if not (role == "join key" and (keyed or src["implicit"])) and not (xf == "lookup" and role == "primary" and keyed):
            continue
        key = (r["tt"], r["tc"], r["st"], r["sc"])
        if key in have:
            continue
        have.add(key)
        rels.append({"id": f"D{n + 1}", "ft": r["tt"], "fc": r["tc"], "tt": r["st"], "tc": r["sc"], "card": "n-1",
                     "name": "derived from lineage" + (f" - {r['rule']}" if r["rule"] else ""), "derived": True, "book": r["book"]})
        n += 1
    if n:
        issues.add("info", "Relationships", "", f"{n} relationship(s) derived from Lineage (role Join key, or Lookup from a PK / BK) - dashed in the ERD")


def fill_workbook(src, out, tables, columns):
    """Copy of the workbook with the auto-created tables / columns appended to the Tables / Columns
    sheets (highlighted), ready to be enriched with layer, keys, types and descriptions."""
    from openpyxl.styles import PatternFill, Font
    wb = openpyxl.load_workbook(src)
    fill = PatternFill("solid", fgColor="E0F2FE")
    added = {}
    FULL = {"Tables": ["table_name", "layer", "group", "system", "description", "header_color"],
            "Columns": ["table_name", "column_name", "data_type", "key", "not_null", "business_name", "description", "pii", "history"]}
    auto_cols = sorted((c for c in columns.values() if c["implicit"]), key=lambda c: (c["table"], c["id"]))
    for sheet, req, rows in (("Tables", ["table_name"], sorted((t for t in tables.values() if t.get("auto")), key=lambda t: t["name"].lower())),
                             ("Columns", ["table_name", "column_name"], auto_cols)):
        ws = find_sheet(wb, sheet)
        if ws is None:
            from openpyxl.styles import PatternFill as PF
            pos = (wb.sheetnames.index("Tables") + 1) if sheet == "Columns" and "Tables" in wb.sheetnames else min(1, len(wb.sheetnames))
            ws = wb.create_sheet(sheet, index=pos)
            ws.append(FULL[sheet])
            for c in ws[1]:
                c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
                c.fill = PF("solid", fgColor="1F2937")
            for i, w in enumerate([36, 22, 15, 8, 40, 12, 40, 6, 9][:len(FULL[sheet])], 1):
                ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
            ws.freeze_panes = "A2"
            hdr_row = 1
        else:
            hdr_row = next(i for i, r in enumerate(ws.iter_rows(values_only=True), 1) if all(x in [k(c) for c in r] for x in req))
        hdr = [k(c.value) for c in ws[hdr_row]]
        last = hdr_row
        for i in range(hdr_row + 1, ws.max_row + 1):
            if ws.cell(row=i, column=hdr.index(req[0]) + 1).value not in (None, ""):
                last = i
        for item in rows:
            last += 1
            vals = ({"table_name": item["name"], "layer": item["layer"], "group": item["group"]} if sheet == "Tables"
                    else {"table_name": item["_tname"], "column_name": item["name"]})
            for key, v in vals.items():
                if key in hdr and v:
                    c = ws.cell(row=last, column=hdr.index(key) + 1, value=v)
                    c.fill = fill
                    c.font = Font(name="Arial", size=10)
        added[sheet] = len(rows)
    wb.save(out)
    return added


FILL_TO = None
LOGO_NAMES = ("logo.svg", "logo.png", "logo.jpg", "logo.jpeg", "logo.webp", "logo.gif")
MIME = {".svg": "image/svg+xml", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp", ".gif": "image/gif"}


def find_logo(paths):
    """logo/logo.<svg|png|jpg|...> next to this script, else next to the first workbook. Embedded as a data URI
    so the HTML stays a single self-contained file."""
    import base64
    for folder in (os.path.join(HERE, "logo"), os.path.join(os.path.dirname(os.path.abspath(paths[0])), "logo")):
        for n in LOGO_NAMES:
            f = os.path.join(folder, n)
            if os.path.exists(f):
                with open(f, "rb") as fh:
                    data = fh.read()
                if len(data) > 2_000_000:
                    print(f"  ! {f} is larger than 2 MB - logo skipped (use a smaller image)")
                    return ""
                print(f"Logo: {f}")
                return f"data:{MIME[os.path.splitext(n)[1]]};base64," + base64.b64encode(data).decode()
    return ""


def build(paths, title):
    issues = Issues()
    tables, columns, rels, lineage, lists = load(paths, issues)
    validate(tables, columns, rels, lineage, lists, issues)
    derive_relationships(tables, columns, rels, lineage, lists, issues)
    if FILL_TO:
        added = fill_workbook(paths[0], FILL_TO, tables, columns)
        print(f"Filled copy written: {FILL_TO}  (added {added.get('Tables', 0)} tables, {added.get('Columns', 0)} columns - highlighted blue)")
    for (tk, ck), c in columns.items():
        if tk in tables:
            tables[tk]["columns"].append({x: c[x] for x in ("id", "name", "type", "pk", "bk", "nn", "bn", "desc", "pii", "hist", "implicit")})
    for r in rels + lineage:
        r.pop("_row", None)
    for t in tables.values():
        t.pop("auto", None)
    # keep row numbers for the grid
    return {
        "title": title,
        "generated": dt.datetime.now().strftime("%d %b %Y %H:%M"),
        "sources": [os.path.basename(p) for p in paths],
        "logo": find_logo(paths),
        "lists": lists,
        "tables": list(tables.values()),
        "relationships": rels,
        "lineage": lineage,
        "issues": issues.items,
    }


def default_out(workbooks):
    first = os.path.abspath(workbooks[0])
    stem = os.path.splitext(os.path.basename(first))[0]
    if len(workbooks) > 1:
        stem += "_and_more"
    return os.path.join(os.path.dirname(first), stem + "_Viewer.html")


def choose(folder, out):
    """Interactive: list the workbooks in the folder, let the user pick, then ask for the HTML name."""
    files = []                     # the folder itself and one level of sub-folders (e.g. examples/, workbooks/)
    for root, dirs, names in os.walk(folder):
        dirs[:] = [d for d in dirs if not d.startswith((".", "_")) and d not in ("vendor", "logo", "tools")]
        rel = os.path.relpath(root, folder)
        if rel != "." and rel.count(os.sep) >= 1:
            dirs[:] = []
        files += [os.path.normpath(os.path.join(rel, n)) for n in names if n.lower().endswith((".xlsx", ".xlsm")) and not n.startswith("~$")]
    files.sort(key=lambda f: (os.sep in f, f.lower()))
    if not files:
        sys.exit(f"No .xlsx workbooks found in {folder}")
    if len(files) == 1:
        picked = files
        print(f"Workbook: {files[0]}")
    else:
        print(f"Workbooks in {folder}:")
        for i, f in enumerate(files, 1):
            print(f"  {i:>2}. {f}")
        while True:
            ans = input("Pick a number, several (e.g. 1,3) or A for all: ").strip().lower()
            try:
                picked = files if ans in ("a", "all") else [files[int(x) - 1] for x in ans.replace(" ", "").split(",") if x]
                if picked:
                    break
            except (ValueError, IndexError):
                pass
            print("  Not a valid choice - try again.")
    paths = [os.path.join(folder, f) for f in picked]
    if not out:
        dflt = os.path.basename(default_out(paths))
        ans = input(f"Output HTML name [{dflt}]: ").strip().strip('"')
        name = ans or dflt
        if not name.lower().endswith(".html"):
            name += ".html"
        out = name if os.path.isabs(name) else os.path.join(folder, name)
    return paths, out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("workbooks", nargs="*", help="workbook(s); leave out to choose from the folder")
    ap.add_argument("-o", "--out", help="output HTML (default: <first workbook>_Viewer.html)")
    ap.add_argument("--folder", default=os.getcwd(), help="folder to list when choosing interactively")
    ap.add_argument("--title", default="Data Lineage & Model Viewer")
    ap.add_argument("--json", help="also write the model as JSON")
    ap.add_argument("--fill", nargs="?", const=True, help="also write a copy of the (first) workbook with the tables / columns "
                    "taken from Lineage added to the Tables / Columns sheets (default name: <workbook>_filled.xlsx)")
    a = ap.parse_args()

    for f in (TEMPLATE, ELK_JS):
        if not os.path.exists(f):
            sys.exit(f"Missing {f} - keep it next to this script.")
    if not a.workbooks:
        a.workbooks, a.out = choose(a.folder, a.out)
        if not a.fill and input("Also write a copy of the workbook with the tables / columns found in Lineage listed, to enrich? [y/N]: ").strip().lower() in ("y", "yes"):
            a.fill = True
    for f in a.workbooks:
        if not os.path.exists(f):
            sys.exit(f"Workbook not found: {f}")
    if not a.out:
        a.out = default_out(a.workbooks)
    global FILL_TO
    if a.fill:
        FILL_TO = a.fill if isinstance(a.fill, str) else os.path.splitext(a.workbooks[0])[0] + "_filled.xlsx"
    model = build(a.workbooks, a.title)
    with open(TEMPLATE, encoding="utf-8") as fh:
        html = fh.read()
    with open(ELK_JS, encoding="utf-8") as fh:
        elk = fh.read()
    payload = json.dumps(model, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    html = (html.replace("/*__ELK__*/", elk.replace("</script", "<\\/script"))
                .replace("/*__MODEL__*/null", payload)
                .replace("__TITLE__", a.title))
    with open(a.out, "w", encoding="utf-8") as fh:
        fh.write(html)
    if a.json:
        with open(a.json, "w", encoding="utf-8") as fh:
            json.dump(model, fh, indent=1, ensure_ascii=False)

    lv = defaultdict(int)
    for i in model["issues"]:
        lv[i["level"]] += 1
    print(f"Tables {len(model['tables'])} | columns {sum(len(t['columns']) for t in model['tables'])} | "
          f"relationships {len(model['relationships'])} | lineage rows {len(model['lineage'])}")
    print(f"Checks: {lv['error']} errors, {lv['warn']} warnings, {lv['info']} info")
    for i in model["issues"]:
        if i["level"] != "info":
            print(f"  [{i['level']}] {i['sheet']} row {i['row']}: {i['msg']}")
    print(f"Wrote {a.out}")


if __name__ == "__main__":
    main()
