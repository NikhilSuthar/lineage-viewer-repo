"""Creates Lineage_Template_Sample.xlsx - the input template for lineage_build.py, filled with dummy data."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.comments import Comment

F = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F2937")
HDR_FONT = Font(name=F, bold=True, color="FFFFFF", size=10)
REQ_FILL = PatternFill("solid", fgColor="F36B1D")      # required columns: orange header
BODY = Font(name=F, size=10)
THIN = Side(style="thin", color="D1D5DB")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
INPUT_FILL = PatternFill("solid", fgColor="FFFDF5")
CHECK_FILL = PatternFill("solid", fgColor="F3F4F6")

wb = Workbook()

# ---------------------------------------------------------------- Lists
LAYERS = [("Source", "475569", 0, "", "Operational system / file as it exists outside CDP"),
          ("Stage", "7C8AA5", 1, "^stage_", "Landing / archive copy"),
          ("Bronze", "A86B2D", 2, "^bronze_", "Current state per source, upsert on PK"),
          ("Silver", "3B5BA9", 3, "^silver\\.", "Unified business model"),
          ("Gold", "B8892B", 4, "^gold\\.", "Consumption model - dims, facts, aggregates")]
XFORMS = [("Direct", "0F9D6B", "solid", "Moved as-is, one to one"),
          ("Standardise", "0E8FA8", "solid", "Trim, case, cast, format, null handling - same meaning"),
          ("Derive", "7A4FD8", "solid", "Expression or business rule on one or more inputs"),
          ("Conditional", "2F6FD6", "solid", "CASE / priority pick between sources"),
          ("Lookup", "E0702A", "solid", "Join or code lookup in another table"),
          ("Aggregate", "D2394E", "solid", "Group by, min / max / count / sum, roll-up"),
          ("Generated", "6B7A90", "solid", "Surrogate key, hash, SCD2 / audit column"),
          ("Constant", "A47A1F", "solid", "Fixed value"),
          ("To confirm", "E9A23B", "dashed", "Source not yet known")]
ROLES = [("Primary", "solid", "Main source of the value"),
         ("Fallback", "dashed", "Used when the higher-priority source is blank"),
         ("Input", "thin", "Read by the rule: a condition, part of an expression, or a column used to match / look up"),
         ("Join key", "dotted", "This column holds the key of the source table - becomes a relationship in the ERD"),
         ("Filter", "dotted", "Used only to select rows")]
SYSTEMS = [("CRM", "7A4FD8"), ("ERP", "2F6FD6"), ("E-commerce", "0E8FA8"), ("Reference", "A47A1F"), ("Lakehouse", "6B7A90")]
CARD = ["1-1", "1-n", "n-1", "n-n"]
HIST = ["SCD1", "SCD2", "Append", "None"]

ws = wb.active
ws.title = "Lists"


def header(ws, row, cols, required=()):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.font = HDR_FONT
        cell.fill = REQ_FILL if c in required else HDR_FILL
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.border = BOX
    ws.row_dimensions[row].height = 22


def block(ws, col, title, cols, rows):
    """Write a small list table starting at column `col`; returns (first_row, last_row)."""
    ws.cell(row=1, column=col, value=title).font = Font(name=F, bold=True, size=11)
    for i, c in enumerate(cols):
        cell = ws.cell(row=2, column=col + i, value=c)
        cell.font, cell.fill, cell.border = HDR_FONT, HDR_FILL, BOX
    for r, vals in enumerate(rows, 3):
        for i, v in enumerate(vals):
            cell = ws.cell(row=r, column=col + i, value=v)
            cell.font, cell.border = BODY, BOX
            if cols[i] == "color":
                cell.fill = PatternFill("solid", fgColor=v)
                cell.font = Font(name=F, size=10, color="FFFFFF", bold=True)
    return 3, 2 + len(rows)


ranges = {}
ranges["layer"] = block(ws, 1, "Layers", ["layer", "color", "order", "table_pattern", "meaning"], LAYERS)
ranges["xform"] = block(ws, 7, "Transform types", ["transform_type", "color", "line", "meaning"], XFORMS)
ranges["role"] = block(ws, 12, "Lineage roles", ["role", "line", "meaning"], ROLES)
ranges["system"] = block(ws, 16, "Systems", ["system", "color"], SYSTEMS)
ranges["card"] = block(ws, 19, "Cardinality", ["cardinality"], [(c,) for c in CARD])
ranges["hist"] = block(ws, 21, "History", ["history"], [(h,) for h in HIST])
ranges["yn"] = block(ws, 23, "Yes / No", ["yn"], [("Y",), ("N",)])
ranges["key"] = block(ws, 25, "Key", ["key"], [("PK",), ("BK",)])
for col, w in {"A": 11, "B": 10, "C": 8, "D": 9, "E": 46, "G": 14, "H": 10, "I": 8, "J": 50, "L": 11, "M": 8, "N": 46,
               "P": 15, "Q": 10, "S": 12, "U": 10, "W": 8, "Y": 8}.items():
    ws.column_dimensions[col].width = w
ws.cell(row=1, column=27, value="Edit these lists to change the dropdowns and the colours used by the viewer. Colours are hex RGB. Add new values directly under the last one (no blank rows). "
        "table_pattern (regex) gives a layer to tables not listed on the Tables sheet, e.g. ^silver\\. Tables that are only ever a source get the first layer.").font = Font(name=F, italic=True, size=9, color="6B7280")


from openpyxl.workbook.defined_name import DefinedName


def list_ref(key, col_letter):
    """Named range that grows with the list: every non-blank cell from row 3 down (no gaps)."""
    name = f"lst_{key}"
    ref = f"OFFSET(Lists!${col_letter}$3,0,0,MAX(1,COUNTA(Lists!${col_letter}$3:${col_letter}$1000)),1)"
    dn = DefinedName(name, attr_text=ref)
    try:
        wb.defined_names[name] = dn            # openpyxl >= 3.1
    except TypeError:
        wb.defined_names.append(dn)            # older openpyxl
    return f"={name}"


REF = {"layer": list_ref("layer", "A"), "xform": list_ref("xform", "G"), "role": list_ref("role", "L"),
       "system": list_ref("system", "P"), "card": list_ref("card", "S"), "hist": list_ref("hist", "U"),
       "yn": list_ref("yn", "W"), "key": list_ref("key", "Y")}

# ---------------------------------------------------------------- data
TABLES = [
    # table_name (full name as used in SQL), layer (blank = from table_pattern on Lists), group, system, description
    ("CRM.CUSTOMER", "Source", "Customer", "CRM", "Customer master in the CRM - one row per customer"),
    ("ECOM_CUSTOMER_FILE", "Source", "Customer", "E-commerce", "Daily customer export from the web shop (csv)"),
    ("REF.CITY_MAP", "Source", "Reference", "Reference", "City code list"),
    ("ERP.SALES_ORDER", "Source", "Sales", "ERP", "Order header"),
    ("ERP.ORDER_LINE", "Source", "Sales", "ERP", "Order line - one row per product on an order"),
    ("bronze_crm.customer", "", "Customer", "CRM", "Latest customer row per CUST_ID"),
    ("bronze_ecom.customer", "", "Customer", "E-commerce", "Latest web-shop customer row"),
    ("bronze_ref.city_map", "", "Reference", "Reference", "City code list"),
    ("bronze_erp.sales_order", "", "Sales", "ERP", "Latest order header per ORDER_NO"),
    ("bronze_erp.order_line", "", "Sales", "ERP", "Latest order line per ORDER_NO + LINE_NO"),
    ("silver.ref_city", "", "Reference", "Lakehouse", "Conformed city list"),
    ("silver.ent_customer", "", "Customer", "Lakehouse", "Golden customer record, SCD2 - one row per customer per version"),
    ("silver.txn_order", "", "Sales", "Lakehouse", "Order header"),
    ("silver.txn_order_line", "", "Sales", "Lakehouse", "Order line with net amount"),
    ("gold.dim_customer", "", "Customer", "Lakehouse", "Customer dimension for BI"),
    ("gold.fct_sales", "", "Sales", "Lakehouse", "Sales fact - one row per order line"),
    ("gold.agg_sales_monthly_customer", "", "Sales", "Lakehouse", "Monthly sales per customer"),
]

COLS = {
    # table: [(column, type, key, not_null, business_name, description, pii, history)]
    "CRM.CUSTOMER": [("CUST_ID", "varchar(12)", "PK", "Y", "Customer number", "", "N", ""),
                     ("FIRST_NAME", "varchar(60)", "", "", "First name", "", "Y", ""),
                     ("LAST_NAME", "varchar(60)", "", "", "Last name", "", "Y", ""),
                     ("EMAIL", "varchar(120)", "", "", "Email", "", "Y", ""),
                     ("PHONE", "varchar(20)", "", "", "Phone", "", "Y", ""),
                     ("DOB", "date", "", "", "Date of birth", "", "Y", ""),
                     ("CITY_CODE", "varchar(6)", "", "", "City code", "", "N", ""),
                     ("STATUS", "char(1)", "", "", "Status", "A = active, I = inactive", "N", "")],
    "ECOM_CUSTOMER_FILE": [("Customer Id", "varchar(12)", "PK", "Y", "Customer number", "", "N", ""),
                           ("Email Address", "varchar(120)", "", "", "Email", "", "Y", ""),
                           ("Mobile", "varchar(20)", "", "", "Mobile", "", "Y", "")],
    "REF.CITY_MAP": [("CITY_CODE", "varchar(6)", "PK", "Y", "City code", "", "N", ""),
                     ("CITY_NAME", "varchar(60)", "", "", "City", "", "N", ""),
                     ("REGION", "varchar(30)", "", "", "Region", "", "N", "")],
    "ERP.SALES_ORDER": [("ORDER_NO", "varchar(15)", "PK", "Y", "Order number", "", "N", ""),
                        ("CUST_ID", "varchar(12)", "", "Y", "Customer number", "", "N", ""),
                        ("ORDER_DT", "date", "", "Y", "Order date", "", "N", ""),
                        ("STATUS_CD", "char(2)", "", "", "Status code", "", "N", ""),
                        ("CHANNEL", "varchar(10)", "", "", "Channel", "WEB / STORE / APP", "N", "")],
    "ERP.ORDER_LINE": [("ORDER_NO", "varchar(15)", "PK", "Y", "Order number", "", "N", ""),
                       ("LINE_NO", "int", "PK", "Y", "Line number", "", "N", ""),
                       ("PRODUCT_CODE", "varchar(20)", "", "Y", "Product", "", "N", ""),
                       ("QTY", "int", "", "", "Quantity", "", "N", ""),
                       ("UNIT_PRICE", "decimal(12,2)", "", "", "Unit price", "", "N", ""),
                       ("DISCOUNT", "decimal(12,2)", "", "", "Discount", "", "N", "")],
    "silver.ref_city": [("city_code", "string", "PK", "Y", "City code", "", "N", "SCD1"),
                        ("city_name", "string", "", "Y", "City", "", "N", "SCD1"),
                        ("region", "string", "", "", "Region", "", "N", "SCD1")],
    "silver.ent_customer": [("customer_sk", "string", "PK", "Y", "Customer SK", "customer_id + valid_from", "N", ""),
                            ("customer_id", "string", "BK", "Y", "Customer ID", "Permanent customer identity", "N", ""),
                            ("customer_name", "string", "", "", "Customer name", "First + last name", "Y", "SCD2"),
                            ("email", "string", "", "", "Email", "CRM email, else web-shop email", "Y", "SCD2"),
                            ("phone", "string", "", "", "Phone", "", "Y", "SCD2"),
                            ("birth_date", "date", "", "", "Date of birth", "", "Y", "SCD2"),
                            ("city_code", "string", "", "", "City code", "Conformed via ref_city", "N", "SCD2"),
                            ("is_active", "boolean", "", "Y", "Active", "", "N", "SCD2"),
                            ("first_order_date", "date", "", "", "First order date", "Earliest order of the customer", "N", ""),
                            ("source_system", "string", "", "Y", "Source system", "", "N", ""),
                            ("valid_from", "timestamp", "", "Y", "Valid from", "", "N", ""),
                            ("valid_to", "timestamp", "", "Y", "Valid to", "", "N", ""),
                            ("is_current", "boolean", "", "Y", "Is current", "", "N", "")],
    "silver.txn_order": [("order_id", "string", "PK", "Y", "Order ID", "", "N", ""),
                         ("customer_id", "string", "", "Y", "Customer ID", "FK to ent_customer", "N", ""),
                         ("order_date", "date", "", "Y", "Order date", "", "N", ""),
                         ("order_status", "string", "", "", "Order status", "Decoded status", "N", ""),
                         ("channel", "string", "", "", "Channel", "", "N", "")],
    "silver.txn_order_line": [("order_id", "string", "PK", "Y", "Order ID", "", "N", ""),
                              ("line_no", "int", "PK", "Y", "Line number", "", "N", ""),
                              ("product_code", "string", "", "Y", "Product", "", "N", ""),
                              ("quantity", "int", "", "", "Quantity", "", "N", ""),
                              ("net_amount", "decimal(14,2)", "", "", "Net amount", "qty x price - discount", "N", "")],
    "gold.dim_customer": [("customer_key", "string", "PK", "Y", "Customer key", "", "N", ""),
                          ("customer_id", "string", "", "Y", "Customer ID", "", "N", ""),
                          ("customer_name", "string", "", "", "Customer name", "", "Y", ""),
                          ("city_name", "string", "", "", "City", "", "N", ""),
                          ("region", "string", "", "", "Region", "", "N", ""),
                          ("is_current", "boolean", "", "Y", "Is current", "", "N", "")],
    "gold.fct_sales": [("order_id", "string", "PK", "Y", "Order ID", "", "N", ""),
                       ("line_no", "int", "PK", "Y", "Line number", "", "N", ""),
                       ("customer_key", "string", "", "Y", "Customer key", "FK to dim_customer", "N", ""),
                       ("order_date", "date", "", "Y", "Order date", "", "N", ""),
                       ("product_code", "string", "", "", "Product", "", "N", ""),
                       ("net_amount", "decimal(14,2)", "", "", "Net amount", "", "N", "")],
    "gold.agg_sales_monthly_customer": [("customer_key", "string", "PK", "Y", "Customer key", "", "N", ""),
                                        ("month_start", "date", "PK", "Y", "Month", "", "N", ""),
                                        ("total_sales", "decimal(16,2)", "", "", "Total sales", "", "N", ""),
                                        ("order_count", "int", "", "", "Orders", "Number of distinct orders", "N", "")],
}

RELS = [  # OPTIONAL - only links Lineage cannot show, or to override a derived link's cardinality
    ("R1", "gold.agg_sales_monthly_customer", "customer_key", "gold.dim_customer", "customer_key", "n-1", "monthly sales of customer (aggregate is built from the fact, not looked up)"),
]

C, E_, R_, SO, OL = "bronze_crm.customer", "bronze_ecom.customer", "bronze_ref.city_map", "bronze_erp.sales_order", "bronze_erp.order_line"
LIN = [  # target_table, target_column, source_table, source_column, transform_type, role, priority, rule, note
    # Source -> Bronze (as-is ingestion)
    *[(C, c.lower(), "CRM.CUSTOMER", c, "Direct", "Primary", 1, "CDC replication, upsert on CUST_ID", "")
      for c in ["CUST_ID", "FIRST_NAME", "LAST_NAME", "EMAIL", "PHONE", "DOB", "CITY_CODE", "STATUS"]],
    (E_, "customer_id", "ECOM_CUSTOMER_FILE", "Customer Id", "Standardise", "Primary", 1, "Header renamed to snake_case", ""),
    (E_, "email", "ECOM_CUSTOMER_FILE", "Email Address", "Standardise", "Primary", 1, "lower(trim())", ""),
    (E_, "mobile", "ECOM_CUSTOMER_FILE", "Mobile", "Standardise", "Primary", 1, "digits only", ""),
    *[(R_, c.lower(), "REF.CITY_MAP", c, "Direct", "Primary", 1, "", "") for c in ["CITY_CODE", "CITY_NAME", "REGION"]],
    *[(SO, c.lower(), "ERP.SALES_ORDER", c, "Direct", "Primary", 1, "Upsert on ORDER_NO", "")
      for c in ["ORDER_NO", "CUST_ID", "ORDER_DT", "STATUS_CD", "CHANNEL"]],
    *[(OL, c.lower(), "ERP.ORDER_LINE", c, "Direct", "Primary", 1, "Upsert on ORDER_NO + LINE_NO", "")
      for c in ["ORDER_NO", "LINE_NO", "PRODUCT_CODE", "QTY", "UNIT_PRICE", "DISCOUNT"]],
    # Bronze -> Silver
    ("silver.ref_city", "city_code", R_, "city_code", "Standardise", "Primary", 1, "upper(trim(city_code))", ""),
    ("silver.ref_city", "city_name", R_, "city_name", "Standardise", "Primary", 1, "initcap(trim(city_name))", ""),
    ("silver.ref_city", "region", R_, "region", "Direct", "Primary", 1, "", ""),
    ("silver.ent_customer", "customer_id", C, "cust_id", "Standardise", "Primary", 1, "trim; permanent identity", ""),
    ("silver.ent_customer", "customer_sk", "silver.ent_customer", "customer_id", "Generated", "Input", "", "sha2(customer_id || valid_from)", ""),
    ("silver.ent_customer", "customer_sk", "silver.ent_customer", "valid_from", "Generated", "Input", "", "sha2(customer_id || valid_from)", ""),
    ("silver.ent_customer", "customer_name", C, "first_name", "Derive", "Primary", 1, "initcap(first_name || ' ' || last_name)", ""),
    ("silver.ent_customer", "customer_name", C, "last_name", "Derive", "Input", "", "initcap(first_name || ' ' || last_name)", ""),
    ("silver.ent_customer", "email", C, "email", "Conditional", "Primary", 1, "CRM email when present", ""),
    ("silver.ent_customer", "email", E_, "email", "Conditional", "Fallback", 2, "Web-shop email when the CRM email is blank", ""),
    ("silver.ent_customer", "email", E_, "customer_id", "Lookup", "Input", "", "bronze_ecom.customer.customer_id = cust_id", ""),
    ("silver.ent_customer", "phone", C, "phone", "Conditional", "Primary", 1, "", ""),
    ("silver.ent_customer", "phone", E_, "mobile", "Conditional", "Fallback", 2, "When the CRM phone is blank", ""),
    ("silver.ent_customer", "birth_date", C, "dob", "Direct", "Primary", 1, "", ""),
    ("silver.ent_customer", "city_code", C, "city_code", "Lookup", "Primary", 1, "Conformed via ref_city", ""),
    ("silver.ent_customer", "city_code", "silver.ref_city", "city_code", "Lookup", "Join key", "", "", ""),
    ("silver.ent_customer", "is_active", C, "status", "Derive", "Primary", 1, "status = 'A'", ""),
    ("silver.ent_customer", "first_order_date", SO, "order_dt", "Aggregate", "Primary", 1, "min(order_dt) per cust_id", ""),
    ("silver.ent_customer", "source_system", "", "", "Constant", "", "", "'CRM'", ""),
    ("silver.ent_customer", "valid_from", "", "", "Generated", "", "", "SCD2 - run timestamp when a tracked attribute changes", ""),
    ("silver.ent_customer", "valid_to", "", "", "Generated", "", "", "SCD2 - '9999-12-31' for the current row", ""),
    ("silver.ent_customer", "is_current", "", "", "Generated", "", "", "SCD2", ""),
    ("silver.txn_order", "order_id", SO, "order_no", "Standardise", "Primary", 1, "trim", ""),
    ("silver.txn_order", "customer_id", "silver.ent_customer", "customer_id", "Lookup", "Primary", 1, "Join on cust_id = customer_id", ""),
    ("silver.txn_order", "customer_id", SO, "cust_id", "Lookup", "Input", "", "", ""),
    ("silver.txn_order", "order_date", SO, "order_dt", "Direct", "Primary", 1, "", ""),
    ("silver.txn_order", "order_status", SO, "status_cd", "Derive", "Primary", 1, "NW -> New, SH -> Shipped, DL -> Delivered, CN -> Cancelled", ""),
    ("silver.txn_order", "channel", SO, "channel", "Standardise", "Primary", 1, "upper(trim(channel))", ""),
    ("silver.txn_order_line", "order_id", "silver.txn_order", "order_id", "Lookup", "Primary", 1, "Join on order_no", ""),
    ("silver.txn_order_line", "order_id", OL, "order_no", "Lookup", "Input", "", "", ""),
    ("silver.txn_order_line", "line_no", OL, "line_no", "Direct", "Primary", 1, "", ""),
    ("silver.txn_order_line", "product_code", OL, "product_code", "Standardise", "Primary", 1, "upper(trim(product_code))", ""),
    ("silver.txn_order_line", "quantity", OL, "qty", "Direct", "Primary", 1, "", ""),
    ("silver.txn_order_line", "net_amount", OL, "unit_price", "Derive", "Primary", 1, "qty * unit_price - coalesce(discount, 0)", ""),
    ("silver.txn_order_line", "net_amount", OL, "qty", "Derive", "Input", "", "", ""),
    ("silver.txn_order_line", "net_amount", OL, "discount", "Derive", "Input", "", "", ""),
    # Silver -> Gold
    ("gold.dim_customer", "customer_key", "silver.ent_customer", "customer_sk", "Direct", "Primary", 1, "", ""),
    ("gold.dim_customer", "customer_id", "silver.ent_customer", "customer_id", "Direct", "Primary", 1, "", ""),
    ("gold.dim_customer", "customer_name", "silver.ent_customer", "customer_name", "Direct", "Primary", 1, "", ""),
    ("gold.dim_customer", "city_name", "silver.ref_city", "city_name", "Lookup", "Primary", 1, "Join on city_code", ""),
    ("gold.dim_customer", "city_name", "silver.ent_customer", "city_code", "Lookup", "Input", "", "", ""),
    ("gold.dim_customer", "region", "silver.ref_city", "region", "Lookup", "Primary", 1, "Join on city_code", ""),
    ("gold.dim_customer", "is_current", "silver.ent_customer", "is_current", "Direct", "Primary", 1, "", ""),
    ("gold.fct_sales", "order_id", "silver.txn_order_line", "order_id", "Direct", "Primary", 1, "", ""),
    ("gold.fct_sales", "line_no", "silver.txn_order_line", "line_no", "Direct", "Primary", 1, "", ""),
    ("gold.fct_sales", "customer_key", "gold.dim_customer", "customer_key", "Lookup", "Primary", 1, "Customer version valid on order_date", ""),
    ("gold.fct_sales", "customer_key", "silver.txn_order", "customer_id", "Lookup", "Input", "", "", ""),
    ("gold.fct_sales", "order_date", "silver.txn_order", "order_date", "Lookup", "Primary", 1, "Join on order_id", ""),
    ("gold.fct_sales", "product_code", "silver.txn_order_line", "product_code", "Direct", "Primary", 1, "", ""),
    ("gold.fct_sales", "net_amount", "silver.txn_order_line", "net_amount", "Direct", "Primary", 1, "", ""),
    ("gold.agg_sales_monthly_customer", "customer_key", "gold.fct_sales", "customer_key", "Aggregate", "Primary", 1, "group by customer_key, month", ""),
    ("gold.agg_sales_monthly_customer", "month_start", "gold.fct_sales", "order_date", "Aggregate", "Primary", 1, "date_trunc('month', order_date)", ""),
    ("gold.agg_sales_monthly_customer", "total_sales", "gold.fct_sales", "net_amount", "Aggregate", "Primary", 1, "sum(net_amount)", ""),
    ("gold.agg_sales_monthly_customer", "order_count", "gold.fct_sales", "order_id", "Aggregate", "Primary", 1, "count(distinct order_id)", ""),
    ("gold.dim_customer", "region", "", "", "To confirm", "", "", "Business may prefer the sales region from the territory file", "Open question for the business"),
]


def sheet(name, cols, rows, widths, required, validations, note):
    ws = wb.create_sheet(name)
    ws.cell(row=1, column=1, value=note).font = Font(name=F, italic=True, size=9, color="6B7280")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
    header(ws, 2, cols, required)
    for r, vals in enumerate(rows, 3):
        for i, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=i, value=(v if v != "" else None))
            c.font, c.border = BODY, BOX
            c.fill = INPUT_FILL
            c.alignment = Alignment(vertical="top", wrap_text=cols[i - 1] in ("description", "rule", "note", "name"))
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=2, column=i).column_letter].width = w
    ws.freeze_panes = "A3"
    last = max(len(rows) + 2, 3) + 500           # validations reach well beyond the sample rows
    for col_name, ref in validations.items():
        idx = cols.index(col_name) + 1
        L = ws.cell(row=2, column=idx).column_letter
        dv = DataValidation(type="list", formula1=ref, allow_blank=True, showErrorMessage=True,
                            errorTitle="Not in list", error="Pick a value from the list (edit the Lists sheet to add one).")
        ws.add_data_validation(dv)
        dv.add(f"{L}3:{L}{last}")
    ws.auto_filter.ref = f"A2:{ws.cell(row=2, column=len(cols)).column_letter}{len(rows) + 2}"
    return ws, last


# Tables
ws_t, _ = sheet("Tables", ["table_name", "layer", "group", "system", "description", "header_color"],
                TABLES, [42, 10, 13, 14, 60, 12], {"table_name"},
                {"layer": REF["layer"], "system": REF["system"]},
                "OPTIONAL - tables used in Lineage are picked up automatically. Add a row only to describe a table: layer (blank = from table_pattern on Lists), group (frame in the ERD), system, description, header_color.")

# Columns
crow = [(t, *c) for t, cs in COLS.items() for c in cs if t.startswith(("silver.", "gold."))]
ws_c, lastc = sheet("Columns", ["table_name", "column_name", "data_type", "key", "not_null", "business_name", "description", "pii", "history"],
                    crow, [36, 22, 15, 6, 8, 22, 40, 5, 9], {"table_name", "column_name"},
                    {"key": REF["key"], "not_null": REF["yn"], "pii": REF["yn"], "history": REF["hist"]},
                    "OPTIONAL - columns used in Lineage are picked up automatically. Add a row only to describe a column: key (PK / BK), type, business name, PII, history. Here only Silver / Gold are described.")

# Relationships
ws_r, lastr = sheet("Relationships", ["rel_id", "from_table", "from_column", "to_table", "to_column", "cardinality", "name"],
                    RELS, [8, 36, 18, 36, 18, 11, 40], {"from_table", "from_column", "to_table", "to_column", "cardinality"},
                    {"cardinality": REF["card"]},
                    "OPTIONAL. Relationships come from Lineage (role Join key, or Lookup from a PK / BK). Add a row only for a link Lineage cannot show, or to change cardinality (default n-1). from = the many side.")

# Lineage
ws_l, lastl = sheet("Lineage", ["target_table", "target_column", "source_table", "source_column", "transform_type", "role", "priority", "rule", "note", "target_layer", "source_layer", "check"],
                    [tuple(r) + ("", "", "") for r in LIN], [36, 20, 36, 18, 13, 10, 8, 52, 24, 11, 11, 20],
                    {"target_table", "target_column"},
                    {"transform_type": REF["xform"], "role": REF["role"]},
                    "THE ONLY REQUIRED SHEET. One row = one source column feeding one target column; full table names (database.table). Blank transform = Direct (Derive if a rule is written); blank role = Primary. Grey columns are formulas.")
for r in range(3, lastl + 1):
    for col, ref in ((10, "A"), (11, "C")):
        c = ws_l.cell(row=r, column=col, value=f'=IF({ref}{r}="","",IFERROR(IF(INDEX(Tables!$B:$B,MATCH({ref}{r},Tables!$A:$A,0))="","(pattern)",INDEX(Tables!$B:$B,MATCH({ref}{r},Tables!$A:$A,0))),"(pattern)"))')
        c.font, c.fill, c.border = BODY, CHECK_FILL, BOX
    f = (f'=IF(A{r}="","",IF(B{r}="","Target column missing",IF(AND(C{r}<>"",D{r}=""),"Source column missing",'
         f'IF(AND(C{r}="",D{r}<>""),"Source table missing",IF(AND(F{r}="Fallback",G{r}=""),"Fallback needs priority","OK")))))')
    c = ws_l.cell(row=r, column=12, value=f)
    c.font, c.fill, c.border = BODY, CHECK_FILL, BOX

# conditional formatting on check columns
RED = PatternFill("solid", fgColor="FEE2E2")
GREEN = PatternFill("solid", fgColor="DCFCE7")
for ws, col, last in ((ws_l, "L", lastl),):
    rng = f"{col}3:{col}{last}"
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"OK"'], fill=GREEN, font=Font(name=F, color="166534")))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND({col}3<>"",{col}3<>"OK")'], fill=RED, font=Font(name=F, color="991B1B", bold=True)))

# ---------------------------------------------------------------- Read_Me
rm = wb.create_sheet("Read_Me", 0)
rm.column_dimensions["A"].width = 22
rm.column_dimensions["B"].width = 110
rows = [
    ("Lineage template", ""),
    ("Purpose", "Input for lineage_build.py, which turns this workbook into one interactive HTML (column-level lineage + ERD)."),
    ("Minimum to fill", "Only the Lineage sheet: target_table, target_column, source_table, source_column. Everything else is optional or defaulted."),
    ("Defaults", "transform_type blank = Direct (Derive if a rule is written).  role blank = Primary.  Tables / columns used in Lineage are created automatically. "
                 "A table's layer comes from table_pattern on Lists > Layers (e.g. ^silver\\.); a table that is only ever a source gets the first layer."),
    ("Add detail (optional)", "Tables - layer, group, system, description for a table.  Columns - key (PK / BK), type, business name, PII, history for a column.  "
                              "Run  python lineage_build.py <workbook> --fill  to get a copy with every auto-created table / column listed, ready to enrich."),
    ("Table names", "Always the full name as used in SQL: database.table (e.g. silver.ent_customer); for sources system.schema.table. The same text on every sheet."),
    ("Relationships (ERD)", "Read from Lineage: a row with role = Join key (this column holds the key of the source table), or transform = Lookup with role = Primary "
                            "from a PK / BK column. Use the Relationships sheet only for a link Lineage cannot show, or to change cardinality."),
    ("Several sources", "One Lineage row per source column, all with the same target_table + target_column."),
    ("Fallback", "role = Fallback with priority 2, 3 ... ; the main source is role = Primary, priority 1."),
    ("Rule inputs", "Columns read by the rule only (a condition, a match / lookup column) get role = Input; row filters get role = Filter. Thin / dotted lines."),
    ("Generated / constant", "Leave source_table and source_column blank, set transform_type = Generated or Constant and write the rule."),
    ("Unknown source", "transform_type = To confirm (dashed amber); put the open question in note."),
    ("Lists", "Dropdown values and colours. Add new values directly under the last one - the dropdowns grow automatically."),
    ("Logo", "Put the client logo in a folder named  logo  next to lineage_build.py, as logo.svg / logo.png / logo.jpg. It is embedded in the HTML."),
    ("Run", "Double-click Build_Lineage_Viewer.bat (pick the workbook, name the HTML), or:  python lineage_build.py <workbook.xlsx>"),
    ("Example", "silver.ent_customer.email: Primary = bronze_crm.customer.email (priority 1), "
                "Fallback = bronze_ecom.customer.email (priority 2), Input = bronze_ecom.customer.customer_id (match column)."),
]
for r, (a, b) in enumerate(rows, 1):
    ca, cb = rm.cell(row=r, column=1, value=a), rm.cell(row=r, column=2, value=b)
    ca.font = Font(name=F, bold=True, size=14 if r == 1 else 10, color="F36B1D" if r == 1 else "111827")
    cb.font = Font(name=F, size=10)
    cb.alignment = Alignment(wrap_text=True, vertical="top")
    ca.alignment = Alignment(vertical="top")
rm.sheet_view.showGridLines = False

# order: Read_Me, Tables, Columns, Relationships, Lineage, Lists
wb._sheets = [wb["Read_Me"], wb["Tables"], wb["Columns"], wb["Relationships"], wb["Lineage"], wb["Lists"]]
wb.active = 0
import sys
out = sys.argv[1] if len(sys.argv) > 1 else "Lineage_Template_Sample.xlsx"
wb.save(out)
print("saved", out, len(TABLES), "tables", len(crow), "columns", len(RELS), "rels", len(LIN), "lineage rows")
