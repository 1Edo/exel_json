
"""

GOAL
----
Create a **Toad Data Modeler (TDM) input Excel workbook** from a JSON file of DDL metadata.
The workbook matches your TDM import template exactly (sheet names, header order, and layout)
so it can be used as the input artifact for TDM.

WHAT THIS SCRIPT DOES
---------------------
1) Reads table/column definitions from JSON (DDL-like structure).
2) Produces an Excel file (output_TDM.xlsx) with these sheets:
   • Entities
   • Attributes
   • Relationships (empty with headers)
   • Schemas      (empty with headers)
   • Domains      (empty with headers)
   • DictTypes    (empty with headers)
   • Views        (empty with headers)
   • Information - Data Types (exact header set you specified; no rows)
   • Information About Model (stacked single-column: label/value/spacer)

STRICT LAYOUT RULES (your latest requirements)
----------------------------------------------
• Entities
  - Columns: Id | Caption | Name | Schema | Comments | Notes | Before Script | After Script
  - Rows:    Id = BLANK; Caption = table name; Name = table name; others BLANK.

• Attributes
  - Columns: Id | Table Schema | Table | Caption | Name | Domain |
             Data Type | Data Type Param 1 | Data Type Param 2 | Primary Key | Not Null | Comments | Notes
  - One row per JSON column (DDL entry):
    - Id = table name
    - Table Schema, Table, Domain, Comments, Notes = BLANK
    - Caption = Name = column name
    - Data Type mapping:
        "string"/"varchar"/"text"      → "Varchar(%p1)" with Param1=256
        "bigint"/"int8"                → "Bigint"
        "timestamp"/"timestamptz"      → "Timestamp"
        others (e.g., "double", "decimal(38,6)") → passed through
    - Primary Key / Not Null booleans computed from JSON lists "PK" and "NN"

• Information - Data Types
  - Exact header set you provided (no rows).

• Information About Model (last sheet)
  - Stacked, single-column blocks (no title row):
        A1: "Model Name" (bold, NOT green)
        A2: "Amazon Redshift 1.0"
        A3: (blank spacer)
        A4: "Model Type" (bold, green)
        A5: "Physical Data Model"
        A6: (blank spacer)
        A7: "Database" (bold, green)
        A8: "Amazon Redshift 1.0"
  - Column A widened for readability.

INPUT FORMAT (example)
----------------------
test_json.json:
[
  {
    "Table_name": "con_lims_sample",
    "PK": ["sample_uid"],
    "NN": ["sample_uid"],
    "DDL": [
      {"Name": "sample_uid", "Type": "string"},
      {"Name": "r_src_id",   "Type": "bigint"},
      {"Name": "ins_tmstmp", "Type": "timestamp"}
    ]
  },
  ...
]

USAGE
-----
$ pip install pandas openpyxl # IF NEEDED
$ python build_tdm_from_json.py
"""

import json
from typing import Optional, Tuple, List, Set, Dict


# -------------------------------------------------------------------
# Configuration
# -------------------------------------------------------------------
INPUT_JSON_PATH   = "test_json.json"   # Path to input JSON
OUTPUT_EXCEL_PATH = "output_TDM.xlsx"  # Path for generated Excel


# -------------------------------------------------------------------
# Type mapping (your rules for TDM-friendly data types)
# -------------------------------------------------------------------
def map_type(t: str) -> Tuple[str, Optional[int], Optional[int]]:
    t_lower = (t or "").strip().lower()
    if t_lower in ("string", "varchar", "text"):
        return ("Varchar(%p1)", 256, None)
    if t_lower in ("bigint", "int8"):
        return ("Bigint", None, None)
    if t_lower in ("timestamp", "timestamptz"):
        return ("Timestamp", None, None)
    # pass-through (e.g., "double", "decimal(38,6)")
    return (t, None, None)


# -------------------------------------------------------------------
# Build rows for TDM sheets from JSON
# -------------------------------------------------------------------
def build_entities_rows(data: List[dict]) -> List[List[str]]:

    rows, seen = [], set()
    for item in data:
        tname = (item.get("Table_name") or "").strip()
        if tname and tname not in seen:
            rows.append(["", tname, tname, "", "", "", "", ""])
            seen.add(tname)
    return rows


def build_attributes_rows(data: List[dict]) -> List[List[object]]:

    rows: List[List[object]] = []

    for table in data:
        tname = (table.get("Table_name") or "").strip()
        if not tname:
            continue

        # Fast lookups for flags
        pk_set: Set[str] = set((c or "").strip() for c in (table.get("PK") or []) if c)
        nn_set: Set[str] = set((c or "").strip() for c in (table.get("NN") or []) if c)

        # Emit a row for each DDL column
        for col in (table.get("DDL") or []):
            name = (col.get("Name") or "").strip()
            typ  = (col.get("Type") or "").strip()
            if not name:
                continue

            dtype, p1, p2 = map_type(typ)
            rows.append([
                "",     # Id  -> table name
                "",         # Table Schema
                tname,        # Table
                name,       # Caption
                name,       # Name
                "",         # Domain
                dtype,      # Data Type
                p1,         # Data Type Param 1
                p2,         # Data Type Param 2
                name in pk_set,  # Primary Key
                name in nn_set,  # Not Null
                "",         # Comments
                ""          # Notes
            ])
    return rows


# -------------------------------------------------------------------
# Excel builder
# -------------------------------------------------------------------
def build_excel_workbook(data: List[dict], excel_path: str) -> None:
    """
    Create the Excel workbook and write each sheet exactly as requested.
    """
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter

    # --- Prepare DataFrames for each sheet ------------------------------------
    entities_cols = ["Id", "Caption", "Name", "Schema", "Comments", "Notes", "Before Script", "After Script"]
    entities_df   = pd.DataFrame(build_entities_rows(data), columns=entities_cols)

    attributes_cols = [
        "Id","Table Schema","Table","Caption","Name","Domain",
        "Data Type","Data Type Param 1","Data Type Param 2",
        "Primary Key","Not Null","Comments","Notes"
    ]
    attributes_df = pd.DataFrame(build_attributes_rows(data), columns=attributes_cols)

    relationships_df = pd.DataFrame(columns=[
        "Id","Caption","Name","Identifying","Parent Entity","Attributes in Parent Entity",
        "Child Entity","Attributes in Child Entity","MandatoryChild","MandatoryParent","Notes"
    ])
    schemas_df = pd.DataFrame(columns=["Id","Caption","Name"])
    domains_df = pd.DataFrame(columns=["Id","Caption","Name","Data Type","Data Type Param 1","Data Type Param 2"])
    dicttypes_df = pd.DataFrame(columns=["Id","Caption","Name","Data Type","Data Type Param 1","Data Type Param 2"])
    views_df = pd.DataFrame(columns=[
        "Id","Caption","Name","Schema","Aliases","Attributes","From","Where",
        "Order","Group","Having","SQL","Comments","Notes","Before Script",
        "After Script","Generate SQL Only","Select In Views As Text"
    ])

    # EXACT header set you requested (no rows)
    info_dt_cols = [
        "Id","Caption","Name","Schema","Aliases","Attributes","From","Where",
        "Order","Group","Having","SQL","Comments","Notes",
        "Before Script","After Script","Generate SQL Only","Select In Views As Text"
    ]
    info_dt_df = pd.DataFrame(columns=info_dt_cols)

    # --- Styles ---------------------------------------------------------------
    green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")  # A1 on tabular sheets

    # --- Helper: add a tabular sheet (no title row) ---------------------------
    def add_tabular_sheet(wb: Workbook, sheet_name: str, df: pd.DataFrame, make_a1_green: bool):

        ws = wb.create_sheet(title=sheet_name)

        # 1) Headers in row 1 (bold)
        for c, col in enumerate(df.columns, start=1):
            cell = ws.cell(row=1, column=c, value=col)
            cell.font = Font(bold=True)

        # 2) A1 green (except last sheet)
        if make_a1_green and df.shape[1] > 0:
            ws["A1"].fill = green_fill

        # 3) Data from row 2
        for r_idx, row in enumerate(df.itertuples(index=False), start=2):
            for c_idx, value in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=value)

        # 4) Freeze below header (no filter anywhere)
        ws.freeze_panes = "A2"

        # 5) Set column widths for readability
        for idx, col in enumerate(df.columns, start=1):
            col_vals = [str(col)] + [("" if v is None else str(v)) for v in df.iloc[:, idx-1].tolist()]
            ws.column_dimensions[get_column_letter(idx)].width = min(max(10, max(len(v) for v in col_vals) + 2), 60)

    # --- Helper: add the final stacked sheet (no title) -----------------------
    def add_info_model_sheet(wb: Workbook, sheet_name: str):
 
        ws = wb.create_sheet(title=sheet_name)

        label_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        pairs = [
            ("Model Name", "Amazon Redshift 1.0"),
            ("Model Type", "Physical Data Model"),
            ("Database",   "Amazon Redshift 1.0"),
        ]

        row = 1
        for idx, (label, value) in enumerate(pairs):
            # Label (bold, left-aligned); color all except first
            c_label = ws.cell(row=row, column=1, value=label)
            c_label.font = Font(bold=True)
            c_label.alignment = Alignment(horizontal="left")
            if idx > 0:
                c_label.fill = label_fill

            # Value (normal)
            c_val = ws.cell(row=row+1, column=1, value=value)
            c_val.alignment = Alignment(horizontal="left")

            # Spacer row
            row += 3

        ws.column_dimensions["A"].width = 40
        ws.freeze_panes = "A2"

    # --- Build workbook in your sheet order -----------------------------------
    wb = Workbook()
    wb.remove(wb.active)  # drop the default empty sheet

    # A1 green for all tabular sheets except the last one
    add_tabular_sheet(wb, "Entities",                entities_df,   make_a1_green=True)
    add_tabular_sheet(wb, "Attributes",              attributes_df, make_a1_green=True)
    add_tabular_sheet(wb, "Relationships",           relationships_df, make_a1_green=True)
    add_tabular_sheet(wb, "Schemas",                 schemas_df, make_a1_green=True)
    add_tabular_sheet(wb, "Domains",                 domains_df, make_a1_green=True)
    add_tabular_sheet(wb, "DictTypes",               dicttypes_df, make_a1_green=True)
    add_tabular_sheet(wb, "Views",                   views_df, make_a1_green=True)
    add_tabular_sheet(wb, "Information - Data Types", info_dt_df, make_a1_green=True)

    # Final stacked sheet (A1 not green)
    add_info_model_sheet(wb, "Information About Model")

    # Save workbook
    wb.save(excel_path)


# -------------------------------------------------------------------
# Main execution
# -------------------------------------------------------------------
if __name__ == "__main__":
    # 1) Load JSON (array of table objects with Table_name, PK, NN, DDL)
    with open(INPUT_JSON_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    # 2) Build the TDM input workbook
    build_excel_workbook(data, OUTPUT_EXCEL_PATH)

    # 3) Done
    print(f"✅ Created: {OUTPUT_EXCEL_PATH}")
