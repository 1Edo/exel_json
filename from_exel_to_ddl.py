
#!/usr/bin/env python3
import json
import math
import argparse
from typing import Any, Dict, List

import pandas as pd


def is_blank(x: Any) -> bool:
    if x is None:
        return True
    if isinstance(x, float) and math.isnan(x):
        return True
    if isinstance(x, str) and x.strip() == "":
        return True
    return False


def to_bool(x: Any) -> bool:
    if isinstance(x, bool):
        return x
    if is_blank(x):
        return False

    if isinstance(x, (int, float)) and not (isinstance(x, float) and math.isnan(x)):
        return bool(int(x))

    if isinstance(x, str):
        v = x.strip().lower()
        return v in {"true", "t", "yes", "y", "1", "x", "pk"}

    return False


def _to_int_safe(x: Any) -> int:
    """
    Try to convert Excel numeric/text cell to an int safely.
    Raises ValueError if it can't be converted.
    """
    if is_blank(x):
        raise ValueError("blank")
    if isinstance(x, bool):
        raise ValueError("bool")
    # Excel often stores numeric params as floats (e.g., 38.0)
    return int(float(x))


def reverse_map_type(
    dtype: Any,
    p1: Any = None,
    p2: Any = None,
    varchar_as_string: bool = True,
    lowercase_other_types: bool = True
) -> str:
    """
    Reverse-map Excel types to JSON types.

    Rules:
      - Varchar(%p1)            -> string (default) OR varchar(n) if varchar_as_string=False
      - Nvarchar(%p1)           -> string   (NEW)
      - Char(%p1), Nchar(%p1)   -> string
      - Bigint                  -> bigint
      - Timestamp               -> timestamp
      - Decimal(%p1,%p2)        -> decimal(p,s)
      - Decimal(%p1)            -> decimal(p)
      - Number/Numeric(...)     -> decimal(...)
      - Anything else           -> passthrough (lowercased by default)
    """
    if is_blank(dtype):
        return "string"

    dt = str(dtype).strip()
    dt_low = dt.lower()

    # VARCHAR family
    if dt_low.startswith(("varchar", "varchar2")):
        if varchar_as_string:
            return "string"
        # rebuild varchar(n) using Param1 when template uses %p1
        if "%p1" in dt_low and not is_blank(p1):
            try:
                n = _to_int_safe(p1)
                return f"varchar({n})"
            except Exception:
                return "varchar"
        return "varchar"

    # NVARCHAR family -> string (your requirement)
    if dt_low.startswith(("nvarchar", "nvarchar2")):
        return "string"

    # CHAR/NCHAR family -> string (your earlier requirement)
    if dt_low.startswith(("char", "nchar")):
        return "string"

    # DECIMAL / NUMBER / NUMERIC family
    if dt_low.startswith(("decimal", "number", "numeric")):
        has_p1 = not is_blank(p1)
        has_p2 = not is_blank(p2)

        if has_p1 and has_p2:
            try:
                precision = _to_int_safe(p1)
                scale = _to_int_safe(p2)
                return f"decimal({precision},{scale})"
            except Exception:
                return "decimal"
        elif has_p1:
            try:
                precision = _to_int_safe(p1)
                return f"decimal({precision})"
            except Exception:
                return "decimal"
        else:
            return "decimal"

    # Direct mappings
    if dt_low == "bigint":
        return "bigint"

    if dt_low == "timestamp":
        return "timestamp"

    # Pass-through for everything else
    return dt_low if lowercase_other_types else dt


def excel_tdm_to_json(
    xlsx_path: str,
    entities_sheet: str = "Entities",
    attributes_sheet: str = "Attributes",
    varchar_as_string: bool = True,
    fail_if_no_attributes: bool = True
) -> List[Dict[str, Any]]:
    xl = pd.ExcelFile(xlsx_path, engine="openpyxl")

    if entities_sheet not in xl.sheet_names:
        raise ValueError(f"Missing sheet '{entities_sheet}'. Found sheets: {xl.sheet_names}")

    if attributes_sheet not in xl.sheet_names:
        raise ValueError(f"Missing sheet '{attributes_sheet}'. Found sheets: {xl.sheet_names}")

    ent = pd.read_excel(xlsx_path, sheet_name=entities_sheet, engine="openpyxl")
    attr = pd.read_excel(xlsx_path, sheet_name=attributes_sheet, engine="openpyxl")

    # 1) Build table order from Entities (Name preferred; Caption fallback)
    tables: List[str] = []
    for _, r in ent.iterrows():
        t = None
        if "Name" in ent.columns and not is_blank(r.get("Name")):
            t = str(r.get("Name")).strip()
        elif "Caption" in ent.columns and not is_blank(r.get("Caption")):
            t = str(r.get("Caption")).strip()

        if t and t not in tables:
            tables.append(t)

    if not tables:
        raise ValueError("No tables found in Entities sheet (Name/Caption empty).")

    # 2) Handle case where Attributes sheet is empty
    if attr.empty:
        if fail_if_no_attributes:
            raise ValueError(
                "Attributes sheet has 0 rows (only headers). "
                "Cannot reconstruct DDL/PK/NN. "
                "Populate Attributes or run with --allow-empty-attributes."
            )
        return [{"Table_name": t, "PK": [], "NN": [], "DDL": []} for t in tables]

    # Validate required columns exist in Attributes sheet
    required_cols = {"Table", "Name", "Data Type", "Primary Key", "Not Null"}
    missing = required_cols - set(attr.columns)
    if missing:
        raise ValueError(f"Attributes sheet missing required columns: {sorted(missing)}")

    # Remove rows where Table or Name is missing/blank
    attr = attr[~attr["Table"].apply(is_blank) & ~attr["Name"].apply(is_blank)].copy()

    # 3) Group attributes by table name
    grouped: Dict[str, List[pd.Series]] = {}
    for _, r in attr.iterrows():
        tname = str(r["Table"]).strip()
        grouped.setdefault(tname, []).append(r)

    # If Attributes contains tables not listed in Entities, append them at the end.
    for t in grouped.keys():
        if t not in tables:
            tables.append(t)

    # 4) Build JSON output table-by-table
    out: List[Dict[str, Any]] = []

    for tname in tables:
        rows = grouped.get(tname, [])

        ddl: List[Dict[str, str]] = []
        pk: List[str] = []
        nn: List[str] = []
        pk_set = set()

        for r in rows:
            col = str(r["Name"]).strip()

            dtype = reverse_map_type(
                r.get("Data Type"),
                r.get("Data Type Param 1"),
                r.get("Data Type Param 2"),
                varchar_as_string=varchar_as_string
            )

            ddl.append({"Name": col, "Type": dtype})

            if to_bool(r.get("Primary Key")):
                pk.append(col)
                pk_set.add(col)

            if to_bool(r.get("Not Null")):
                nn.append(col)

        # NN excludes PK columns, preserving order
        nn = [c for c in nn if c not in pk_set]

        out.append({
            "Table_name": tname,
            "PK": pk,
            "NN": nn,
            "DDL": ddl
        })

    return out


def main():
    parser = argparse.ArgumentParser(
        description="Convert a TDM Excel workbook (Entities/Attributes) into JSON DDL metadata."
    )
    parser.add_argument("-i", "--input", required=True, help="Path to input TDM Excel (.xlsx)")
    parser.add_argument("-o", "--output", required=True, help="Path to output JSON file")

    parser.add_argument("--varchar-as-string", action="store_true",
                        help="Map Varchar(%p1) back to 'string' (default).")
    parser.add_argument("--varchar-as-varchar", action="store_true",
                        help="Map Varchar(%p1) back to varchar(n) when Param1 exists.")

    parser.add_argument("--allow-empty-attributes", action="store_true",
                        help="If Attributes is empty, output tables with empty DDL instead of failing.")

    args = parser.parse_args()

    # Default: varchar -> string unless user asks for varchar(n)
    varchar_as_string = True
    if args.varchar_as_varchar:
        varchar_as_string = False
    if args.varchar_as_string:
        varchar_as_string = True

    data = excel_tdm_to_json(
        xlsx_path=args.input,
        varchar_as_string=varchar_as_string,
        fail_if_no_attributes=(not args.allow_empty_attributes)
    )

    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)

    print(f"✅ Wrote JSON: {args.output}")


if __name__ == "__main__":
    main()
