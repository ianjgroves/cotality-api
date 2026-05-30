"""
CoreLogic / MSB Commercial (ExpressLync) - Step 1 Template Builder (Merged)

What this does
--------------
1) Authenticates to Admin API to obtain a SecurityToken.
2) Calls Reference API GetMaterialGroups to pull Material Groups + Materials.
3) Builds an Excel workbook with:
   - Lookups_MaterialGroups (tbl_MaterialGroups)
   - Lookups_Materials (tbl_Materials)
   - Manifest (tbl_Manifest)
   - Per-group REF tabs (your existing G{GroupId}_... tabs)
   - Data_Input (your existing dynamic layout logic)
   - Takeoff_Input (NEW) with tblTakeoff for quantity-based takeoff entry
   - Lookups_UOMs (NEW) controlled list for UOMs (can be replaced by API later)
   - Meta (NEW) basic template metadata

Notes
-----
- Step 2 submission code should compute ItemId in Python from Lookups_Materials for robustness,
  rather than trusting Excel formulas.

Security
--------
Do NOT hardcode credentials. Set environment variables:
  MSB_COMPANY_ID, MSB_LOGON, MSB_PASSWORD
Optionally override URLs:
  MSB_TOKEN_URL, MSB_GETMATERIALS_URL
"""

import sys
import os
import json
import requests
import openpyxl
import pandas as pd

from datetime import datetime
from typing import Any, Dict, List, Optional
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.styles import Font, PatternFill, Alignment, numbers


USER_TABLE_STYLE_NAME = "TableStyleLight9"
INPUT_FILL = PatternFill(fill_type=None)
NOTE_FILL = PatternFill(fill_type=None)
CALCULATED_FILL = PatternFill(fill_type=None)


# --------------------------------------------------------------------------------------
# SETTINGS (prefer env vars)
# --------------------------------------------------------------------------------------
COMPANY_ID = os.getenv("MSB_COMPANY_ID", "b471b9e4-42cb-4328-b803-89c33f081919")
LOGON = os.getenv("MSB_LOGON", "stemplecritesELuser")
PASSWORD = os.getenv("MSB_PASSWORD", "StempleCrites~24")

OUTPUT_DIR = os.getenv("MSB_OUTPUT_DIR", "valuation_outputs")
OUTPUT_XLSX = os.getenv("MSB_OUTPUT_XLSX", "API_Workbook.xlsx")

ADMIN_BASE_URL = os.getenv(
    "MSB_ADMIN_BASE_URL",
    "https://celad.msbcommercial.com/Admin1.3.API.Host",
)

REFERENCE_BASE_URL = os.getenv(
    "MSB_REFERENCE_BASE_URL",
    "https://celad.msbcommercial.com/Reference1.3.API.Host",
)

VALUATION_BASE_URL = os.getenv(
    "MSB_VALUATION_BASE_URL",
    "https://celad.msbcommercial.com/Valuation1.3.API.Host",
)

TOKEN_URL = os.getenv(
    "MSB_TOKEN_URL",
    f"{ADMIN_BASE_URL}/api/Security/LogOnUserAndGetSecurityToken",
)

GETUSERS_URL = os.getenv(
    "MSB_GETUSERS_URL",
    f"{ADMIN_BASE_URL}/api/User/GetUsers",
)

GETMATERIALS_URL = os.getenv(
    "MSB_GETMATERIALS_URL",
    f"{REFERENCE_BASE_URL}/api/Reference/GetMaterialGroups",
)

GET_OCCUPANCY_GROUPS_URL = os.getenv(
    "MSB_GET_OCCUPANCY_GROUPS_URL",
    f"{REFERENCE_BASE_URL}/api/Reference/GetOccupancyGroups",
)

ADDVALUATION_URL = os.getenv(
    "MSB_ADDVALUATION_URL",
    f"{VALUATION_BASE_URL}/api/Valuation/AddValuation",
)

GETVALUATION_URL = os.getenv(
    "MSB_GETVALUATION_URL",
    f"{VALUATION_BASE_URL}/api/Valuation/GetValuation",
)

GETVALUATIONBYPOLICYNUMBER_URL = os.getenv(
    "MSB_GETVALUATIONBYPOLICYNUMBER_URL",
    f"{VALUATION_BASE_URL}/api/Valuation/GetValuationByPolicyNumber",
)

GETVALUATIONSBYDATERANGE_URL = os.getenv(
    "MSB_GETVALUATIONSBYDATERANGE_URL",
    f"{VALUATION_BASE_URL}/api/Valuation/GetValuationsByDateRange",
)

HEADERS = {"Content-Type": "application/json"}


# --------------------------------------------------------------------------------------
# Data_Input layout (your original spec)
# --------------------------------------------------------------------------------------
DATA_INPUT_SPEC = [
    
    {"kind": "static", "header": "HQ"},
    {"kind": "static", "header": "Client Name"},
    {"kind": "static", "header": "Location Name"},
    {"kind": "static", "header": "Country Code"},
    {"kind": "static", "header": "Address"},
    {"kind": "static", "header": "City"},
    {"kind": "static", "header": "State"},
    {"kind": "static", "header": "Country"},
    {"kind": "static", "header": "Post Code"},
    {"kind": "static", "header": "Building #"},
    {"kind": "static", "header": "Building Name"},
    {"kind": "static", "header": "Section Name"},
    {"kind": "static", "header": "Building Type"},
    {"kind": "static", "header": "# Stories"},
    {"kind": "static", "header": "Gross SF"},
    {"kind": "static", "header": "Year Built"},
    {"kind": "static", "header": "Construction Quality"},
    {"kind": "static", "header": "Calculated Shape"},
    {"kind": "static", "header": "Measured Perimeter"},
    {"kind": "static", "header": "Occupancy Description"},
    {"kind": "static", "header": "Occupancy Code"},
    {"kind": "static", "header": "Occupancy %"},
    {"kind": "static", "header": "Story Height"},
    {"kind": "static", "header": "Construction Type"},
    {"kind": "static", "header": "Construction %"},
]


BULK_SECTIONS_SPEC = [
    {"kind": "static", "header": "HQ"},
    {"kind": "static", "header": "Client Name"},
    {"kind": "static", "header": "Location Name"},
    {"kind": "static", "header": "Country Code"},
    {"kind": "static", "header": "Address"},
    {"kind": "static", "header": "City"},
    {"kind": "static", "header": "State"},
    {"kind": "static", "header": "Country"},
    {"kind": "static", "header": "Post Code"},
    {"kind": "static", "header": "Building #"},
    {"kind": "static", "header": "Building Name"},
    {"kind": "static", "header": "Section Name"},
    {"kind": "static", "header": "Building Type"},
    {"kind": "static", "header": "# Stories"},
    {"kind": "static", "header": "Gross SF"},
    {"kind": "static", "header": "Year Built"},
    {"kind": "static", "header": "Construction Quality"},
    {"kind": "static", "header": "Calculated Shape"},
    {"kind": "static", "header": "Measured Perimeter"},
    {"kind": "static", "header": "Occupancy Description"},
    {"kind": "static", "header": "Occupancy Code"},
    {"kind": "static", "header": "Occupancy %"},
    {"kind": "static", "header": "Story Height"},
    {"kind": "static", "header": "Construction Type"},
    {"kind": "static", "header": "Construction %"},
]

SUBSTRUCTURE_OPTIONS = [
    {
        "Label": "None (Remove Slab at Grade Cost)",
        "AreaID": 6,
        "RequiresBasementConstruction": False,
        "RequiresBasementOccupancy": False,
        "RequiresBasementHeight": False,
    },
    {
        "Label": "Stilts, Concrete/Steel",
        "AreaID": 5,
        "RequiresBasementConstruction": False,
        "RequiresBasementOccupancy": False,
        "RequiresBasementHeight": False,
    },
    {
        "Label": "Stilts, Wood",
        "AreaID": 4,
        "RequiresBasementConstruction": False,
        "RequiresBasementOccupancy": False,
        "RequiresBasementHeight": False,
    },
    {
        "Label": "Crawlspace",
        "AreaID": 3,
        "RequiresBasementConstruction": False,
        "RequiresBasementOccupancy": False,
        "RequiresBasementHeight": False,
    },
    {
        "Label": "Finished Basement",
        "AreaID": 2,
        "RequiresBasementConstruction": True,
        "RequiresBasementOccupancy": True,
        "RequiresBasementHeight": True,
    },
    {
        "Label": "Unfinished Basement",
        "AreaID": 1,
        "RequiresBasementConstruction": True,
        "RequiresBasementOccupancy": False,
        "RequiresBasementHeight": True,
    },
]

SUBSTRUCTURE_LABEL_TO_AREA_ID = {
    item["Label"]: item["AreaID"]
    for item in SUBSTRUCTURE_OPTIONS
}
SUBSTRUCTURE_AREA_ID_TO_LABEL = {
    item["AreaID"]: item["Label"]
    for item in SUBSTRUCTURE_OPTIONS
}

def _make_table(ws, table_name: str):
    last_row = ws.max_row
    last_col = ws.max_column
    ref = f"A1:{get_column_letter(last_col)}{last_row}"
    tbl = Table(displayName=table_name, ref=ref)
    style = TableStyleInfo(name=USER_TABLE_STYLE_NAME, showRowStripes=True,
                           showFirstColumn=False, showLastColumn=False,
                           showColumnStripes=False)
    tbl.tableStyleInfo = style
    ws.add_table(tbl)
    ws.freeze_panes = "A2"


def _build_standard_table_style() -> TableStyleInfo:
    return TableStyleInfo(
        name=USER_TABLE_STYLE_NAME,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )


def _format_header_row(ws, header_row: int, start_col: int, end_col: int) -> None:
    ws.row_dimensions[header_row].height = 20
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _fill_range(
    ws,
    *,
    start_row: int,
    end_row: int,
    start_col: int,
    end_col: int,
    fill: PatternFill,
    wrap_text: bool = False,
) -> None:
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill
            cell.alignment = Alignment(wrap_text=wrap_text, vertical="top")
    for col_cells in ws.columns:
        max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells[:500])
        ws.column_dimensions[col_cells[0].column_letter].width = min(max(12, max_len + 2), 60)

def _order_tabs(wb):
    desired_prefix = ["Intro", "Takeoff_Input", "Data_Input", "Substructures_Input", "Lookups_MaterialGroups", "Lookups_Materials",
                      "Lookups_UOMs", "Manifest", "Meta"]
    fixed = [name for name in desired_prefix if name in wb.sheetnames]
    dynamic = [s for s in wb.sheetnames if s not in fixed]
    per_group = sorted([s for s in dynamic if s.startswith("G")])
    others = [s for s in dynamic if s not in per_group]
    wb._sheets = [wb[s] for s in (fixed + per_group + sorted(others))]

def _order_tabs_bulk(wb):
    preferred = ["Instructions", "Intro", "Simplified_Sections", "Substructures_Input"]
    others = [n for n in wb.sheetnames if n not in preferred]
    wb._sheets = [wb[n] for n in preferred if n in wb.sheetnames] + [wb[n] for n in others]    

def _hide_internal_sheets(wb):
    """
    Hide lookup / system sheets so testers only see the user-facing tabs.
    """

    visible_tabs = {
        "Instructions",
        "Intro",
        "Data_Input",
        "Takeoff_Input",
        "Substructures_Input",
    }

    for name in wb.sheetnames:
        if name not in visible_tabs:
            ws = wb[name]
            ws.sheet_state = "hidden"    

def _hide_internal_sheets_bulk(wb):
    visible_tabs = {
        "Instructions",
        "Intro",
        "Simplified_Sections",
        "Substructures_Input",
    }

    for name in wb.sheetnames:
        if name not in visible_tabs:
            wb[name].sheet_state = "hidden"

# --------------------------------------------------------------------------------------
# API calls (your working flow)
# --------------------------------------------------------------------------------------
def get_security_token() -> str:
    if not LOGON or not PASSWORD:
        raise RuntimeError("Set MSB_LOGON and MSB_PASSWORD environment variables.")
    payload = {"Logon": LOGON, "CompanyID": COMPANY_ID, "Password": PASSWORD}
    resp = requests.post(TOKEN_URL, json=payload, timeout=60)
    data = resp.json()
    if resp.status_code == 200 and data.get("IsValid"):
        return data["SecurityToken"]
    raise RuntimeError(f"Login failed: {data.get('ResultMessage') or data}")

def get_material_groups(security_token: str) -> Dict[str, Any]:
    payload = {"CompanyID": COMPANY_ID, "Logon": LOGON, "SecurityToken": security_token}
    resp = requests.post(GETMATERIALS_URL, headers=HEADERS, json=payload, timeout=120)
    resp.raise_for_status()
    return resp.json()

def get_occupancy_groups(security_token: str) -> dict:
    payload = {
        "CompanyID": COMPANY_ID,
        "Logon": LOGON,
        "SecurityToken": security_token,
    }
    resp = requests.post(GET_OCCUPANCY_GROUPS_URL, headers=HEADERS, json=payload, timeout=120)
    try:
        data = resp.json()
    except Exception:
        raise RuntimeError(f"GetOccupancyGroups returned non-JSON: {resp.status_code} {resp.text[:500]}")
    if resp.status_code >= 400:
        raise RuntimeError(f"GetOccupancyGroups failed ({resp.status_code}): {data}")
    return data

def get_users(token: str) -> list[dict]:
    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "SecurityToken": token
    }

    headers = {
        "Content-Type": "application/json"
    }

    resp = requests.post(GETUSERS_URL, headers=headers, json=payload, timeout=60)

    try:
        data = resp.json()
    except Exception:
        raise RuntimeError(f"GetUsers returned non-JSON response: {resp.text}")

    if resp.status_code >= 400:
        raise RuntimeError(f"GetUsers failed ({resp.status_code}): {data}")

    # CoreLogic endpoints sometimes wrap the result differently
    if isinstance(data, list):
        return data

    if isinstance(data, dict):
        for key in ("Users", "users", "Data", "data", "Result", "result"):
            if key in data and isinstance(data[key], list):
                return data[key]

    raise RuntimeError(f"Unexpected GetUsers response structure: {data}")

def get_valuation(token: str, valuation_id: str) -> Dict[str, Any]:
    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "SecurityToken": token,
        "ValuationID": str(valuation_id),
    }

    resp = requests.post(GETVALUATION_URL, headers=HEADERS, json=payload, timeout=120)
    resp.raise_for_status()
    data = resp.json()

    if not isinstance(data, dict):
        raise RuntimeError("GetValuation returned a non-dict response.")

    if data.get("Status") != 1:
        errs = data.get("Errors") or []
        if errs:
            msg = "; ".join(f"{e.get('Code')}: {e.get('Description')}" for e in errs)
            raise RuntimeError(f"GetValuation failed for ValuationID {valuation_id}: {msg}")
        raise RuntimeError(f"GetValuation failed: {json.dumps(data, indent=2)}")

    if not data.get("Valuation"):
        raise RuntimeError("GetValuation response did not include 'Valuation'.")

    return data

def get_valuations_by_date_range(
    token: str,
    from_date: str,
    to_date: str,
    include_deleted: bool = False,
    include_expired: bool = True,
    date_type_option: int = 3,
) -> Dict[str, Any]:
    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "SecurityToken": token,
        "FromDate": from_date,
        "ToDate": to_date,
        "IncludeDeleted": include_deleted,
        "IncludeExpired": include_expired,
        "DateTypeOption": date_type_option,
    }

    resp = requests.post(
        GETVALUATIONSBYDATERANGE_URL,
        headers=HEADERS,
        json=payload,
        timeout=120,
    )
    resp.raise_for_status()
    data = resp.json()

    if not isinstance(data, dict):
        raise RuntimeError("GetValuationsByDateRange returned a non-dict response.")

    return data


def get_valuation_by_policy_number(token: str, policy_number: str) -> Dict[str, Any]:
    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "SecurityToken": token,
        "PolicyNumber": str(policy_number).strip(),
    }

    resp = requests.post(GETVALUATIONBYPOLICYNUMBER_URL, headers=HEADERS, json=payload, timeout=120)
    resp.raise_for_status()
    data = resp.json()

    if not isinstance(data, dict):
        raise RuntimeError("GetValuationByPolicyNumber returned a non-dict response.")

    if data.get("Status") != 1:
        errs = data.get("Errors") or []
        if errs:
            msg = "; ".join(f"{e.get('Code')}: {e.get('Description')}" for e in errs)
            raise RuntimeError(
                f"GetValuationByPolicyNumber failed for PolicyNumber '{policy_number}': {msg}"
            )
        raise RuntimeError(f"GetValuationByPolicyNumber failed: {json.dumps(data, indent=2)}")

    if not data.get("Valuation"):
        raise RuntimeError("GetValuationByPolicyNumber response did not include 'Valuation'.")

    return data


# --------------------------------------------------------------------------------------
# Deref helpers ($id / $ref) and extraction
# --------------------------------------------------------------------------------------
def extract_parents(mats):
    if isinstance(mats, str):
        s = mats.strip()
        if (s.startswith("{") and s.endswith("}")) or (s.startswith("[") and s.endswith("]")):
            try:
                mats = json.loads(s)
            except Exception:
                pass
    if isinstance(mats, dict):
        for key in ("Data", "MaterialGroups", "materialGroups", "groups", "data", "items", "results"):
            if key in mats and isinstance(mats[key], (list, tuple)):
                return list(mats[key])
        return [mats]
    return list(mats) if isinstance(mats, list) else [mats]

def build_id_index(obj, index=None):
    if index is None:
        index = {}
    if isinstance(obj, dict):
        if "$id" in obj and isinstance(obj["$id"], str):
            index[obj["$id"]] = obj
        for v in obj.values():
            build_id_index(v, index)
    elif isinstance(obj, list):
        for it in obj:
            build_id_index(it, index)
    return index

def deref(node, id_index):
    if isinstance(node, dict) and "$ref" in node and isinstance(node["$ref"], str):
        return id_index.get(node["$ref"], node)
    return node

def iter_groups_recursive(top_groups, id_index):
    if not top_groups:
        return
    stack = [g if isinstance(g, dict) else {} for g in top_groups]
    seen_ids = set()
    while stack:
        g = deref(stack.pop(), id_index)
        if not isinstance(g, dict):
            continue
        gid = g.get("$id")
        if gid is not None:
            if gid in seen_ids:
                continue
            seen_ids.add(gid)
        yield g
        subs = g.get("SubGroups") or []
        if isinstance(subs, list):
            for child in subs:
                child = deref(child, id_index)
                if isinstance(child, dict):
                    stack.append(child)

def _group_labels(gdf: pd.DataFrame, group_id: int) -> dict:
    try:
        row = gdf.loc[gdf["GroupId"] == group_id].iloc[0]
        group_desc = str(row.get("GroupDescription", f"Group {group_id}"))
        parent_desc = ""
        if pd.notna(row.get("ParentId")):
            parent_id = int(row["ParentId"])
            if parent_id in gdf["GroupId"].values:
                prow = gdf.loc[gdf["GroupId"] == parent_id].iloc[0]
                parent_desc = str(prow.get("GroupDescription", ""))
        return {"name": group_desc, "parent": parent_desc}
    except Exception:
        return {"name": f"Group {group_id}", "parent": ""}

def _item_labels(mdf: pd.DataFrame, gdf: pd.DataFrame, item_id: int) -> dict:
    try:
        row = mdf.loc[mdf["ItemId"] == item_id].iloc[0]
        item = str(row.get("ItemDescription", f"Item {item_id}"))
        gid = int(row.get("GroupId"))
        glabels = _group_labels(gdf, gid)
        return {"item": item, "name": glabels["name"], "parent": glabels["parent"], "group_id": gid}
    except Exception:
        return {"item": f"Item {item_id}", "name": "", "parent": "", "group_id": None}

def _walk_collect_dicts(obj, out):
    if isinstance(obj, dict):
        out.append(obj)
        for v in obj.values():
            _walk_collect_dicts(v, out)
    elif isinstance(obj, list):
        for it in obj:
            _walk_collect_dicts(it, out)

def flatten_occupancy_groups(occ_json):

    group_rows = []
    occ_rows = []

    for group in occ_json.get("Data", []):
        group_id = group.get("Id")
        group_desc = group.get("Description")
        building_type = group.get("BuildingType")

        group_rows.append({
            "OccupancyGroupId": group_id,
            "OccupancyGroupDescription": group_desc,
            "BuildingType": building_type
        })

        for occ in group.get("Occupancies", []):
            occ_rows.append({
                "OccupancyGroupId": group_id,
                "BuildingType": building_type,
                "Code": occ.get("Code"),
                "Description": occ.get("Description"),
                "Category": occ.get("Category"),
                "SubCategoryId": occ.get("SubCategoryId"),
                "StoryHeight": occ.get("StoryHeight"),
                "BasementDepth": occ.get("BasementDepth"),
                "IsHidden": occ.get("IsHidden")
            })

    return group_rows, occ_rows
    

# --------------------------------------------------------------------------------------
# Excel helpers
# --------------------------------------------------------------------------------------
def sanitize_filename(text: str, default: str = "Valuation") -> str:
    bad = '<>:"/\\|?*'
    s = str(text or "").strip()

    if not s:
        s = default

    for ch in bad:
        s = s.replace(ch, "_")

    s = s.replace(" ", "_")

    while "__" in s:
        s = s.replace("__", "_")

    return s.strip("._") or default


def _sanitize_sheet_name(name: str, fallback: str = "Sheet") -> str:
    """
    Excel worksheet names:
    - max 31 chars
    - cannot contain: : \\ / ? * [ ]
    - cannot be blank
    """
    if name is None:
        name = ""

    bad_chars = ['\\', '/', '*', '[', ']', ':', '?']
    cleaned = str(name)

    for ch in bad_chars:
        cleaned = cleaned.replace(ch, "_")

    cleaned = cleaned.strip().strip("'")

    if not cleaned:
        cleaned = fallback

    return cleaned[:31]    

def ensure_output_dir(path: str = OUTPUT_DIR) -> str:
    os.makedirs(path, exist_ok=True)
    return path


def resolve_output_dir(out_path: str | None = None, base_dir: str | None = None) -> str:
    if out_path:
        out_dir = os.path.dirname(os.path.abspath(out_path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
            return out_dir

    if base_dir:
        base_dir = os.path.abspath(base_dir)
        os.makedirs(base_dir, exist_ok=True)
        return base_dir

    fallback = os.getcwd()
    os.makedirs(fallback, exist_ok=True)
    return fallback



def build_default_workbook_path(
    workflow: str,
    valuation_name: str = "",
    base_dir: str | None = None,
    ext: str = ".xlsx",
) -> str:
    folder = resolve_output_dir(base_dir=base_dir)
    stamp = datetime.now().strftime("%Y%m%d")

    safe_name = sanitize_filename_part(valuation_name, default="API_Workbook")
    safe_workflow = sanitize_filename_part(workflow, default="full")

    filename = f"{safe_name}_{safe_workflow}_{stamp}{ext}"
    return os.path.join(folder, filename)


def build_debug_json_path(
    filename: str,
    out_path: str | None = None,
    base_dir: str | None = None,
) -> str:
    folder = resolve_output_dir(out_path=out_path, base_dir=base_dir)
    return os.path.join(folder, filename)

def _apply_list_validation(ws, start_row, col, gid, *, end_row):
    dv = DataValidation(type="list",
                        formula1=f'=INDIRECT("tbl_G{gid}_Materials[ItemDescription]")',
                        allow_blank=True)
    ws.add_data_validation(dv)
    letter = get_column_letter(col)
    dv.add(f"{letter}{start_row}:{letter}{end_row}")

def _apply_number_validation(ws, start_row, col, *, end_row, minv=None, maxv=None,
                             integer_only=True, percent=False):
    dv_type = "whole" if integer_only else "decimal"
    dv = DataValidation(type=dv_type, allow_blank=True)

    if minv is not None and maxv is not None:
        dv.operator = "between"
        dv.formula1 = str(minv)
        dv.formula2 = str(maxv)
    elif minv is not None:
        dv.operator = "greaterThanOrEqual"
        dv.formula1 = str(minv)
    elif maxv is not None:
        dv.operator = "lessThanOrEqual"
        dv.formula1 = str(maxv)
    # else: no bounds, just numeric typing

    ws.add_data_validation(dv)

    letter = get_column_letter(col)
    dv.add(f"{letter}{start_row}:{letter}{end_row}")

    # Apply number format to all cells in the range (not just one cell)
    if percent:
        fmt = "0.00"   # keep as numeric percent input (0-100); adjust if you want 0.00%
    elif integer_only:
        fmt = "0"
    else:
        fmt = "0.00"

    for r in range(start_row, end_row + 1):
        ws.cell(row=r, column=col).number_format = fmt

def write_rows(ws, headers, rows):
    ws.delete_rows(1, ws.max_row)
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h)
    for r_i, row in enumerate(rows, start=2):
        for c_i, h in enumerate(headers, start=1):
            ws.cell(row=r_i, column=c_i, value=row.get(h))
    ws.freeze_panes = "A2"

def ensure_sheet(wb, name):
    return wb[name] if name in wb.sheetnames else wb.create_sheet(name)

def write_occupancy_sheets(wb, groups_rows, occ_rows):
    ws_g = ensure_sheet(wb, "Lookups_OccupancyGroups")
    write_rows(ws_g, ["GroupID", "GroupName", "GroupDescription"], groups_rows)

    ws_o = ensure_sheet(wb, "Lookups_Occupancies")
    write_rows(ws_o, ["OccupancyCode", "OccupancyDescription", "GroupID", "GroupName", "CustomCode"], occ_rows)

def add_occupancy_dropdown_and_code_formula(
    wb,
    target_sheet_name="Data_Input",
    header_row: int = 2,
    start_row: int = 3,
    n_rows: int = 200
):
    ws = wb[target_sheet_name]
    end_row = start_row + n_rows - 1

    def find_col(ws_, hdr_row, header_name):
        for c in range(1, ws_.max_column + 1):
            val = ws_.cell(row=hdr_row, column=c).value
            if str(val).strip() == header_name:
                return c
        raise RuntimeError(f"{target_sheet_name}: column '{header_name}' not found on row {hdr_row}")

    col_desc = find_col(ws, header_row, "Occupancy Description")
    col_code = find_col(ws, header_row, "Occupancy Code")
    col_bt = find_col(ws, header_row, "Building Type")

    ws_occ = wb["Lookups_Occupancies"]

    occ_headers = {}
    for c in range(1, ws_occ.max_column + 1):
        v = ws_occ.cell(row=1, column=c).value
        if v:
            occ_headers[str(v).strip()] = c

    # Support either legacy or new header names
    desc_header = None
    code_header = None

    if "OccupancyDescription" in occ_headers:
        desc_header = "OccupancyDescription"
    elif "Description" in occ_headers:
        desc_header = "Description"

    if "OccupancyCode" in occ_headers:
        code_header = "OccupancyCode"
    elif "Code" in occ_headers:
        code_header = "Code"

    building_type_header = None
    if "BuildingType" in occ_headers:
        building_type_header = "BuildingType"

    if not desc_header or not code_header:
        raise RuntimeError(
            f"Lookups_Occupancies headers not recognized. Found: {list(occ_headers.keys())}"
        )

    desc_col_letter = get_column_letter(occ_headers[desc_header])
    code_col_letter = get_column_letter(occ_headers[code_header])
    bt_lookup_col_letter = (
        get_column_letter(occ_headers[building_type_header])
        if building_type_header
        else None
    )
    last_row = ws_occ.max_row

    helper_sheet_name = "Lookups_OccupancyDV"
    if helper_sheet_name in wb.sheetnames:
        del wb[helper_sheet_name]
    ws_helper = wb.create_sheet(helper_sheet_name)
    ws_helper.append(["All", "BuildingType1", "BuildingType2", "Empty"])

    all_descs: list[str] = []
    bt_descs: dict[int, list[str]] = {1: [], 2: []}
    seen_all: set[str] = set()
    seen_bt: dict[int, set[str]] = {1: set(), 2: set()}

    for r in range(2, ws_occ.max_row + 1):
        desc_val = ws_occ.cell(row=r, column=occ_headers[desc_header]).value
        desc = str(desc_val or "").strip()
        if not desc:
            continue

        if desc not in seen_all:
            all_descs.append(desc)
            seen_all.add(desc)

        if bt_lookup_col_letter:
            raw_bt = ws_occ.cell(row=r, column=occ_headers[building_type_header]).value
            try:
                bt_value = int(float(str(raw_bt).strip()))
            except Exception:
                bt_value = 0
            if bt_value in (1, 2) and desc not in seen_bt[bt_value]:
                bt_descs[bt_value].append(desc)
                seen_bt[bt_value].add(desc)

    if not bt_descs[1]:
        bt_descs[1] = list(all_descs)
    if not bt_descs[2]:
        bt_descs[2] = list(all_descs)

    max_items = max(1, len(all_descs), len(bt_descs[1]), len(bt_descs[2]))
    for idx in range(max_items):
        ws_helper.cell(row=idx + 2, column=1, value=all_descs[idx] if idx < len(all_descs) else None)
        ws_helper.cell(row=idx + 2, column=2, value=bt_descs[1][idx] if idx < len(bt_descs[1]) else None)
        ws_helper.cell(row=idx + 2, column=3, value=bt_descs[2][idx] if idx < len(bt_descs[2]) else None)
    ws_helper.cell(row=2, column=4, value="")

    _upsert_defined_name(wb, "NR_OccDesc_All", f"'{helper_sheet_name}'!$A$2:$A${max(2, len(all_descs) + 1)}")
    _upsert_defined_name(wb, "NR_OccDesc_BT1", f"'{helper_sheet_name}'!$B$2:$B${max(2, len(bt_descs[1]) + 1)}")
    _upsert_defined_name(wb, "NR_OccDesc_BT2", f"'{helper_sheet_name}'!$C$2:$C${max(2, len(bt_descs[2]) + 1)}")
    _upsert_defined_name(wb, "NR_OccDesc_Empty", f"'{helper_sheet_name}'!$D$2:$D$2")

    desc_letter = get_column_letter(col_desc)
    bt_letter = get_column_letter(col_bt) if col_bt else None

    for r in range(start_row, end_row + 1):
        desc_cell = ws.cell(row=r, column=col_desc).coordinate
        code_cell = ws.cell(row=r, column=col_code).coordinate
        bt_cell = ws.cell(row=r, column=col_bt).coordinate if col_bt else ""

        if bt_letter:
            dv = DataValidation(
                type="list",
                formula1=(
                    f'=INDIRECT(IF(${bt_letter}{r}=1,"NR_OccDesc_BT1",'
                    f'IF(${bt_letter}{r}=2,"NR_OccDesc_BT2","NR_OccDesc_Empty")))'
                ),
                allow_blank=True,
            )
            dv.errorTitle = "Invalid Occupancy"
            dv.error = "Select an occupancy description that matches Building Type (1=Ag, 2=Commercial)."
            ws.add_data_validation(dv)
            dv.add(f"{desc_letter}{r}")
        else:
            dv = DataValidation(
                type="list",
                formula1=f"='Lookups_Occupancies'!${desc_col_letter}$2:${desc_col_letter}${last_row}",
                allow_blank=True,
            )
            ws.add_data_validation(dv)
            dv.add(f"{desc_letter}{r}")

        if bt_lookup_col_letter and bt_cell:
            ws[code_cell].value = (
                f'=IF(OR({desc_cell}="",{bt_cell}=""),"",'
                f'IFERROR(INDEX(Lookups_Occupancies!${code_col_letter}$2:${code_col_letter}${last_row},'
                f'MATCH(1,INDEX((Lookups_Occupancies!${desc_col_letter}$2:${desc_col_letter}${last_row}={desc_cell})*'
                f'(Lookups_Occupancies!${bt_lookup_col_letter}$2:${bt_lookup_col_letter}${last_row}={bt_cell}),0),0)),""))'
            )
        else:
            ws[code_cell].value = (
                f'=IF({desc_cell}="","",'
                f'IFERROR(INDEX(Lookups_Occupancies!${code_col_letter}$2:${code_col_letter}${last_row},'
                f'MATCH({desc_cell},Lookups_Occupancies!${desc_col_letter}$2:${desc_col_letter}${last_row},0)),""))'
            )


def _apply_group_percent_cap_validation(
    ws,
    *,
    header_row: int,
    start_row: int,
    end_row: int,
    value_header: str,
    key_headers: list[str],
    error_title: str,
    error_message: str,
) -> None:
    header_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        val = ws.cell(row=header_row, column=c).value
        if val is not None:
            header_map[str(val).strip()] = c

    if value_header not in header_map or any(h not in header_map for h in key_headers):
        return

    value_letter = get_column_letter(header_map[value_header])
    key_letters = [get_column_letter(header_map[h]) for h in key_headers]

    for r in range(start_row, end_row + 1):
        blank_checks = ",".join(f"${letter}{r}=\"\"" for letter in key_letters)
        sumifs_args = []
        for letter in key_letters:
            sumifs_args.append(f"${letter}${start_row}:${letter}${end_row}")
            sumifs_args.append(f"${letter}{r}")

        formula = (
            f'=OR(${value_letter}{r}="",{blank_checks},'
            f'SUMIFS(${value_letter}${start_row}:${value_letter}${end_row},{",".join(sumifs_args)})<=100)'
        )

        dv = DataValidation(type="custom", formula1=formula, allow_blank=True)
        dv.errorTitle = error_title
        dv.error = error_message
        ws.add_data_validation(dv)
        dv.add(f"{value_letter}{r}")
   
def write_users_sheet(wb, users: List[Dict[str, Any]]):
    if "Lookups_AssignedUsers" in wb.sheetnames:
        del wb["Lookups_AssignedUsers"]
    ws = wb.create_sheet("Lookups_AssignedUsers")

    ws.append(["AssignedUser"])

    seen = set()
    rows = []

    for u in users:
        # Try the most likely username fields first
        val = (
            u.get("Logon")
            or u.get("UserLogon")
            or u.get("Username")
            or u.get("UserName")
            or u.get("Name")
            or u.get("DisplayName")
            or ""
        )
        val = str(val).strip()
        if not val or val in seen:
            continue
        seen.add(val)
        rows.append(val)

    for val in sorted(rows):
        ws.append([val])

    end_row = max(2, ws.max_row)
    tab = Table(displayName="tbl_AssignedUsers", ref=f"A1:A{end_row}")
    tab.tableStyleInfo = _build_standard_table_style()
    ws.add_table(tab)

    ws.column_dimensions["A"].width = 28

    _upsert_defined_name(wb, "NR_AssignedUsers", "tbl_AssignedUsers[AssignedUser]")


def add_instructions_sheet(wb, workflow: str = "full"):
    if "Instructions" in wb.sheetnames:
        del wb["Instructions"]
    ws = wb.create_sheet("Instructions")

    wf = (workflow or "").strip().lower()

    if wf == "bulk":
        # USER-FACING NAME: Simplified
        rows = [
            ["Step", "What to do", "Notes"],
            ["1", "Complete Intro tab", "Enter valuation-level details like Valuation Name, Assigned User, Valuation Date, Account info, and Value Basis."],
            ["2", "Complete Sections tab", "Enter one row per section. Each row should include Location Name, Building Name, Section Name, occupancy, construction, stories, Gross SF, and address details."],
            ["3", "Complete Substructures_Input if needed", "Optional. Add one row per section substructure keyed by Location, Building, and Section."],
            ["4", "Save the workbook", "Always save before running the Simplified workflow so Excel formulas and dropdown selections are current."],
            ["5", "Run Simplified", "Use the Simplified workflow to create the valuation in Cotality."],
            ["6", "Review results", "Check the returned Valuation ID and any response JSON written next to the workbook."],
        ]

    elif wf in ("import", "importlookup"):
        # USER-FACING NAME: Update
        rows = [
            ["Step", "What to do", "Notes"],
            ["1", "Complete Intro tab", "Confirm or update valuation-level details like Valuation Name, Assigned User, Valuation Date, Account info, and Value Basis."],
            ["2", "Review Data_Input", "Review section-level data including location, building, occupancy, construction, stories, Gross SF, and address details."],
            ["3", "Review Substructures_Input", "Optional. Review any section substructure rows keyed by Location, Building, and Section."],
            ["4", "Review Takeoff_Input", "Review and edit takeoff rows by Location, Building, Section, Category, Material, Quantity, and/or PctOfCategory as needed."],
            ["5", "Save the workbook", "Always save before running the Update workflow so all edits are captured."],
            ["6", "Run Update", "Use the Update workflow to create a new rolled-forward valuation from the edited workbook."],
            ["7", "Review results", "Check the returned new Valuation ID and any response JSON written next to the workbook."],
        ]

    else:
        # USER-FACING NAME: TakeOffs
        rows = [
            ["Step", "What to do", "Notes"],
            ["1", "Complete Intro tab", "Enter valuation-level details like Valuation Name, Assigned User, Valuation Date, Account info, and Value Basis."],
            ["2", "Complete Data_Input", "Enter one row per section. Each row should include Location Name, Building Name, Section Name, occupancy, construction, stories, Gross SF, and address details."],
            ["3", "Complete Substructures_Input if needed", "Optional. Add one row per section substructure keyed by Location, Building, and Section."],
            ["4", "Complete Takeoff_Input", "Enter takeoff rows by Location, Building, Section, Category, Material, Quantity, and/or PctOfCategory as applicable."],
            ["5", "Save the workbook", "Always save before running the TakeOffs workflow so all edits are captured."],
            ["6", "Run TakeOffs", "Use the TakeOffs workflow to create the valuation in Cotality."],
            ["7", "Review results", "Check the returned Valuation ID and any response JSON written next to the workbook."],
        ]

    for row in rows:
        ws.append(row)

    end_row = len(rows)
    tab = Table(displayName="tblInstructions", ref=f"A1:C{end_row}")
    tab.tableStyleInfo = _build_standard_table_style()
    ws.add_table(tab)

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 90
    ws.freeze_panes = "A2"

    _format_header_row(ws, 1, 1, 3)
    for r in range(2, end_row + 1):
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top")
        ws.cell(row=r, column=3).fill = NOTE_FILL
        ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 18


# --------------------------------------------------------------------------------------
# Intro Tab & Data_Input builder 
# --------------------------------------------------------------------------------------



def add_intro_sheet(wb, workflow="full", valuation_name=""):
    if "Intro" in wb.sheetnames:
        del wb["Intro"]
    ws = wb.create_sheet("Intro")

    headers = ["Field", "Value", "Notes"]
    ws.append(headers)

    wf = (workflow or "").strip().lower()

    if wf == "bulk":
        # USER-FACING NAME: Simplified
        rows = [
            ["Valuation Name", valuation_name, "Required. Used to identify the valuation in Cotality for the Simplified workflow."],
            ["Assigned User", "", "Defaults to the API logon if left blank."],
            ["Valuation Date", "=TODAY()", "If left blank, defaults to the date submitted."],
            ["Value Basis", 2, "1=RCN, 2=RCNLD, 3=Market Value, 4=ACV"],
            ["General Notes", "", "Optional notes for the Simplified workflow."],
        ]

    elif wf in ("import", "importlookup"):
        # USER-FACING NAME: Update
        rows = [
            ["Valuation Name", valuation_name, "Used as the valuation number/name for the new valuation created by the Update workflow."],
            ["Assigned User", "", "Select the Cotality user responsible for the updated valuation."],
            ["Valuation Date", "=TODAY()", "If left blank, defaults to the date submitted."],
            ["Value Basis", 2, "1=RCN, 2=RCNLD, 3=Market Value, 4=ACV"],
            ["General Notes", "", "Optional notes for the Update workflow."],
        ]

    else:
        # USER-FACING NAME: TakeOffs
        rows = [
            ["Valuation Name", valuation_name, "Required. Used as the valuation number/name in Cotality for the TakeOffs workflow."],
            ["Assigned User", "", "Select the Cotality user responsible for this valuation."],
            ["Valuation Date", "=TODAY()", "If left blank, defaults to the date submitted."],
            ["Value Basis", 2, "1=RCN, 2=RCNLD, 3=Market Value, 4=ACV"],
            ["General Notes", "", "Optional notes for the TakeOffs workflow."],
        ]

    def find_intro_row(field_name):
        for r in range(2, ws.max_row + 1):
            if str(ws.cell(row=r, column=1).value or "").strip() == field_name:
                return r
        return None

    for row in rows:
        ws.append(row)

    end_row = len(rows) + 1

    tab = Table(displayName="tblIntro", ref=f"A1:C{end_row}")
    tab.tableStyleInfo = _build_standard_table_style()
    ws.add_table(tab)

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 60
    ws.freeze_panes = "A2"

    for r in range(2, end_row + 1):
        ws.cell(row=r, column=2).fill = INPUT_FILL
        ws.cell(row=r, column=3).fill = NOTE_FILL
        ws.cell(row=r, column=1).alignment = Alignment(vertical="top")
        ws.cell(row=r, column=2).alignment = Alignment(vertical="top")
        ws.cell(row=r, column=3).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 18

    _format_header_row(ws, 1, 1, 3)

    row_val_date = find_intro_row("Valuation Date")
    row_exp_date = find_intro_row("Expiration Date")
    row_user = find_intro_row("Assigned User")
    row_value_basis = find_intro_row("Value Basis")

    if valuation_name:
        ws["B2"] = valuation_name

    if row_val_date:
        ws[f"B{row_val_date}"].number_format = "yyyy-mm-dd"
    if row_exp_date:
        ws[f"B{row_exp_date}"].number_format = "yyyy-mm-dd"

    # Assigned User dropdown, if lookup exists
    if "Lookups_AssignedUsers" in wb.sheetnames:
        dv_user = DataValidation(type="list", formula1="=NR_AssignedUsers", allow_blank=True)
        ws.add_data_validation(dv_user)
        if row_user:
            dv_user.add(f"B{row_user}")

    # Value Basis dropdown
    if "Lookups_ValueBasis" not in wb.sheetnames:
        ws_vb = wb.create_sheet("Lookups_ValueBasis")
        ws_vb.append(["ValueBasisLabel", "ValueBasisCode"])
        ws_vb.append(["Replacement Cost New", 1])
        ws_vb.append(["Replacement Cost New Less Depreciation", 2])
        ws_vb.append(["Market Value", 3])
        ws_vb.append(["Actual Cash Value", 4])

        vb_tab = Table(displayName="tbl_ValueBasis", ref="A1:B5")
        vb_tab.tableStyleInfo = _build_standard_table_style()
        ws_vb.add_table(vb_tab)
        ws_vb.column_dimensions["A"].width = 38
        ws_vb.column_dimensions["B"].width = 16

        _upsert_defined_name(wb, "NR_ValueBasisCodes", "tbl_ValueBasis[ValueBasisCode]")

    dv_vb = DataValidation(type="list", formula1="=NR_ValueBasisCodes", allow_blank=True)
    ws.add_data_validation(dv_vb)
    if row_value_basis:
        dv_vb.add(f"B{row_value_basis}")



def build_bulk_sections_sheet(wb, spec: list[dict], data_rows: int = 200):
    sheet_name = "Simplified_Sections"

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name)

    header_row = 2
    start_row = 3
    end_row = start_row + int(data_rows) - 1

    headers = [item["header"] for item in spec]
    for c, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=c, value=h)

    ws.freeze_panes = "A3"
    _format_header_row(ws, header_row, 1, len(headers))

    def _find_col(name: str):
        for i, h in enumerate(headers, start=1):
            if str(h).strip() == name:
                return i
        return None

    # Basic numeric validations
    numeric_cols = {
        "# Stories": {"minv": 1, "maxv": 500, "integer_only": True, "percent": False},
        "Gross SF": {"minv": 0, "maxv": 100000000, "integer_only": False, "percent": False},
        "Year Built": {"minv": 1800, "maxv": 2100, "integer_only": True, "percent": False},
        "Measured Perimeter": {"minv": 0, "maxv": 1000000, "integer_only": False, "percent": False},
        "Occupancy %": {"minv": 0, "maxv": 100, "integer_only": False, "percent": False},
        "Story Height": {"minv": 1, "maxv": 200, "integer_only": True, "percent": False},
        "Construction %": {"minv": 0, "maxv": 100, "integer_only": False, "percent": False},
        "Substructure SF": {"minv": 0, "maxv": 100000000, "integer_only": False, "percent": False},
    }

    for name, cfg in numeric_cols.items():
        col = _find_col(name)
        if col:
            _apply_number_validation(
                ws, start_row, col,
                end_row=end_row,
                minv=cfg["minv"],
                maxv=cfg["maxv"],
                integer_only=cfg["integer_only"],
                percent=cfg["percent"]
            )

    # HQ yes/no
    col_hq = _find_col("HQ")
    if col_hq:
        dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{get_column_letter(col_hq)}{start_row}:{get_column_letter(col_hq)}{end_row}")

    # Building Type 1/2
    col_bt = _find_col("Building Type")
    if col_bt:
        dv = DataValidation(type="list", formula1='"1,2"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{get_column_letter(col_bt)}{start_row}:{get_column_letter(col_bt)}{end_row}")

    _fill_range(
        ws,
        start_row=start_row,
        end_row=end_row,
        start_col=1,
        end_col=len(headers),
        fill=INPUT_FILL,
    )

    # Occupancy dropdown + code lookup
    add_occupancy_dropdown_and_code_formula(
        wb,
        target_sheet_name=sheet_name,
        header_row=header_row,
        start_row=start_row,
        n_rows=data_rows
    )

    _apply_group_percent_cap_validation(
        ws,
        header_row=header_row,
        start_row=start_row,
        end_row=end_row,
        value_header="Occupancy %",
        key_headers=["Location Name", "Building Name", "Section Name"],
        error_title="Occupancy Total Over 100%",
        error_message="The total Occupancy % for a Location/Building/Section group cannot exceed 100.",
    )
    _apply_group_percent_cap_validation(
        ws,
        header_row=header_row,
        start_row=start_row,
        end_row=end_row,
        value_header="Construction %",
        key_headers=["Location Name", "Building Name", "Section Name"],
        error_title="Construction Total Over 100%",
        error_message="The total Construction % for a Location/Building/Section group cannot exceed 100.",
    )

    # Column widths
    for c in range(1, len(headers) + 1):
        letter = get_column_letter(c)
        max_len = len(str(ws.cell(row=header_row, column=c).value or ""))
        ws.column_dimensions[letter].width = min(max(16, max_len + 4), 40)

    # Excel table
    end_col = len(headers)
    ref = f"A{header_row}:{get_column_letter(end_col)}{end_row}"
    table_name = "tblBulkSections"

    try:
        ws.tables.pop(table_name, None)
    except Exception:
        pass

    tab = Table(displayName=table_name, ref=ref)
    tab.tableStyleInfo = _build_standard_table_style()
    ws.add_table(tab)


def build_data_input_sheet(
    wb,
    gdf: pd.DataFrame,
    mdf: pd.DataFrame,
    spec: list[dict],
    material_count_by_group: dict[int, int],
    data_rows: int = 200
):
    if "Data_Input" in wb.sheetnames:
        del wb["Data_Input"]
    ws = wb.create_sheet(title="Data_Input")

    header_row = 2
    start_row = 3
    end_row = start_row + int(data_rows) - 1

    ws.sheet_properties.outlinePr.summaryRight = True
    ws.sheet_properties.outlinePr.applyStyles = True

    headers = []
    parent_labels = []

    for item in spec:
        kind = item.get("kind")
        if kind == "static":
            headers.append(item["header"])
            parent_labels.append(item.get("parent_header", ""))

    for c, h in enumerate(headers, start=1):
        ws.cell(row=header_row, column=c, value=h)

    ws.freeze_panes = "A3"

    ws.row_dimensions[1].height = 20
    c = 1
    while c <= len(headers):
        label = parent_labels[c - 1] or ""
        if not label:
            c += 1
            continue

        start = c
        while c <= len(headers) and (parent_labels[c - 1] or "") == label:
            c += 1
        end = c - 1

        top = ws.cell(row=1, column=start)
        top.value = label
        top.font = Font(bold=True, size=12)
        top.alignment = Alignment(horizontal="centerContinuous")

        for cc in range(start + 1, end + 1):
            ws.cell(row=1, column=cc, value=None)

    def _find_col(name: str):
        for i, h in enumerate(headers, start=1):
            if str(h).strip() == name:
                return i
        return None

    # Basic numeric validations for the remaining Data_Input fields
    numeric_cols = {
        "# Stories": {"minv": 1, "maxv": 500, "integer_only": True, "percent": False},
        "Gross SF": {"minv": 1, "maxv": 100000000, "integer_only": False, "percent": False},
        "Year Built": {"minv": 1800, "maxv": 2100, "integer_only": True, "percent": False},
        "Measured Perimeter": {"minv": 0, "maxv": 1000000, "integer_only": False, "percent": False},
        "Occupancy %": {"minv": 0, "maxv": 100, "integer_only": False, "percent": False},
        "Story Height": {"minv": 0, "maxv": 200, "integer_only": True, "percent": False},
        "Construction %": {"minv": 0, "maxv": 100, "integer_only": False, "percent": False},
        "Substructure SF": {"minv": 0, "maxv": 100000000, "integer_only": False, "percent": False},
    }

    for name, cfg in numeric_cols.items():
        col = _find_col(name)
        if col:
            _apply_number_validation(
                ws,
                start_row,
                col,
                end_row=end_row,
                minv=cfg["minv"],
                maxv=cfg["maxv"],
                integer_only=cfg["integer_only"],
                percent=cfg["percent"]
            )

    # HQ yes/no
    col_hq = _find_col("HQ")
    if col_hq:
        dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{get_column_letter(col_hq)}{start_row}:{get_column_letter(col_hq)}{end_row}")

    # Building Type 1/2
    col_bt = _find_col("Building Type")
    if col_bt:
        dv = DataValidation(type="list", formula1='"1,2"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{get_column_letter(col_bt)}{start_row}:{get_column_letter(col_bt)}{end_row}")

    _format_header_row(ws, header_row, 1, len(headers))
    _fill_range(
        ws,
        start_row=start_row,
        end_row=end_row,
        start_col=1,
        end_col=len(headers),
        fill=INPUT_FILL,
    )

    # Column widths
    for c in range(1, len(headers) + 1):
        letter = get_column_letter(c)
        max_len = max(
            len(str(ws.cell(row=1, column=c).value or "")),
            len(str(ws.cell(row=2, column=c).value or ""))
        )
        ws.column_dimensions[letter].width = min(max(16, max_len + 4), 60)

    # Excel table
    end_col = len(headers)
    ref = f"A{header_row}:{get_column_letter(end_col)}{end_row}"
    table_name = "tblDataInput"

    try:
        ws.tables.pop(table_name, None)
    except Exception:
        pass

    tab = Table(displayName=table_name, ref=ref)
    tab.tableStyleInfo = _build_standard_table_style()
    ws.add_table(tab)

    # Occupancy dropdown + code lookup
    add_occupancy_dropdown_and_code_formula(
        wb,
        header_row=header_row,
        start_row=start_row,
        n_rows=data_rows
    )

    _apply_group_percent_cap_validation(
        ws,
        header_row=header_row,
        start_row=start_row,
        end_row=end_row,
        value_header="Occupancy %",
        key_headers=["Location Name", "Building Name", "Section Name"],
        error_title="Occupancy Total Over 100%",
        error_message="The total Occupancy % for a Location/Building/Section group cannot exceed 100.",
    )
    _apply_group_percent_cap_validation(
        ws,
        header_row=header_row,
        start_row=start_row,
        end_row=end_row,
        value_header="Construction %",
        key_headers=["Location Name", "Building Name", "Section Name"],
        error_title="Construction Total Over 100%",
        error_message="The total Construction % for a Location/Building/Section group cannot exceed 100.",
    )




# --------------------------------------------------------------------------------------
# NEW: Takeoff_Input Tab UI 
# --------------------------------------------------------------------------------------
def _upsert_defined_name(wb, name: str, refers_to: str):
    """
    Create/replace a workbook-level defined name.
    `refers_to` should NOT include a leading '=' (openpyxl will serialize correctly).
    """
    # remove existing (if any)
    try:
        del wb.defined_names[name]
    except Exception:
        pass
    wb.defined_names.add(DefinedName(name=name, attr_text=refers_to))


def add_takeoff_ui(wb, *, takeoff_rows: int = 5000):
    # -----------------------------
    # Lookups_UOMs (simple list)
    # -----------------------------
    if "Lookups_UOMs" in wb.sheetnames:
        del wb["Lookups_UOMs"]
    ws_uom = wb.create_sheet("Lookups_UOMs")
    uoms = ["SF","LF","EA"]
    ws_uom.append(["UOM"])
    for u in uoms:
        ws_uom.append([u])
    _make_table(ws_uom, "tbl_UOMs")
    _upsert_defined_name(wb, "NR_UOMs", "tbl_UOMs[UOM]")

    # -----------------------------
    # Meta (optional)
    # -----------------------------
    
    if "Meta" in wb.sheetnames:
        del wb["Meta"]
    ws_meta = wb.create_sheet("Meta")
    ws_meta.append(["Key","Value"])
    ws_meta.append(["TemplateVersion","1.0"])
    ws_meta.append(["GeneratedAt", datetime.now().isoformat(timespec="seconds")])
    ws_meta.append(["CompanyId", COMPANY_ID])
    ws_meta.append(["OneBuildingPerWorkbook","TRUE"])
    _make_table(ws_meta, "tbl_Meta")

    # -----------------------------
    # Takeoff_Input
    # -----------------------------
    if "Takeoff_Input" in wb.sheetnames:
        del wb["Takeoff_Input"]
    ws = wb.create_sheet("Takeoff_Input")

    # Visible columns (A..K)
    headers = [
        "Location",
        "Building",
        "Section",
        "Category",
        "Material",
        "Quantity",
        "UOM",
        "PctOfCategory",
        "Notes",
        "GroupId",
        "ItemId",
    ]
    ws.append(headers)

    # Create/replace the Excel table over the visible columns (A..K)
    table_name = "tblTakeoff"
    end_col = 11
    end_row = takeoff_rows + 1
    ref = f"A1:{get_column_letter(end_col)}{end_row}"

    # IMPORTANT: table names must be unique across the entire workbook
    #_remove_table_by_name(wb, table_name)

    tab = Table(displayName=table_name, ref=ref)
    ws.add_table(tab)
    tab.tableStyleInfo = _build_standard_table_style()

    # Freeze header row
    ws.freeze_panes = "A2"
    _format_header_row(ws, 1, 1, end_col)

    groupid_col = 10  # J
    itemid_col = 11   # K

    editable_cols = [1, 2, 3, 4, 5, 6, 7, 9]
    calculated_cols = [8, 10, 11]
    for col in editable_cols:
        _fill_range(
            ws,
            start_row=2,
            end_row=end_row,
            start_col=col,
            end_col=col,
            fill=INPUT_FILL,
            wrap_text=(col == 9),
        )
    for col in calculated_cols:
        _fill_range(
            ws,
            start_row=2,
            end_row=end_row,
            start_col=col,
            end_col=col,
            fill=CALCULATED_FILL,
        )

    # --- Named range for categories sourced from Manifest table ---
    # Assumes you already created tbl_Manifest with a column named GroupDescription that contains GroupDisplay labels
    _upsert_defined_name(wb, "NR_Takeoff_Categories", "tbl_Manifest[GroupDescription]")

    # -----------------------------
    # Data Validations (apply as ranges)
    # -----------------------------

    # Category dropdown (Column D)
    dv_cat = DataValidation(type="list", formula1="=NR_Takeoff_Categories", allow_blank=True)
    ws.add_data_validation(dv_cat)
    dv_cat.add(f"$D$2:$D${end_row}")

    # UOM dropdown (Column G)
    dv_uom = DataValidation(type="list", formula1="=NR_UOMs", allow_blank=True)
    ws.add_data_validation(dv_uom)
    dv_uom.add(f"$G$2:$G${end_row}")

    # Material dropdown (Column E) depends on visible GroupId in J -> NR_G{gid}_ItemDescription
    # (You already create NR_G{gid}_ItemDescription in export_material_groups_to_excel when each tbl_G{gid}_Materials is created.)
    dv_mat = DataValidation(
        type="list",
        formula1='=INDIRECT("NR_G"&$J2&"_ItemDescription")',
        allow_blank=True
    )
    ws.add_data_validation(dv_mat)
    dv_mat.add(f"$E$2:$E${end_row}")

    # Quantity numeric (Column F) - basic numeric validation (non-negative)
    dv_qty = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    ws.add_data_validation(dv_qty)
    dv_qty.add(f"$F$2:$F${end_row}")

    # -----------------------------
    # Formulas down the rows
    # -----------------------------
    # ItemId formula uses Lookups_Materials table (tbl_Materials) created elsewhere.
    # GroupId uses Manifest (tbl_Manifest) lookup from Category.
    # PctOfCategory uses SUMIFS within same Location+Building+Section+Category.
    for r in range(2, end_row + 1):
        # GroupId (J) from Category (D): Manifest GroupDescription -> GroupId
        ws.cell(row=r, column=groupid_col).value = (
            f'=IF($D{r}="","",IFERROR(_xlfn.XLOOKUP($D{r},tbl_Manifest[GroupDescription],tbl_Manifest[GroupId],""),""))'
        )

        # ItemId (K) from GroupId (J) + Material (E)
        ws.cell(row=r, column=itemid_col).value = (
            f'=IF(OR($E{r}="",$J{r}=""),"",IFERROR(_xlfn.XLOOKUP($J{r}&"|"&$E{r},tbl_Materials[LookupKey],tbl_Materials[ItemId],""),""))'
        )

        # PctOfCategory (H): Quantity / SUMIFS(...) within same Location+Building+Section+Category
        # No '@' usage; relies on structured refs from the tblTakeoff row context.
        ws.cell(row=r, column=8).value = (
            '=IF([Quantity]="","",'
            'IFERROR('
            '[Quantity]/'
            'SUMIFS('
            'tblTakeoff[Quantity],'
            'tblTakeoff[Location],[Location],'
            'tblTakeoff[Building],[Building],'
            'tblTakeoff[Section],[Section],'
            'tblTakeoff[Category],[Category]'
            ')'
            ',"")'
            ')'
        )

        # Format PctOfCategory (H) as 00.00%
        ws.cell(row=r, column=8).number_format = "0.00%"

    # -----------------------------
    # Column widths (explicit, stable)
    # -----------------------------
    ws.column_dimensions["A"].width = 20  # Location
    ws.column_dimensions["B"].width = 18  # Building
    ws.column_dimensions["C"].width = 18  # Section
    ws.column_dimensions["D"].width = 28  # Category
    ws.column_dimensions["E"].width = 36  # Material
    ws.column_dimensions["F"].width = 14  # Quantity
    ws.column_dimensions["G"].width = 10  # UOM
    ws.column_dimensions["H"].width = 16  # PctOfCategory
    ws.column_dimensions["I"].width = 28  # Notes
    ws.column_dimensions["J"].width = 12  # GroupId
    ws.column_dimensions["K"].width = 12  # ItemId


def add_substructures_ui(wb, *, substructure_rows: int = 200):
    if "Lookups_SubstructureTypes" in wb.sheetnames:
        del wb["Lookups_SubstructureTypes"]
    ws_lookup = wb.create_sheet("Lookups_SubstructureTypes")
    ws_lookup.append([
        "SubstructureType",
        "AreaID",
        "RequiresBasementConstruction",
        "RequiresBasementOccupancy",
        "RequiresBasementHeight",
    ])
    for item in SUBSTRUCTURE_OPTIONS:
        ws_lookup.append([
            item["Label"],
            item["AreaID"],
            "Yes" if item["RequiresBasementConstruction"] else "No",
            "Yes" if item["RequiresBasementOccupancy"] else "No",
            "Yes" if item["RequiresBasementHeight"] else "No",
        ])
    _make_table(ws_lookup, "tbl_SubstructureTypes")
    _upsert_defined_name(wb, "NR_SubstructureTypes", "tbl_SubstructureTypes[SubstructureType]")

    if "Substructures_Input" in wb.sheetnames:
        del wb["Substructures_Input"]
    ws = wb.create_sheet("Substructures_Input")

    headers = [
        "Location",
        "Building",
        "Section",
        "Substructure Type",
        "Area SF",
        "Basement Construction Type",
        "Basement Finish Occupancy Description",
        "Basement Finish Occupancy Code",
        "Basement Depth or Story Height",
        "Notes",
    ]
    ws.append(headers)

    end_col = len(headers)
    end_row = substructure_rows + 1
    tab = Table(displayName="tblSubstructures", ref=f"A1:{get_column_letter(end_col)}{end_row}")
    ws.add_table(tab)
    tab.tableStyleInfo = _build_standard_table_style()

    ws.freeze_panes = "A2"
    _format_header_row(ws, 1, 1, end_col)

    for col in range(1, end_col + 1):
        _fill_range(
            ws,
            start_row=2,
            end_row=end_row,
            start_col=col,
            end_col=col,
            fill=INPUT_FILL,
            wrap_text=(col == 9),
        )

    dv_type = DataValidation(type="list", formula1="=NR_SubstructureTypes", allow_blank=True)
    ws.add_data_validation(dv_type)
    dv_type.add(f"$D$2:$D${end_row}")

    dv_area = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    ws.add_data_validation(dv_area)
    dv_area.add(f"$E$2:$E${end_row}")

    dv_bmt_const = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1", allow_blank=True)
    ws.add_data_validation(dv_bmt_const)
    dv_bmt_const.add(f"$F$2:$F${end_row}")

    if "Lookups_Occupancies" in wb.sheetnames:
        _upsert_defined_name(wb, "NR_OccupancyDescriptions", "tbl_Occupancies[Description]")
        dv_bmt_occ_desc = DataValidation(type="list", formula1="=NR_OccupancyDescriptions", allow_blank=True)
        ws.add_data_validation(dv_bmt_occ_desc)
        dv_bmt_occ_desc.add(f"$G$2:$G${end_row}")

        _upsert_defined_name(wb, "NR_OccupancyCodes", "tbl_Occupancies[Code]")
        dv_bmt_occ = DataValidation(type="list", formula1="=NR_OccupancyCodes", allow_blank=True)
        ws.add_data_validation(dv_bmt_occ)
        dv_bmt_occ.add(f"$H$2:$H${end_row}")
    else:
        dv_bmt_occ = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1", allow_blank=True)
        ws.add_data_validation(dv_bmt_occ)
        dv_bmt_occ.add(f"$H$2:$H${end_row}")

    dv_bmt_height = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    ws.add_data_validation(dv_bmt_height)
    dv_bmt_height.add(f"$I$2:$I${end_row}")

    if "Lookups_Occupancies" in wb.sheetnames:
        ws_occ = wb["Lookups_Occupancies"]
        occ_headers = {}
        for c in range(1, ws_occ.max_column + 1):
            val = ws_occ.cell(row=1, column=c).value
            if val:
                occ_headers[str(val).strip()] = c
        desc_col = occ_headers.get("Description")
        code_col = occ_headers.get("Code")
        if desc_col and code_col:
            desc_letter = get_column_letter(desc_col)
            code_letter = get_column_letter(code_col)
            last_occ_row = ws_occ.max_row
            for r in range(2, end_row + 1):
                ws.cell(row=r, column=8).value = (
                    f'=IF($G{r}="","",'
                    f'IFERROR(INDEX(Lookups_Occupancies!${code_letter}$2:${code_letter}${last_occ_row},'
                    f'MATCH($G{r},Lookups_Occupancies!${desc_letter}$2:${desc_letter}${last_occ_row},0)),""))'
                )

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 28
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 26
    ws.column_dimensions["G"].width = 34
    ws.column_dimensions["H"].width = 16
    ws.column_dimensions["I"].width = 24
    ws.column_dimensions["J"].width = 28

# --------------------------------------------------------------------------------------
# Master export
# --------------------------------------------------------------------------------------
def export_material_groups_to_excel(material_groups: Dict[str, Any], occs, users, out_path: str, valuation_name: str = "") -> str:
    parents_top = extract_parents(material_groups)
    id_index = build_id_index(parents_top)
    all_groups = list(iter_groups_recursive(parents_top, id_index)) or parents_top

    parent_rows: List[Dict[str, Any]] = []
    for g in all_groups:
        if not isinstance(g, dict):
            continue
        pr = {k: v for k, v in g.items() if k not in ("Materials", "SubGroups", "ParentGroup", "$id")}
        if "Description" in pr:
            pr["GroupDescription"] = pr.pop("Description")
        parent_rows.append(pr)
    gdf = pd.json_normalize(parent_rows, sep=".")
    pref_parent = ["Id", "ParentId", "GroupDescription", "BuildingType", "MinValue", "MaxValue", "Type", "DisplayIndex"]
    gdf = gdf[[c for c in pref_parent if c in gdf.columns] + [c for c in gdf.columns if c not in pref_parent]]
    gdf = gdf.drop_duplicates(subset=["Id"]).reset_index(drop=True)
    gdf = gdf.rename(columns={"Id": "GroupId"})

    # --- NEW: Disambiguate duplicate GroupDescription values (GroupDisplay) ---
    if not gdf.empty:
        # Build lookup of GroupDescription by GroupId
        desc_by_id = (
            gdf.set_index("GroupId")["GroupDescription"]
            .astype(str)
            .to_dict()
        )

        def _parent_desc(pid):
            try:
                if pd.isna(pid):
                    return ""
            except Exception:
                pass
            try:
                return str(desc_by_id.get(int(pid), "") or "")
            except Exception:
                return ""

        gdf["ParentDescription"] = gdf["ParentId"].apply(_parent_desc)

        # GroupDescription duplicates?
        dup_mask = gdf["GroupDescription"].astype(str).duplicated(keep=False)

        # Default: display = raw description
        gdf["GroupDisplay"] = gdf["GroupDescription"].astype(str)

        # If duplicate: append parent description
        gdf.loc[dup_mask, "GroupDisplay"] = (
            gdf.loc[dup_mask, "GroupDescription"].astype(str).str.strip()
            + " - "
            + gdf.loc[dup_mask, "ParentDescription"].astype(str).str.strip()
        )

        # Final safety: if still not unique, append GroupId
        still_dup = gdf["GroupDisplay"].duplicated(keep=False)
        gdf.loc[still_dup, "GroupDisplay"] = (
            gdf.loc[still_dup, "GroupDisplay"].astype(str).str.strip()
            + " (G"
            + gdf.loc[still_dup, "GroupId"].astype(str)
            + ")"
        )

    material_rows: List[Dict[str, Any]] = []
    for g in all_groups:
        if not isinstance(g, dict):
            continue
        group_id = g.get("Id")
        group_desc = g.get("Description")
        mats = g.get("Materials") or []
        if isinstance(mats, str):
            try:
                mats = json.loads(mats)
            except Exception:
                mats = []
        if not isinstance(mats, list):
            continue
        for m in mats:
            if not isinstance(m, dict):
                continue
            mc = dict(m)
            actual_group_id = mc.get("GroupId", group_id)
            mc["GroupId"] = actual_group_id
            if "Desription" in mc and "Description" not in mc:
                mc["Description"] = mc.pop("Desription")
            if isinstance(mc.get("Group"), dict) and "$ref" in mc["Group"]:
                mc["GroupRef"] = mc["Group"]["$ref"]
            mc.pop("Group", None)
            mc.pop("$id", None)
            mc["GroupDescription"] = group_desc
            material_rows.append(mc)

    mdf = pd.json_normalize(material_rows, sep=".")
    if not mdf.empty:
        pref_child = ["Id", "GroupId", "GroupDescription", "Description", "LookupKey", "ReportDescription",
                      "DisplayIndex", "CalculationIndex", "ExtendedType", "GroupRef"]
        mdf = mdf[[c for c in pref_child if c in mdf.columns] + [c for c in mdf.columns if c not in pref_child]]
        mdf = mdf.rename(columns={"Id": "ItemId", "Description": "ItemDescription"})
        if "GroupId" in mdf.columns and "GroupId" in gdf.columns and "GroupDescription" in gdf.columns:
            group_desc_lookup = (
                gdf[["GroupId", "GroupDescription"]]
                .drop_duplicates(subset=["GroupId"])
                .set_index("GroupId")["GroupDescription"]
                .to_dict()
            )
            mdf["GroupDescription"] = mdf["GroupId"].map(group_desc_lookup).fillna(mdf["GroupDescription"])
        mdf["LookupKey"] = (
            mdf["GroupId"].astype(str).str.strip()
            + "|"
            + mdf["ItemDescription"].astype(str).str.strip()
        )
        mdf = mdf.drop_duplicates(subset=["GroupId", "ItemId"]).reset_index(drop=True)
    else:
        mdf = pd.DataFrame(columns=["ItemId","GroupId","GroupDescription","ItemDescription","LookupKey",
                                    "ReportDescription","DisplayIndex","CalculationIndex","ExtendedType","GroupRef"])

    material_count_by_group = mdf.groupby("GroupId").size().to_dict() if not mdf.empty else {}

    occ_group_rows, occ_rows = flatten_occupancy_groups(occs)

    ogdf = pd.DataFrame(occ_group_rows, columns=[
        "OccupancyGroupId", "OccupancyGroupDescription", "BuildingType"
    ])
    odf = pd.DataFrame(occ_rows, columns=[
        "OccupancyGroupId", "BuildingType", "Code", "Description", "Category", "SubCategoryId",
        "StoryHeight", "BasementDepth", "IsHidden"
    ])

    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        gdf.to_excel(xw, index=False, sheet_name="Lookups_MaterialGroups")
        mdf.to_excel(xw, index=False, sheet_name="Lookups_Materials")
        pd.DataFrame(columns=["SheetName","GroupId","ParentId","GroupDescription","Mode",
                              "MinValue","MaxValue","HasMaterials","MaterialCount","ValueType","ValueSource"]).to_excel(
            xw, index=False, sheet_name="Manifest"
        )
        ogdf.to_excel(xw, index=False, sheet_name="Lookups_OccupancyGroups")
        odf.to_excel(xw, index=False, sheet_name="Lookups_Occupancies")
    
    wb = load_workbook(out_path)                              
    
    # --- NEW: Occupancies ---
    
    _make_table(wb["Lookups_OccupancyGroups"], "tbl_OccupancyGroups")
    _make_table(wb["Lookups_Occupancies"], "tbl_Occupancies")
    _make_table(wb["Lookups_MaterialGroups"], "tbl_MaterialGroups")
    _make_table(wb["Lookups_Materials"], "tbl_Materials")

    count_by_group = mdf.groupby("GroupId").size().to_dict() if not mdf.empty else {}
    manifest_rows = []
    for _, grow in gdf.iterrows():
        gid = int(grow["GroupId"])
        gdesc = str(grow.get("GroupDescription", "") or "")
        gdisp = str(grow.get("GroupDisplay", gdesc) or gdesc)
        parent_id = grow.get("ParentId")
        mat_count = int(count_by_group.get(gid, 0))
        has_mats = mat_count > 0

        if has_mats:
            short = "".join(ch for ch in gdesc if ch.isalnum() or ch in " _-")[:20] or f"G{gid}"
            sheet_name = _sanitize_sheet_name(f"G{gid}_{short}")
            if sheet_name in wb.sheetnames:
                del wb[sheet_name]
            ws = wb.create_sheet(title=sheet_name)
            sub = mdf[mdf["GroupId"] == gid].copy()

            # --- NEW: sort by DisplayIndex if present ---
            if "DisplayIndex" in sub.columns:
                # Coerce to numeric so sorting behaves correctly
                sub["DisplayIndex"] = pd.to_numeric(sub["DisplayIndex"], errors="coerce")
                sub = sub.sort_values(by=["DisplayIndex", "ItemDescription"], na_position="last")
            else:
                sub = sub.sort_values(by=["ItemDescription"])

            ws.append(list(sub.columns))
            for row in sub.itertuples(index=False, name=None):
                ws.append(list(row))
            _make_table(ws, f"tbl_G{gid}_Materials")
            
            dn = DefinedName(
                name=f"NR_G{gid}_ItemDescription",
                attr_text=f"tbl_G{gid}_Materials[ItemDescription]"
            )
            wb.defined_names.add(dn)

            gtype = int(grow["Type"]) if ("Type" in grow.index and pd.notna(grow["Type"])) else 2
            value_source = "PctOfCategory" if gtype == 0 else "Quantity"
            gtype = max(0, min(2, gtype))

            manifest_rows.append({
                "SheetName": sheet_name,
                "GroupId": gid,
                "ParentId": parent_id,
                "GroupDescription": gdisp,
                "Mode": "Materials",
                "MinValue": None,
                "MaxValue": None,
                "HasMaterials": True,
                "MaterialCount": mat_count,
                "ValueType": gtype,
                "ValueSource": value_source,
            })

        else:
            short = "".join(ch for ch in gdesc if ch.isalnum() or ch in " _-")[:20] or f"G{gid}"
            sheet_name = _sanitize_sheet_name(f"G{gid}_{short}_Input")
            if sheet_name in wb.sheetnames:
                del wb[sheet_name]
            ws = wb.create_sheet(title=sheet_name)
            headers = ["GroupId","GroupDescription","InputType","MinValue","MaxValue","DefaultValue"]
            ws.append(headers)
            minv = grow.get("MinValue")
            maxv = grow.get("MaxValue")
            default_val = 0 if (isinstance(minv, (int, float)) and minv == 0) else (minv if isinstance(minv, (int, float)) else 0)
            ws.append([gid, gdesc, "Numeric", minv, maxv, default_val])
            _make_table(ws, f"tbl_G{gid}_Input")
            manifest_rows.append({
                "SheetName": sheet_name,
                "GroupId": gid,
                "ParentId": parent_id,
                "GroupDescription": gdisp,
                "Mode": "Numeric",
                "MinValue": minv,
                "MaxValue": maxv,
                "HasMaterials": False,
                "MaterialCount": 0,
                "ValueType": gtype,
                "ValueSource": value_source,
            })



    ws_manifest = wb["Manifest"]
    for row in ws_manifest["A2":f"{get_column_letter(ws_manifest.max_column)}{ws_manifest.max_row}"]:
        for cell in row:
            cell.value = None
    headers = ["SheetName","GroupId","ParentId","GroupDescription","Mode","MinValue","MaxValue","HasMaterials","MaterialCount","ValueType","ValueSource"]
    if ws_manifest.max_row == 1 and (ws_manifest["A1"].value or "SheetName") != "SheetName":
        ws_manifest.append(headers)
    for r in manifest_rows:
        ws_manifest.append([r[h] for h in headers])
    _make_table(ws_manifest, "tbl_Manifest")

    build_data_input_sheet(wb, gdf, mdf, DATA_INPUT_SPEC, material_count_by_group, data_rows=200)
    add_substructures_ui(wb, substructure_rows=300)
    add_takeoff_ui(wb, takeoff_rows=1000)
    write_users_sheet(wb, users)
    add_intro_sheet(wb, workflow="full", valuation_name=valuation_name)
    add_instructions_sheet(wb, workflow="full")
    _order_tabs(wb)

    _hide_internal_sheets(wb)

    if "Intro" in wb.sheetnames and valuation_name:
        wb["Intro"]["B2"] = valuation_name


    wb.save(out_path)
    return out_path

def export_bulk_sections_workbook(material_groups, occs, users, out_path: str, valuation_name: str = "") -> str:
    occ_group_rows, occ_rows = flatten_occupancy_groups(occs)

    ogdf = pd.DataFrame(occ_group_rows, columns=[
        "OccupancyGroupId",
        "OccupancyGroupDescription",
        "BuildingType"
    ])

    odf = pd.DataFrame(occ_rows, columns=[
        "OccupancyGroupId",
        "BuildingType",
        "Code",
        "Description",
        "Category",
        "SubCategoryId",
        "StoryHeight",
        "BasementDepth",
        "IsHidden"
    ])

    # First write the base workbook with pandas
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        ogdf.to_excel(xw, index=False, sheet_name="Lookups_OccupancyGroups")
        odf.to_excel(xw, index=False, sheet_name="Lookups_Occupancies")

    # Then reopen with openpyxl and continue building
    wb = load_workbook(out_path)

    _make_table(wb["Lookups_OccupancyGroups"], "tbl_OccupancyGroups")
    _make_table(wb["Lookups_Occupancies"], "tbl_Occupancies")

    write_users_sheet(wb, users)
    add_intro_sheet(wb, workflow="bulk", valuation_name=valuation_name)
    add_instructions_sheet(wb, workflow="bulk")
    build_bulk_sections_sheet(wb, BULK_SECTIONS_SPEC, data_rows=200)
    add_substructures_ui(wb, substructure_rows=300)

    _order_tabs(wb)
    _hide_internal_sheets_bulk(wb)

    if "Intro" in wb.sheetnames and valuation_name:
        wb["Intro"]["B2"] = valuation_name


    wb.save(out_path)
    return out_path

def import_valuation_to_workbook(
    token: str,
    mats: Dict[str, Any],
    occs,
    users,
    valuation_id: str,
    out_path: str,
    valuation_name_override: str = "",
) -> str:

    valuation_resp = get_valuation(token, valuation_id)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    raw_path = build_debug_json_path(
        f"getvaluation_response_{valuation_id}_{stamp}.json",
        out_path=out_path,
    )

    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(valuation_resp, f, indent=2)

    valuation = valuation_resp["Valuation"]
    valuation_name = valuation_name_override or str(valuation.get("ValuationNumber", "") or "")


    # Build the normal full workbook shell first
    export_material_groups_to_excel(
        mats, occs, users, out_path, valuation_name
    )

    # Reopen and populate editable tabs
    wb = load_workbook(out_path)
    populate_workbook_from_valuation(wb, valuation)
    
    
    wb.save(out_path)
    return out_path


def import_valuation_by_policy_number_to_workbook(
    token: str,
    mats: Dict[str, Any],
    occs,
    users,
    policy_number: str,
    out_path: str,
    valuation_name_override: str = "",
) -> str:
    valuation_resp = get_valuation_by_policy_number(token, policy_number)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    raw_path = build_debug_json_path(
        f"getvaluationbypolicynumber_response_{policy_number}_{stamp}.json",
        out_path=out_path,
    )

    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(valuation_resp, f, indent=2)

    valuation = valuation_resp["Valuation"]
    valuation_name = valuation_name_override or str(valuation.get("ValuationNumber", "") or policy_number)

    export_material_groups_to_excel(
        mats, occs, users, out_path, valuation_name
    )

    wb = load_workbook(out_path)
    populate_workbook_from_valuation(wb, valuation)
    wb.save(out_path)
    return out_path


def populate_workbook_from_valuation(wb, valuation: Dict[str, Any]) -> None:
    _populate_intro_from_valuation(wb, valuation)
    _populate_data_input_from_valuation(wb, valuation)
    _populate_substructures_from_valuation(wb, valuation)
    _populate_takeoff_from_valuation(wb, valuation)


def _set_intro_value(ws, field_name: str, value: Any) -> None:
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(row=r, column=1).value or "").strip() == field_name:
            ws.cell(row=r, column=2, value=value)
            return


def _populate_intro_from_valuation(wb, valuation: Dict[str, Any]) -> None:
    if "Intro" not in wb.sheetnames:
        return

    ws = wb["Intro"]

    valuation_name = valuation.get("ValuationNumber", "")
    effective_date = valuation.get("EffectiveDate", "")
    assigned_user = valuation.get("AssignedUser", "")
    value_basis = valuation.get("ValueBasis", 1)

    # Trim datetime strings to yyyy-mm-dd for Excel display consistency
    if isinstance(effective_date, str) and "T" in effective_date:
        effective_date = effective_date.split("T", 1)[0]

    _set_intro_value(ws, "Valuation Name", valuation_name)
    _set_intro_value(ws, "Assigned User", assigned_user)
    _set_intro_value(ws, "Valuation Date", effective_date)
    _set_intro_value(ws, "Value Basis", value_basis)


def _flatten_data_input_rows_from_valuation(valuation: Dict[str, Any]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []

    for loc_idx, loc in enumerate(valuation.get("Locations") or []):
        loc_name = loc.get("Name", "")
        addr = loc.get("Address") or {}

        line1 = addr.get("Line1", "")
        city = addr.get("City", "")
        state = addr.get("RegionCode", "")
        postal = addr.get("PostalCode", "")
        country = addr.get("CountryCode", "")

        is_hq_raw = loc.get("IsHeadquarters")
        if is_hq_raw is None:
            is_hq_raw = (loc_idx == 0)

        hq_value = "Yes" if bool(is_hq_raw) else "No"

        for bldg in loc.get("Buildings") or []:
            bldg_name = bldg.get("Name", "")
            bldg_type = bldg.get("Type", "")

            for sec in bldg.get("Sections") or []:
                sec_name = sec.get("Name", "")
                stories = sec.get("Stories", "")
                gfa = sec.get("GrossFloorArea", "")
                year_built = sec.get("YearBuilt", "")
                cq = sec.get("ConstructionQualityCode", "")
                architect = sec.get("Architect", "")
                op = sec.get("OverheadAndProfit", "")
                shape_code = sec.get("ShapeCode", "")
                gross_perimeter = sec.get("GrossPerimeter", "")

                occupancies = ((sec.get("Occupancies") or {}).get("Occupancies")) or []
                if not occupancies:
                    occupancies = [{}]

                construction_types = ((sec.get("ConstructionTypes") or {}).get("ConstructionTypes")) or []
                if not construction_types:
                    construction_types = [{}]

                for occ in occupancies:
                    for ct in construction_types:
                        rows.append({
                            "Location Name": loc_name,
                            "Building Name": bldg_name,
                            "Section Name": sec_name,
                            "Address": line1,
                            "City": city,
                            "State": state,
                            "Post Code": postal,
                            "Country": country,
                            "HQ": hq_value,
                            "Headquarters": hq_value,
                            "Building Type": bldg_type,
                            "# Stories": stories,
                            "Stories": stories,
                            "Gross SF": gfa,
                            "Gross Square Feet": gfa,
                            "GrossFloorArea": gfa,
                            "Year Built": year_built,
                            "Construction Quality": cq,
                            "Architect": architect,
                            "OverheadAndProfit": op,
                            "Calculated Shape": shape_code,
                            "Measured Perimeter": gross_perimeter,
                            "Construction Type": ct.get("ConstructionCode", ""),
                            "Construction %": ct.get("Percent", ""),
                            "Occupancy Code": occ.get("Code", ""),
                            "Occupancy %": occ.get("Percent", ""),
                            "Story Height": occ.get("Height", ""),
                        })

    return rows


def _populate_data_input_from_valuation(wb, valuation: Dict[str, Any]) -> None:
    if "Data_Input" not in wb.sheetnames:
        return

    ws = wb["Data_Input"]
    header_row = 2
    start_row = 3

    headers = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
    col_idx = {
        str(h).strip(): i + 1
        for i, h in enumerate(headers)
        if h is not None and str(h).strip() != ""
    }

    rows = _flatten_data_input_rows_from_valuation(valuation)

    # Build Occupancy Code -> Description lookup from Lookups_Occupancies
    occ_desc_by_code: Dict[int, str] = {}
    if "Lookups_Occupancies" in wb.sheetnames:
        ws_occ = wb["Lookups_Occupancies"]
        occ_headers = [ws_occ.cell(row=1, column=c).value for c in range(1, ws_occ.max_column + 1)]
        occ_col_idx = {
            str(h).strip(): i + 1
            for i, h in enumerate(occ_headers)
            if h is not None and str(h).strip() != ""
        }

        code_col = occ_col_idx.get("Code")
        desc_col = occ_col_idx.get("Description")

        if code_col and desc_col:
            for r in range(2, ws_occ.max_row + 1):
                code = ws_occ.cell(row=r, column=code_col).value
                desc = ws_occ.cell(row=r, column=desc_col).value
                try:
                    if code not in (None, "") and desc not in (None, ""):
                        occ_desc_by_code[int(code)] = str(desc)
                except Exception:
                    pass

    # Clear existing input body values only
    for r in range(start_row, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(row=r, column=c).value = None

    # Write imported rows exactly as values
    for i, row_data in enumerate(rows, start=start_row):
        occ_code_raw = row_data.get("Occupancy Code", None)
        try:
            occ_code_int = int(occ_code_raw) if occ_code_raw not in (None, "") else None
        except Exception:
            occ_code_int = None

        if occ_code_int is not None:
            row_data["Occupancy Description"] = occ_desc_by_code.get(occ_code_int, "")

        for key, val in row_data.items():
            if key in col_idx:
                ws.cell(row=i, column=col_idx[key], value=val)

    # Restore occupancy dropdown/code formulas ONLY below imported rows
    first_blank_row = start_row + len(rows)
    last_row = ws.max_row

    if first_blank_row <= last_row:
        add_occupancy_dropdown_and_code_formula(
            wb,
            target_sheet_name="Data_Input",
            header_row=header_row,
            start_row=first_blank_row,
            n_rows=(last_row - first_blank_row + 1),
        )


def _flatten_takeoff_rows_from_valuation(
    valuation: Dict[str, Any],
    group_desc_by_id: Dict[int, str],
    group_value_source_by_id: Dict[int, str],
    item_desc_by_key: Dict[tuple[int, int], str],
) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []

    for loc in valuation.get("Locations") or []:
        loc_name = loc.get("Name", "")

        for bldg in loc.get("Buildings") or []:
            bldg_name = bldg.get("Name", "")

            for sec in bldg.get("Sections") or []:
                sec_name = sec.get("Name", "")

                for mat in sec.get("Materials") or []:
                    group_id = mat.get("GroupID", "")
                    item_id = mat.get("ItemID", "")
                    raw_value = mat.get("Value", "")

                    try:
                        group_id_int = int(group_id)
                    except Exception:
                        group_id_int = None

                    try:
                        item_id_int = int(item_id)
                    except Exception:
                        item_id_int = None

                    try:
                        value_num = float(raw_value)
                    except Exception:
                        value_num = None

                    category_desc = ""
                    material_desc = ""
                    value_source = ""

                    if group_id_int is not None:
                        category_desc = group_desc_by_id.get(group_id_int, str(group_id))
                        value_source = str(group_value_source_by_id.get(group_id_int, "") or "")

                    if group_id_int is not None and item_id_int is not None:
                        material_desc = item_desc_by_key.get((group_id_int, item_id_int), str(item_id))
                    else:
                        material_desc = str(item_id)

                    quantity = ""
                    pct_of_category = ""

                    if value_source == "PctOfCategory":
                        # Stored API value is whole-percent style, e.g. 65 => 65%
                        if value_num is not None:
                            pct_of_category = value_num / 100.0
                        quantity = ""
                    else:
                        if value_num is not None:
                            quantity = value_num
                        pct_of_category = 1.0

                    rows.append({
                        "Location": loc_name,
                        "Building": bldg_name,
                        "Section": sec_name,
                        "Category": category_desc,
                        "Material": material_desc,
                        "GroupId": group_id_int if group_id_int is not None else group_id,
                        "ItemId": item_id_int if item_id_int is not None else item_id,
                        "Quantity": quantity,
                        "UOM": "",
                        "PctOfCategory": pct_of_category,
                        "Notes": f'Type={mat.get("Type", "")}; ValueType={mat.get("ValueType", "")}',
                        "_ValueSource": value_source,
                    })

    return rows


def _flatten_substructure_rows_from_valuation(valuation: Dict[str, Any]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []

    for loc in valuation.get("Locations") or []:
        loc_name = loc.get("Name", "")

        for bldg in loc.get("Buildings") or []:
            bldg_name = bldg.get("Name", "")

            for sec in bldg.get("Sections") or []:
                sec_name = sec.get("Name", "")
                basement_construction_code = sec.get("BasementConstructionCode", "")
                basement_finish_occupancy_code = sec.get("BasementFinishOccupancyCode", "")
                basement_depth_or_story_height = sec.get("BasementDepthOrStoryHeight", "")

                for area_entry in sec.get("SectionSubstructureAreas") or []:
                    area_id = area_entry.get("AreaID")
                    label = SUBSTRUCTURE_AREA_ID_TO_LABEL.get(area_id)
                    if not label:
                        continue

                    row = {
                        "Location": loc_name,
                        "Building": bldg_name,
                        "Section": sec_name,
                        "Substructure Type": label,
                        "Area SF": area_entry.get("Area", ""),
                        "Basement Construction Type": "",
                        "Basement Finish Occupancy Description": "",
                        "Basement Finish Occupancy Code": "",
                        "Basement Depth or Story Height": "",
                        "Notes": "",
                    }

                    if label in ("Finished Basement", "Unfinished Basement"):
                        row["Basement Construction Type"] = basement_construction_code
                        row["Basement Depth or Story Height"] = basement_depth_or_story_height
                        if label == "Finished Basement":
                            row["Basement Finish Occupancy Code"] = basement_finish_occupancy_code

                    rows.append(row)

    return rows


def _populate_substructures_from_valuation(wb, valuation: Dict[str, Any]) -> None:
    if "Substructures_Input" not in wb.sheetnames:
        return

    ws = wb["Substructures_Input"]
    header_row = 1
    start_row = 2

    headers = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
    col_idx = {
        str(h).strip(): i + 1
        for i, h in enumerate(headers)
        if h is not None and str(h).strip() != ""
    }

    rows = _flatten_substructure_rows_from_valuation(valuation)

    occ_desc_by_code: Dict[int, str] = {}
    if "Lookups_Occupancies" in wb.sheetnames:
        ws_occ = wb["Lookups_Occupancies"]
        occ_headers = [ws_occ.cell(row=1, column=c).value for c in range(1, ws_occ.max_column + 1)]
        occ_col_idx = {
            str(h).strip(): i + 1
            for i, h in enumerate(occ_headers)
            if h is not None and str(h).strip() != ""
        }

        code_col = occ_col_idx.get("Code") or occ_col_idx.get("OccupancyCode")
        desc_col = occ_col_idx.get("Description") or occ_col_idx.get("OccupancyDescription")

        if code_col and desc_col:
            for r in range(2, ws_occ.max_row + 1):
                code = ws_occ.cell(row=r, column=code_col).value
                desc = ws_occ.cell(row=r, column=desc_col).value
                try:
                    if code not in (None, "") and desc not in (None, ""):
                        occ_desc_by_code[int(code)] = str(desc)
                except Exception:
                    pass

    for r in range(start_row, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            ws.cell(row=r, column=c).value = None

    for i, row_data in enumerate(rows, start=start_row):
        occ_code_raw = row_data.get("Basement Finish Occupancy Code", None)
        try:
            occ_code_int = int(occ_code_raw) if occ_code_raw not in (None, "") else None
        except Exception:
            occ_code_int = None

        if occ_code_int is not None:
            row_data["Basement Finish Occupancy Description"] = occ_desc_by_code.get(occ_code_int, "")

        for key, val in row_data.items():
            if key in col_idx:
                ws.cell(row=i, column=col_idx[key], value=val)


def _populate_takeoff_from_valuation(wb, valuation: Dict[str, Any]) -> None:
    if "Takeoff_Input" not in wb.sheetnames:
        return

    ws = wb["Takeoff_Input"]
    header_row = 1
    start_row = 2

    headers = [ws.cell(row=header_row, column=c).value for c in range(1, ws.max_column + 1)]
    col_idx = {
        str(h).strip(): i + 1
        for i, h in enumerate(headers)
        if h is not None and str(h).strip() != ""
    }

    # Build GroupId -> GroupDescription / ValueSource lookup from Manifest
    group_desc_by_id: Dict[int, str] = {}
    group_value_source_by_id: Dict[int, str] = {}

    if "Manifest" in wb.sheetnames:
        ws_manifest = wb["Manifest"]
        manifest_headers = [ws_manifest.cell(row=1, column=c).value for c in range(1, ws_manifest.max_column + 1)]
        manifest_col_idx = {
            str(h).strip(): i + 1
            for i, h in enumerate(manifest_headers)
            if h is not None and str(h).strip() != ""
        }

        gid_col = manifest_col_idx.get("GroupId")
        gdesc_col = manifest_col_idx.get("GroupDescription")
        vsrc_col = manifest_col_idx.get("ValueSource")

        if gid_col and gdesc_col:
            for r in range(2, ws_manifest.max_row + 1):
                gid = ws_manifest.cell(row=r, column=gid_col).value
                gdesc = ws_manifest.cell(row=r, column=gdesc_col).value
                vsrc = ws_manifest.cell(row=r, column=vsrc_col).value if vsrc_col else ""

                try:
                    if gid is not None:
                        gid_int = int(gid)
                        if gdesc not in (None, ""):
                            group_desc_by_id[gid_int] = str(gdesc)
                        if vsrc not in (None, ""):
                            group_value_source_by_id[gid_int] = str(vsrc)
                except Exception:
                    pass

    # Build (GroupId, ItemId) -> ItemDescription lookup from Lookups_Materials
    item_desc_by_key: Dict[tuple[int, int], str] = {}

    if "Lookups_Materials" in wb.sheetnames:
        ws_mats = wb["Lookups_Materials"]
        mat_headers = [ws_mats.cell(row=1, column=c).value for c in range(1, ws_mats.max_column + 1)]
        mat_col_idx = {
            str(h).strip(): i + 1
            for i, h in enumerate(mat_headers)
            if h is not None and str(h).strip() != ""
        }

        gid_col = mat_col_idx.get("GroupId")
        itemid_col = mat_col_idx.get("ItemId")
        itemdesc_col = mat_col_idx.get("ItemDescription")

        if gid_col and itemid_col and itemdesc_col:
            for r in range(2, ws_mats.max_row + 1):
                gid = ws_mats.cell(row=r, column=gid_col).value
                item_id = ws_mats.cell(row=r, column=itemid_col).value
                item_desc = ws_mats.cell(row=r, column=itemdesc_col).value

                try:
                    if gid is not None and item_id is not None and item_desc not in (None, ""):
                        item_desc_by_key[(int(gid), int(item_id))] = str(item_desc)
                except Exception:
                    pass

    rows = _flatten_takeoff_rows_from_valuation(
        valuation=valuation,
        group_desc_by_id=group_desc_by_id,
        group_value_source_by_id=group_value_source_by_id,
        item_desc_by_key=item_desc_by_key,
    )

    # Clear visible body cells only (A:K)
    for r in range(start_row, ws.max_row + 1):
        for c in range(1, 12):
            ws.cell(row=r, column=c).value = None

    pct_col = col_idx.get("PctOfCategory")
    itemid_col = col_idx.get("ItemId")
    groupid_col = col_idx.get("GroupId")

    # Write imported rows exactly as values
    for i, row_data in enumerate(rows, start=start_row):
        for key, val in row_data.items():
            if key.startswith("_"):
                continue
            if key in col_idx:
                ws.cell(row=i, column=col_idx[key], value=val)

        # Preserve imported percent formatting/value behavior
        if pct_col:
            ws.cell(row=i, column=pct_col).number_format = "0.00%"

    # Restore formulas ONLY below imported rows
    first_blank_row = start_row + len(rows)
    last_row = ws.max_row

    for r in range(first_blank_row, last_row + 1):
        # Visible GroupId helper column
        if groupid_col:
            ws.cell(row=r, column=groupid_col).value = (
                f'=IF($D{r}="","",IFERROR(_xlfn.XLOOKUP($D{r},tbl_Manifest[GroupDescription],tbl_Manifest[GroupId],""),""))'
            )

        # ItemId formula
        if itemid_col and groupid_col:
            ws.cell(row=r, column=itemid_col).value = (
                f'=IF(OR($E{r}="",${get_column_letter(groupid_col)}{r}=""),"",IFERROR(_xlfn.XLOOKUP(${get_column_letter(groupid_col)}{r}&"|"&$E{r},tbl_Materials[LookupKey],tbl_Materials[ItemId],""),""))'
            )

        # PctOfCategory formula in I for blank rows
        if pct_col:
            ws.cell(row=r, column=pct_col).value = (
                '=IF([Quantity]="","",'
                'IFERROR('
                '[Quantity]/'
                'SUMIFS('
                'tblTakeoff[Quantity],'
                'tblTakeoff[Location],[Location],'
                'tblTakeoff[Building],[Building],'
                'tblTakeoff[Section],[Section],'
                'tblTakeoff[Category],[Category]'
                ')'
                ',"")'
                ')'
            )
            ws.cell(row=r, column=pct_col).number_format = "0.00%"



def resolve_valuation_id_by_number(
    token: str,
    valuation_number: str,
    from_date: str,
    to_date: str,
) -> int:
    data = get_valuations_by_date_range(
        token=token,
        from_date=from_date,
        to_date=to_date,
        include_deleted=False,
        include_expired=True,
        date_type_option=3,   # create date
    )

    vals = data.get("Valuations") or []
    target = str(valuation_number).strip().lower()

    matches = []
    for v in vals:
        num = str(v.get("Number", "") or "").strip()
        if num.lower() == target:
            matches.append(v)

    if not matches:
        raise RuntimeError(
            f"No valuation found with Number '{valuation_number}' between {from_date} and {to_date}."
        )

    if len(matches) > 1:
        lines = []
        for m in matches:
            lines.append(
                f"ID={m.get('ID')} | Number={m.get('Number')} | CreatedDate={m.get('CreatedDate')}"
            )
        raise RuntimeError(
            "Multiple valuations matched that Number. Narrow the date range.\n"
            + "\n".join(lines)
        )

    match = matches[0]
    val_id = match.get("ID")
    if not val_id:
        raise RuntimeError(
            f"Matched valuation '{valuation_number}' but no ID was returned."
        )

    return int(val_id)                

def import_valuation_by_number_to_workbook(
    token: str,
    mats: Dict[str, Any],
    occs,
    users,
    valuation_number: str,
    out_path: str,
    from_date: str,
    to_date: str,
) -> str:
    valuation_id = resolve_valuation_id_by_number(
        token=token,
        valuation_number=valuation_number,
        from_date=from_date,
        to_date=to_date,
    )
    return import_valuation_to_workbook(
        token=token,
        mats=mats,
        occs=occs,
        users=users,
        valuation_id=str(valuation_id),
        out_path=out_path,
        valuation_name_override=valuation_number,
    )

def import_valuation_by_number_and_year_to_workbook(
    token: str,
    mats: Dict[str, Any],
    occs,
    users,
    valuation_number: str,
    lookup_year: str,
    out_path: str,
) -> str:
    from_date, to_date = build_year_date_range(lookup_year)

    return import_valuation_by_number_to_workbook(
        token=token,
        mats=mats,
        occs=occs,
        users=users,
        valuation_number=valuation_number,
        out_path=out_path,
        from_date=from_date,
        to_date=to_date,
    )


def import_valuation_for_update_to_workbook(
    token: str,
    mats: Dict[str, Any],
    occs,
    users,
    valuation_number: str,
    out_path: str,
) -> str:
    return import_valuation_by_policy_number_to_workbook(
        token=token,
        mats=mats,
        occs=occs,
        users=users,
        policy_number=valuation_number,
        out_path=out_path,
        valuation_name_override=valuation_number,
    )



def build_year_date_range(year_value: Any) -> tuple[str, str]:
    try:
        year_int = int(str(year_value).strip())
    except Exception:
        raise RuntimeError(f"Invalid lookup year: {year_value!r}. Enter a 4-digit year like 2026.")

    if year_int < 2000 or year_int > 2100:
        raise RuntimeError(f"Lookup year out of expected range: {year_int}")

    from_date = f"{year_int:04d}-01-01"
    to_date = f"{year_int:04d}-12-31"
    return from_date, to_date


def main():
    ensure_output_dir()

    # Defaults for manual/dev use
    workflow = "full"
    arg3 = ""
    arg4 = ""
    arg5 = ""
    out_path = ""

    # Command line usage:
    # python CoreLogic_API_TemplateBuilder_Merged.py full         "C:\path\file.xlsx" "My Valuation Name"
    # python CoreLogic_API_TemplateBuilder_Merged.py bulk         "C:\path\file.xlsx" "My Valuation Name"
    # python CoreLogic_API_TemplateBuilder_Merged.py import       "C:\path\file.xlsx" "21511891"
    # python CoreLogic_API_TemplateBuilder_Merged.py importlookup "C:\path\file.xlsx" "test co. 31226.2"

    if len(sys.argv) >= 2:
        workflow = str(sys.argv[1]).strip().lower()

    if len(sys.argv) >= 3:
        out_path = str(sys.argv[2]).strip()

    if len(sys.argv) >= 4:
        arg3 = str(sys.argv[3]).strip()

    if len(sys.argv) >= 5:
        arg4 = str(sys.argv[4]).strip()

    if len(sys.argv) >= 6:
        arg5 = str(sys.argv[5]).strip()

    if workflow not in ("full", "bulk", "import", "importlookup"):
        raise RuntimeError(
            f"Invalid workflow '{workflow}'. Use 'full', 'bulk', 'import', or 'importlookup'."
        )

    if not out_path:
        if workflow in ("full", "bulk"):
            out_path = build_default_workbook_path(
                workflow=workflow,
                valuation_name=arg3 or OUTPUT_XLSX.replace(".xlsx", ""),
            )
        elif workflow == "import":
            out_path = build_default_workbook_path(
                workflow="import",
                valuation_name=f"Imported_{arg3}" if arg3 else "Imported_Valuation",
            )
        elif workflow == "importlookup":
            out_path = build_default_workbook_path(
                workflow="importlookup",
                valuation_name=arg3 or "Imported_Valuation",
            )

    token = get_security_token()
    mats = get_material_groups(token)
    occs = get_occupancy_groups(token)
    users = get_users(token)

    #stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    #raw_path = build_debug_json_path(
    #    f"getoccupancygroups_response_{stamp}.json",
    #    out_path=out_path,
    #)

    #with open(raw_path, "w", encoding="utf-8") as f:
    #    json.dump(occs, f, indent=2)
    #print("Wrote occupancy response:", raw_path)

    if workflow == "full":
        valuation_name = arg3
        export_material_groups_to_excel(
            mats, occs, users, out_path, valuation_name
        )

    elif workflow == "bulk":
        valuation_name = arg3
        export_bulk_sections_workbook(
            mats, occs, users, out_path, valuation_name
        )

    elif workflow == "import":
        valuation_id = arg3.strip()
        if not valuation_id:
            raise RuntimeError(
                "For 'import' workflow, provide Valuation ID as the 3rd argument."
            )

        import_valuation_to_workbook(
            token=token,
            mats=mats,
            occs=occs,
            users=users,
            valuation_id=valuation_id,
            out_path=out_path,
        )

    else:  # importlookup
        valuation_number = arg3.strip()

        if not valuation_number:
            raise RuntimeError(
                "For 'importlookup' workflow, provide valuation name as the 3rd argument."
            )

        import_valuation_for_update_to_workbook(
            token=token,
            mats=mats,
            occs=occs,
            users=users,
            valuation_number=valuation_number,
            out_path=out_path,
        )




if __name__ == "__main__":
    main()
