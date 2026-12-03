"""
CoreLogic / MSB Commercial (ExpressLync) - Step 2 (Create Valuation) + Step 3 (Write Results)

Reads the Step-1 workbook format:
- Data_Input: common section layout (row 2 headers, row 3 onward values).
- Simplified_Sections: legacy simplified section layout, accepted for compatibility.
- Takeoff_Input: optional vertical material takeoff table; detail lookups required when present.
- Substructures_Input: optional in both workflows.

Builds an AddValuation payload that matches the ExpressLync example contract:
Valuation -> Locations -> Buildings -> Sections -> Materials[].

POSTs to Valuation/AddValuation (override with MSB_ADDVALUATION_URL) and writes results
back into the SAME workbook:
- Results_Summary
- Results_Buildings
- Results_Sections
- Results_Materials_Applied
- Results_RawJSON (optional)

ENV VARS
--------
Required:
  MSB_COMPANY_ID
  MSB_LOGON
  MSB_PASSWORD
  MSB_WORKBOOK_PATH

Optional:
  MSB_TOKEN_URL          default Admin LogOnUserAndGetSecurityToken
  MSB_ADDVALUATION_URL   default Valuation/AddValuation
  MSB_QUICKLINK_URL      default Admin/GetQuickLink
  MSB_COMPANY_ALIAS      optional (ClientDisplayName)
  MSB_ASSIGNED_USER      optional (defaults to MSB_LOGON)
  MSB_DRY_RUN            "1" default; offline validation; "0" requests live submission
  MSB_ALLOW_UNVERIFIED_LOCATION_PROFILE  "1" only for an approved live test
  MSB_WRITE_RAW_JSON     "1" default; if "0", skip Results_RawJSON
  MSB_OUT_DIR            default valuation_outputs (stores request/response json files)

NOTES
-----
- ValueType is inferred primarily from Takeoff_Input UOM:
    % / pct -> 0  (Percent)
    ea / each / count -> 1 (Count)
    otherwise -> 2 (Measured quantity)
"""

from __future__ import annotations

import os
import sys
import json
import re
import math
from datetime import datetime, date
from typing import Any, Dict, List, Tuple, Optional
from collections import defaultdict

import requests
import openpyxl

COMPANY_ID = os.getenv("MSB_COMPANY_ID")
LOGON = os.getenv("MSB_LOGON")
PASSWORD = os.getenv("MSB_PASSWORD")
COMPANY_ALIAS = os.getenv("MSB_COMPANY_ALIAS", "")
ASSIGNED_USER = os.getenv("MSB_ASSIGNED_USER", "") or LOGON

ADMIN_BASE_URL = os.getenv(
    "MSB_ADMIN_BASE_URL",
    "https://celad.msbcommercial.com/Admin1.3.API.Host",
)

VALUATION_BASE_URL = os.getenv(
    "MSB_VALUATION_BASE_URL",
    "https://celad.msbcommercial.com/Valuation1.3.API.Host",
)

TOKEN_URL = os.getenv(
    "MSB_TOKEN_URL",
    f"{ADMIN_BASE_URL}/api/Security/LogOnUserAndGetSecurityToken",
)

QUICKLINK_URL = os.getenv(
    "MSB_QUICKLINK_URL",
    f"{ADMIN_BASE_URL}/api/Security/GetQuickLink",
)

GETUSERS_URL = os.getenv(
    "MSB_GETUSERS_URL",
    f"{ADMIN_BASE_URL}/api/User/GetUsers",
)

ADDVALUATION_URL = os.getenv(
    "MSB_ADDVALUATION_URL",
    f"{VALUATION_BASE_URL}/api/Valuation/AddValuation",
)

GETVALUATION_URL = os.getenv(
    "MSB_GETVALUATION_URL",
    f"{VALUATION_BASE_URL}/api/Valuation/GetValuation",
)

WORKBOOK_PATH = ""
OUT_DIR = os.getenv("MSB_OUT_DIR", "valuation_outputs")
DRY_RUN = os.getenv("MSB_DRY_RUN", "1") != "0"
WRITE_RAW_JSON = os.getenv("MSB_WRITE_RAW_JSON", "1") == "1"
DEFAULT_SUBMITTED_MATERIAL_TYPE = 1 if os.getenv("MSB_UPLOAD_MATERIAL_TYPE", "1").strip() != "0" else 0

HEADERS_JSON = {"Content-Type": "application/json", "Accept": "application/json"}

SUBSTRUCTURE_OPTIONS = [
    {"Label": "None (Remove Slab at Grade Cost)", "AreaID": 6, "RequiresBasementConstruction": False, "RequiresBasementOccupancy": False, "RequiresBasementHeight": False},
    {"Label": "Stilts, Concrete/Steel", "AreaID": 5, "RequiresBasementConstruction": False, "RequiresBasementOccupancy": False, "RequiresBasementHeight": False},
    {"Label": "Stilts, Wood", "AreaID": 4, "RequiresBasementConstruction": False, "RequiresBasementOccupancy": False, "RequiresBasementHeight": False},
    {"Label": "Crawlspace", "AreaID": 3, "RequiresBasementConstruction": False, "RequiresBasementOccupancy": False, "RequiresBasementHeight": False},
    {"Label": "Finished Basement", "AreaID": 2, "RequiresBasementConstruction": True, "RequiresBasementOccupancy": True, "RequiresBasementHeight": True},
    {"Label": "Unfinished Basement", "AreaID": 1, "RequiresBasementConstruction": True, "RequiresBasementOccupancy": False, "RequiresBasementHeight": True},
]
SUBSTRUCTURE_LABEL_MAP = {item["Label"]: item for item in SUBSTRUCTURE_OPTIONS}
BASEMENT_SUBSTRUCTURE_TYPES = {"Finished Basement", "Unfinished Basement"}

def _norm(s: Any) -> str:
    if s is None:
        return ""
    return str(s).strip()


def _to_int(v: Any, default: int = 0) -> int:
    if v is None or _norm(v) == "":
        return default
    try:
        if isinstance(v, bool):
            return int(v)
        if isinstance(v, int):
            return int(v)
        if isinstance(v, float) and v.is_integer():
            return int(v)
        return int(float(str(v).strip()))
    except Exception:
        return default


def _to_float(v: Any, default: float = 0.0) -> float:
    if v is None or _norm(v) == "":
        return default
    try:
        return float(v)
    except Exception:
        try:
            return float(str(v).strip())
        except Exception:
            return default


def _to_bool(v: Any, default: bool = False) -> bool:
    if v is None:
        return default
    if isinstance(v, bool):
        return v
    s = str(v).strip().lower()
    if s in ("yes", "true", "1", "y"):
        return True
    if s in ("no", "false", "0", "n"):
        return False
    return default


def _parse_date(v: Any) -> str:
    if v is None or _norm(v) == "":
        d = date.today()
        return f"{d.isoformat()}T00:00:00"
    if isinstance(v, datetime):
        return f"{v.date().isoformat()}T00:00:00"
    if isinstance(v, date):
        return f"{v.isoformat()}T00:00:00"
    s = str(v).strip()
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m/%d/%y"):
        try:
            d = datetime.strptime(s, fmt).date()
            return f"{d.isoformat()}T00:00:00"
        except Exception:
            pass
    if "T" in s and len(s) >= 10:
        return s
    d = date.today()
    return f"{d.isoformat()}T00:00:00"

def _ensure_exp_after_eff(eff_iso: str, exp_iso: str) -> str:
    # expects "YYYY-MM-DDT00:00:00"
    try:
        eff_date = datetime.fromisoformat(eff_iso.replace("Z","")).date()
    except Exception:
        eff_date = date.today()

    if not exp_iso:
        exp_date = eff_date.replace(year=eff_date.year + 1)
        return f"{exp_date.isoformat()}T00:00:00"

    try:
        exp_date = datetime.fromisoformat(exp_iso.replace("Z","")).date()
    except Exception:
        exp_date = eff_date.replace(year=eff_date.year + 1)
        return f"{exp_date.isoformat()}T00:00:00"

    if exp_date <= eff_date:
        exp_date = eff_date.replace(year=eff_date.year + 1)

    return f"{exp_date.isoformat()}T00:00:00"


def _infer_value_type(uom: str) -> int:
    u = (uom or "").strip().lower()
    if "%" in u or "pct" in u or "percent" in u:
        return 0
    if u in ("ea", "each", "count", "cnt", "no", "number"):
        return 1
    return 2


def _extract_material_type_from_notes(notes: str) -> Optional[int]:
    text = _norm(notes)
    if not text:
        return None
    m = re.search(r"\bType\s*[:=]\s*([01])\b", text, flags=re.IGNORECASE)
    if not m:
        return None
    return int(m.group(1))


def get_security_token() -> str:
    if not (COMPANY_ID and LOGON and PASSWORD):
        raise RuntimeError("Missing env vars: MSB_COMPANY_ID, MSB_LOGON, MSB_PASSWORD")
    payload = {"Logon": LOGON, "CompanyID": COMPANY_ID, "Password": PASSWORD}
    resp = requests.post(TOKEN_URL, json=payload, timeout=60)
    data = resp.json()
    if resp.status_code == 200 and data.get("IsValid"):
        return data["SecurityToken"]
    raise RuntimeError(f"Login failed ({resp.status_code}): {data}")

def read_intro_kv(wb: openpyxl.Workbook) -> Dict[str, Any]:
    if "Intro" not in wb.sheetnames:
        return {}

    ws = wb["Intro"]
    out: Dict[str, Any] = {}

    for r in range(2, ws.max_row + 1):
        field = ws.cell(row=r, column=1).value
        value = ws.cell(row=r, column=2).value

        if field is None:
            continue

        key = str(field).strip()
        if key == "":
            continue

        out[key] = value

    return out

def resolve_output_dir_from_workbook_path(workbook_path: str) -> str:
    out_dir = os.path.dirname(os.path.abspath(workbook_path))
    if not out_dir:
        out_dir = os.getcwd()
    os.makedirs(out_dir, exist_ok=True)
    return out_dir



def section_input_sheet_name(wb: openpyxl.Workbook) -> str:
    """Accept the common layout or its legacy simplified sheet, never both."""
    matches = [name for name in ("Data_Input", "Simplified_Sections") if name in wb.sheetnames]
    if len(matches) != 1:
        raise RuntimeError("Workbook must contain exactly one of Data_Input or Simplified_Sections.")
    return matches[0]


def read_data_input_rows(wb: openpyxl.Workbook) -> List[Dict[str, Any]]:
    """
    Reads Data_Input:
      - Row 2 = headers
      - Row 3..N = section rows
    Stops when an entire row is blank OR when the key fields are blank.
    """
    sheet_name = section_input_sheet_name(wb)
    ws = wb[sheet_name]
    headers = []
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=2, column=c).value
        headers.append(str(h).strip() if h is not None else "")

    out: List[Dict[str, Any]] = []
    for r in range(3, ws.max_row + 1):
        row_vals = [ws.cell(row=r, column=c).value for c in range(1, len(headers) + 1)]
        if all(v is None or str(v).strip() == "" for v in row_vals):
            continue  # allow gaps

        row = {headers[i]: row_vals[i] for i in range(len(headers)) if headers[i]}

        # Required join keys (use your header names from DATA_INPUT_SPEC)
        loc = _norm(row.get("Location Name"))
        bld = _norm(row.get("Building Name"))
        sec = _norm(row.get("Section Name"))

        # Skip rows that aren’t real section rows
        if loc == "" and bld == "" and sec == "":
            continue

        if loc == "" or bld == "" or sec == "":
            raise RuntimeError(
                f"{sheet_name} row {r}: Location Name, Building Name, Section Name are required."
            )

        row["_Row"] = r
        row["_Key"] = (loc, bld, sec)
        out.append(row)

    if not out:
        raise RuntimeError(f"No section rows found in {sheet_name} (rows 3+).")

    return out


def build_section_building_type_by_key(section_rows: List[Dict[str, Any]]) -> Dict[tuple, int]:
    out: Dict[tuple, int] = {}
    for row in section_rows:
        key = row.get("_Key")
        if not key:
            continue
        building_type = _to_int(_get_any(row, ["Building Type", "BuildingType"], default=0), default=0)
        if building_type <= 0:
            continue
        current = out.get(key)
        if current in (None, 0):
            out[key] = building_type
        elif current != building_type:
            raise RuntimeError(
                f"Data_Input row {row.get('_Row')}: conflicting Building Type values within section {key}."
            )
    return out


def read_occupancy_lookup(wb: openpyxl.Workbook) -> Tuple[Dict[int, Dict[str, int]], Dict[str, set[int]]]:
    if "Lookups_Occupancies" not in wb.sheetnames:
        return {}, {}

    ws = wb["Lookups_Occupancies"]
    headers = {}
    for c in range(1, ws.max_column + 1):
        value = ws.cell(row=1, column=c).value
        if value is not None and str(value).strip() != "":
            headers[str(value).strip()] = c

    code_col = headers.get("Code") or headers.get("OccupancyCode")
    desc_col = headers.get("Description") or headers.get("OccupancyDescription")
    bt_col = headers.get("BuildingType")
    if not code_col or not desc_col:
        return {}, {}

    by_building_type: Dict[int, Dict[str, int]] = {}
    by_description: Dict[str, set[int]] = defaultdict(set)

    for r in range(2, ws.max_row + 1):
        desc = _norm(ws.cell(r, desc_col).value)
        code = _to_int(ws.cell(r, code_col).value, default=0)
        building_type = _to_int(ws.cell(r, bt_col).value, default=0) if bt_col else 0
        if desc == "" or code <= 0:
            continue
        by_description[desc].add(code)
        if building_type > 0:
            by_building_type.setdefault(building_type, {})[desc] = code

    return by_building_type, by_description


def _get_any(kv: Dict[str, Any], keys: List[str], default: Any = None) -> Any:
    for k in keys:
        if k in kv and kv[k] not in (None, ""):
            return kv[k]
    return default

def read_material_group_types(wb: openpyxl.Workbook) -> Dict[int, int]:
    ws = wb["Lookups_MaterialGroups"]

    header_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v:
            header_map[str(v).strip()] = c

    for need in ("GroupId", "Type"):
        if need not in header_map:
            raise RuntimeError(f"Lookups_MaterialGroups missing required column '{need}'")

    out: Dict[int, int] = {}
    for r in range(2, ws.max_row + 1):
        gid = ws.cell(row=r, column=header_map["GroupId"]).value
        gtype = ws.cell(row=r, column=header_map["Type"]).value

        if gid in (None, ""):
            continue

        gid_int = _to_int(gid, default=0)
        gtype_int = _to_int(gtype, default=-1)

        if gid_int > 0 and gtype_int >= 0:
            out[gid_int] = gtype_int

    return out


def read_material_lookup(wb: openpyxl.Workbook) -> Dict[tuple, Dict[str, int]]:
    """
    Returns lookup keyed by (GroupID, ItemDescription)
    so duplicate ItemDescription values across groups are handled correctly.
    """
    ws = wb["Lookups_Materials"]
    header_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v:
            header_map[str(v).strip()] = c

    for need in ("ItemDescription", "ItemId", "GroupId"):
        if need not in header_map:
            raise RuntimeError(f"Lookups_Materials missing required column '{need}'")

    out: Dict[tuple, Dict[str, int]] = {}

    for r in range(2, ws.max_row + 1):
        desc = ws.cell(row=r, column=header_map["ItemDescription"]).value
        item_id = ws.cell(row=r, column=header_map["ItemId"]).value
        group_id = ws.cell(row=r, column=header_map["GroupId"]).value
        
        if desc is None or item_id is None or group_id is None:
            continue
        
        gid = _to_int(group_id, default=0)
        key = (gid, str(desc).strip())

        out[key] = {
            "ItemID": _to_int(item_id),
            "GroupID": gid,
        }

    return out

def _intro_value(intro_kv: Dict[str, Any], key: str, fallback: Any = None) -> Any:
    v = intro_kv.get(key)
    if v not in (None, ""):
        return v
    return fallback    

def read_manifest_map(wb: openpyxl.Workbook) -> Dict[str, Dict[str, Any]]:
    ws = wb["Manifest"]

    header_map: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(row=1, column=c).value
        if v:
            header_map[str(v).strip()] = c

    required = ["GroupDescription", "GroupId", "ValueType", "ValueSource"]
    for need in required:
        if need not in header_map:
            raise RuntimeError(f"Manifest missing required column '{need}'")

    out: Dict[str, Dict[str, Any]] = {}
    for r in range(2, ws.max_row + 1):
        gdesc = ws.cell(row=r, column=header_map["GroupDescription"]).value
        gid = ws.cell(row=r, column=header_map["GroupId"]).value
        vtype = ws.cell(row=r, column=header_map["ValueType"]).value
        vsource = ws.cell(row=r, column=header_map["ValueSource"]).value

        if gdesc in (None, "") or gid in (None, ""):
            continue

        key = str(gdesc).strip()
        out[key] = {
            "GroupId": _to_int(gid, default=0),
            "ValueType": _to_int(vtype, default=2),
            "ValueSource": _norm(vsource) or "Quantity",
        }

    return out

def read_takeoff_rows(wb: openpyxl.Workbook) -> List[Dict[str, Any]]:
    """
    Reads Takeoff_Input with headers on row 1:
      Location, Building, Section, Category, Material, ItemId, Quantity, UOM, PctOfCategory, Notes
    """
    ws = wb["Takeoff_Input"]

    headers = [(_norm(c.value) if c.value is not None else "") for c in ws[1]]
    idx = {h: i + 1 for i, h in enumerate(headers) if h}

    required = ["Location", "Building", "Section", "Material"]
    for k in required:
        if k not in idx:
            raise RuntimeError(f"Takeoff_Input missing required column header: {k}")

    out: List[Dict[str, Any]] = []

    for r in range(2, ws.max_row + 1):
        loc = _norm(ws.cell(r, idx["Location"]).value)
        bld = _norm(ws.cell(r, idx["Building"]).value)
        sec = _norm(ws.cell(r, idx["Section"]).value)
        mat = _norm(ws.cell(r, idx["Material"]).value)

        qty_raw = ws.cell(r, idx["Quantity"]).value if "Quantity" in idx else None
        pct_raw = ws.cell(r, idx["PctOfCategory"]).value if "PctOfCategory" in idx else None

        qty = None
        if qty_raw not in (None, ""):
            try:
                qty = float(qty_raw)
            except Exception:
                raise RuntimeError(
                    f"Takeoff_Input row {r}: Quantity must be numeric when provided."
                )

        pct = None
        if pct_raw not in (None, ""):
            pct = _to_float(pct_raw, default=None)

        # skip blank-ish rows
        if mat == "" and qty is None and pct is None:
            continue

        if loc == "" or bld == "" or sec == "":
            raise RuntimeError(
                f"Takeoff_Input row {r}: Location/Building/Section are required."
            )
        if mat == "":
            raise RuntimeError(f"Takeoff_Input row {r}: Material is required.")

        out.append(
            {
                "Row": r,
                "Key": (loc, bld, sec),
                "Category": _norm(ws.cell(r, idx["Category"]).value) if "Category" in idx else "",
                "ItemDescription": mat,
                "ItemID": _to_int(ws.cell(r, idx["ItemId"]).value, default=0) if "ItemId" in idx else 0,
                "Quantity": qty,
                "UOM": _norm(ws.cell(r, idx["UOM"]).value) if "UOM" in idx else "",
                "PctOfCategory": pct,
                "Notes": _norm(ws.cell(r, idx["Notes"]).value) if "Notes" in idx else "",
            }
        )

    return out


def read_substructure_rows(
    wb: openpyxl.Workbook,
    section_building_type_by_key: Optional[Dict[tuple, int]] = None,
) -> List[Dict[str, Any]]:
    if "Substructures_Input" not in wb.sheetnames:
        return []

    ws = wb["Substructures_Input"]
    headers = [(_norm(c.value) if c.value is not None else "") for c in ws[1]]
    idx = {h: i + 1 for i, h in enumerate(headers) if h}
    occ_lookup_by_bt, occ_lookup_by_desc = read_occupancy_lookup(wb)

    required = ["Location", "Building", "Section", "Substructure Type", "Area SF"]
    for name in required:
        if name not in idx:
            raise RuntimeError(f"Substructures_Input missing required column header: {name}")

    out: List[Dict[str, Any]] = []
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, len(headers) + 1)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue

        loc = _norm(ws.cell(r, idx["Location"]).value)
        bld = _norm(ws.cell(r, idx["Building"]).value)
        sec = _norm(ws.cell(r, idx["Section"]).value)
        label = _norm(ws.cell(r, idx["Substructure Type"]).value)
        area_raw = ws.cell(r, idx["Area SF"]).value

        if loc == "" or bld == "" or sec == "":
            raise RuntimeError(f"Substructures_Input row {r}: Location/Building/Section are required.")
        if label == "":
            raise RuntimeError(f"Substructures_Input row {r}: Substructure Type is required.")
        if label not in SUBSTRUCTURE_LABEL_MAP:
            raise RuntimeError(f"Substructures_Input row {r}: Unknown Substructure Type '{label}'.")

        if area_raw in (None, ""):
            raise RuntimeError(f"Substructures_Input row {r}: Area SF is required.")
        try:
            area_val = float(area_raw)
        except Exception:
            raise RuntimeError(f"Substructures_Input row {r}: Area SF must be numeric.")
        if area_val < 0:
            raise RuntimeError(f"Substructures_Input row {r}: Area SF cannot be negative.")

        construction_code = _to_int(ws.cell(r, idx["Basement Construction Type"]).value, default=0) if "Basement Construction Type" in idx else 0
        finish_occ_desc = _norm(ws.cell(r, idx["Basement Finish Occupancy Description"]).value) if "Basement Finish Occupancy Description" in idx else ""
        finish_occ_code = _to_int(ws.cell(r, idx["Basement Finish Occupancy Code"]).value, default=0) if "Basement Finish Occupancy Code" in idx else 0
        depth_or_height = _to_float(ws.cell(r, idx["Basement Depth or Story Height"]).value, default=0.0) if "Basement Depth or Story Height" in idx else 0.0

        if finish_occ_desc:
            key = (loc, bld, sec)
            building_type = (section_building_type_by_key or {}).get(key)
            if building_type in occ_lookup_by_bt and finish_occ_desc in occ_lookup_by_bt[building_type]:
                finish_occ_code = occ_lookup_by_bt[building_type][finish_occ_desc]
            elif finish_occ_desc in occ_lookup_by_desc and len(occ_lookup_by_desc[finish_occ_desc]) == 1:
                finish_occ_code = next(iter(occ_lookup_by_desc[finish_occ_desc]))
            elif building_type in (1, 2):
                raise RuntimeError(
                    f"Substructures_Input row {r}: could not resolve Basement Finish Occupancy Description "
                    f"'{finish_occ_desc}' for Building Type {building_type}."
                )
            else:
                raise RuntimeError(
                    f"Substructures_Input row {r}: could not resolve Basement Finish Occupancy Description "
                    f"'{finish_occ_desc}'."
                )

        meta = SUBSTRUCTURE_LABEL_MAP[label]
        if meta["RequiresBasementConstruction"] and construction_code <= 0:
            raise RuntimeError(f"Substructures_Input row {r}: Basement Construction Type is required for '{label}'.")
        if meta["RequiresBasementHeight"] and depth_or_height <= 0:
            raise RuntimeError(f"Substructures_Input row {r}: Basement Depth or Story Height is required for '{label}'.")
        if meta["RequiresBasementOccupancy"] and finish_occ_code <= 0:
            raise RuntimeError(
                f"Substructures_Input row {r}: Basement Finish Occupancy Description or Code is required for '{label}'."
            )

        out.append({
            "Row": r,
            "Key": (loc, bld, sec),
            "Label": label,
            "AreaID": int(meta["AreaID"]),
            "Area": float(area_val),
            "BasementConstructionCode": construction_code if construction_code > 0 else None,
            "BasementFinishOccupancyCode": finish_occ_code if finish_occ_code > 0 else None,
            "BasementDepthOrStoryHeight": depth_or_height if depth_or_height > 0 else None,
        })

    return out


def normalize_substructures_by_section(
    rows: List[Dict[str, Any]],
) -> Tuple[Dict[tuple, Dict[str, Any]], List[str]]:
    warnings: List[str] = []
    out: Dict[tuple, Dict[str, Any]] = {}

    for row in rows:
        key = row["Key"]
        section_bucket = out.setdefault(key, {
            "SectionSubstructureAreas": [],
            "BasementConstructionCode": None,
            "BasementFinishOccupancyCode": None,
            "BasementDepthOrStoryHeight": None,
        })

        existing_area = next((x for x in section_bucket["SectionSubstructureAreas"] if x["AreaID"] == row["AreaID"]), None)
        if existing_area is None:
            section_bucket["SectionSubstructureAreas"].append({
                "AreaID": row["AreaID"],
                "Area": float(row["Area"]),
            })
        else:
            existing_area["Area"] += float(row["Area"])
            warnings.append(
                f"Merged duplicate substructure within section {key}: AreaID={row['AreaID']} rows include {row['Row']}"
            )

        if row["Label"] in BASEMENT_SUBSTRUCTURE_TYPES:
            for field in ("BasementConstructionCode", "BasementDepthOrStoryHeight"):
                value = row.get(field)
                if value in (None, "", 0):
                    continue
                current = section_bucket.get(field)
                if current in (None, "", 0):
                    section_bucket[field] = value
                elif current != value:
                    raise RuntimeError(
                        f"Substructures_Input row {row['Row']}: conflicting {field} values within section {key}."
                    )

            if row["Label"] == "Finished Basement":
                value = row.get("BasementFinishOccupancyCode")
                if value in (None, "", 0):
                    raise RuntimeError(
                        f"Substructures_Input row {row['Row']}: Basement Finish Occupancy Description or Code is required for Finished Basement."
                    )
                current = section_bucket.get("BasementFinishOccupancyCode")
                if current in (None, "", 0):
                    section_bucket["BasementFinishOccupancyCode"] = value
                elif current != value:
                    raise RuntimeError(
                        f"Substructures_Input row {row['Row']}: conflicting BasementFinishOccupancyCode values within section {key}."
                    )

    return out, warnings



def _pct_to_api_value(pct_cell_value: float) -> float:
    """
    Excel percent formatted cells often store 0.40 for 40%.
    API typically expects 40.0 (not 0.40).
    Heuristic:
      - if value <= 1.5, treat as fraction and multiply by 100
      - else treat as already percent-like
    """
    v = float(pct_cell_value)
    return v * 100.0 if v <= 1.5 else v


def _derive_pct_of_category(
    row: Dict[str, Any],
    quantity_totals: Dict[tuple, float],
) -> Optional[float]:
    qty_val = row.get("Quantity")
    if qty_val in (None, ""):
        return None

    total = quantity_totals.get((row["Key"], row.get("Category", "")), 0.0)
    if total <= 0:
        return None

    return float(qty_val) / total


def _round_percent_material_values(materials: List[Dict[str, Any]]) -> None:
    """
    Cotality appears to behave best when percent-style material values are submitted
    as whole-number percents. Round within each category while preserving the rounded
    category total via a largest-remainder allocation.
    """
    percent_by_category: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for material in materials:
        if int(material.get("ValueType", -1)) == 0:
            percent_by_category[_norm(material.get("Category"))].append(material)

    for _category, rows in percent_by_category.items():
        if not rows:
            continue

        raw_values = [float(r.get("Value", 0.0) or 0.0) for r in rows]
        floored = [int(math.floor(v)) for v in raw_values]
        target_total = int(round(sum(raw_values)))
        current_total = sum(floored)
        units_to_allocate = target_total - current_total

        ranked = sorted(
            range(len(rows)),
            key=lambda i: ((raw_values[i] - floored[i]), raw_values[i], i),
            reverse=True,
        )

        rounded = floored[:]
        for idx in ranked[:max(0, units_to_allocate)]:
            rounded[idx] += 1

        for row, rounded_value in zip(rows, rounded):
            row["Value"] = int(rounded_value)


def normalize_takeoff_by_section(
    takeoff_rows: List[Dict[str, Any]],
    lookup: Dict[tuple, Dict[str, int]],
    manifest_map: Dict[str, Dict[str, Any]],
) -> Tuple[Dict[tuple, List[Dict[str, Any]]], List[str]]:
    warnings: List[str] = []
    merged_by_key: Dict[tuple, Dict[Tuple[int, int, int], Dict[str, Any]]] = defaultdict(dict)
    quantity_totals: Dict[tuple, float] = defaultdict(float)
    valid_item_ids_by_group: Dict[int, set[int]] = defaultdict(set)

    for (gid, _desc), item_info in lookup.items():
        item_id = _to_int(item_info.get("ItemID"), default=0)
        if gid > 0 and item_id > 0:
            valid_item_ids_by_group[gid].add(item_id)

    for tr in takeoff_rows:
        qty_val = tr.get("Quantity")
        if qty_val in (None, ""):
            continue
        quantity_totals[(tr["Key"], tr.get("Category", ""))] += float(qty_val)

    for tr in takeoff_rows:
        key = tr["Key"]
        desc = tr["ItemDescription"]
        category = tr.get("Category", "")

        if category not in manifest_map:
            raise RuntimeError(
                f"Takeoff row {tr['Row']}: Category not found in Manifest: '{category}'"
            )

        manifest_entry = manifest_map[category]
        group_id = manifest_entry["GroupId"]
        value_type = int(manifest_entry["ValueType"])
        value_source = manifest_entry["ValueSource"]

        workbook_item_id = _to_int(tr.get("ItemID"), default=0)
        lookup_key = (group_id, desc)
        lookup_item_id = lookup.get(lookup_key, {}).get("ItemID", 0)

        if workbook_item_id > 0:
            if group_id not in valid_item_ids_by_group or workbook_item_id not in valid_item_ids_by_group[group_id]:
                raise RuntimeError(
                    f"Takeoff row {tr['Row']}: ItemID {workbook_item_id} is not valid for GroupID={group_id} "
                    f"(Category='{category}', Material='{desc}')."
                )
            if lookup_item_id and workbook_item_id != lookup_item_id:
                raise RuntimeError(
                    f"Takeoff row {tr['Row']}: ItemID mismatch for Material '{desc}' in GroupID={group_id}. "
                    f"Workbook ItemID={workbook_item_id}, lookup ItemID={lookup_item_id}."
                )
            item_id = workbook_item_id
        else:
            if lookup_key not in lookup:
                raise RuntimeError(
                    f"Takeoff row {tr['Row']}: Material '{desc}' was not found in Lookups_Materials "
                    f"for GroupID={group_id} (Category='{category}')."
                )
            item_id = lookup[lookup_key]["ItemID"]

        if value_source == "PctOfCategory":
            pct_val = tr.get("PctOfCategory")
            if pct_val in (None, ""):
                pct_val = _derive_pct_of_category(tr, quantity_totals)
            if pct_val in (None, ""):
                raise RuntimeError(
                    f"Takeoff row {tr['Row']}: PctOfCategory could not be derived for Category '{category}'. "
                    "Enter Quantity values and save the workbook in Excel, or enter a percent value directly."
                )
            value = _pct_to_api_value(pct_val)
        else:
            qty_val = tr.get("Quantity")
            if qty_val in (None, ""):
                raise RuntimeError(
                    f"Takeoff row {tr['Row']}: Quantity is required for Category '{category}'."
                )
            qty_num = float(qty_val)
            if value_type == 1:
                value = int(math.floor(qty_num + 0.5)) if qty_num > 0 else 0
            else:
                value = qty_num

        material_type = _extract_material_type_from_notes(tr.get("Notes", ""))
        if material_type is None:
            material_type = DEFAULT_SUBMITTED_MATERIAL_TYPE

        mkey = (group_id, item_id, value_type, material_type)
        bucket = merged_by_key[key]

        stored_value = int(value) if value_type == 1 else float(value)

        if mkey not in bucket:
            bucket[mkey] = {
                "GroupID": group_id,
                "ItemID": item_id,
                "Value": stored_value,
                "ValueType": value_type,
                "Type": material_type,
                "ItemDescription": desc,
                "Category": category,
                "SourceRows": [tr["Row"]],
            }
        else:
            bucket[mkey]["Value"] += stored_value
            bucket[mkey]["SourceRows"].append(tr["Row"])
            warnings.append(
                f"Merged duplicate material within section {key}: "
                f"Category='{category}' GroupID={group_id} ItemID={item_id} "
                f"rows={bucket[mkey]['SourceRows']}"
            )

    out: Dict[tuple, List[Dict[str, Any]]] = {
        k: list(v.values()) for k, v in merged_by_key.items()
    }
    for materials in out.values():
        _round_percent_material_values(materials)
    return out, warnings


def build_addvaluation_payload(
    token: str,
    intro_kv: Dict[str, Any],
    section_rows: List[Dict[str, Any]],
    materials_by_key: Dict[tuple, List[Dict[str, Any]]],
    substructures_by_key: Dict[tuple, Dict[str, Any]],
) -> Dict[str, Any]:

    if not section_rows:
        raise RuntimeError("No section rows provided to build_addvaluation_payload().")

    base = section_rows[0]
    loc_first_row: Dict[str, Dict[str, Any]] = {}
    loc_addr_warned: set[str] = set()

    # ---- Workbook/valuation-level fields ----
    val_location_name = _get_any(
        base, ["Location Name", "Location", "Business Name", "Client Name"], default="Location 1"
    )

    account_number = _get_any(intro_kv, ["Account Number"], default=_get_any(base, ["AccountNumber"], default=""))
    account_name = _get_any(intro_kv, ["Account Name"], default=_get_any(base, ["AccountName"], default=""))
    value_basis = _to_int(_get_any(intro_kv, ["Value Basis"], default=_get_any(base, ["ValueBasis"], default=2)), default=2)
    assigned_user = _get_any(intro_kv, ["Assigned User"], default=ASSIGNED_USER) or ASSIGNED_USER
    client_display_name = _get_any(intro_kv, ["Client Display Name"], default=COMPANY_ALIAS)

    eff = _parse_date(_intro_value(intro_kv, "Valuation Date", fallback=None))
    if not eff:
        eff = f"{datetime.now().date().isoformat()}T00:00:00"

    exp = _parse_date(_intro_value(intro_kv, "Expiration Date", fallback=None))
    exp = _ensure_exp_after_eff(eff, exp)

    valuation_number = _intro_value(
        intro_kv,
        "Valuation Name",
        fallback=f"Workbook_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    )

    # ---- group rows by section key ----
    grouped: Dict[tuple, List[Dict[str, Any]]] = {}
    for row in section_rows:
        grouped.setdefault(row["_Key"], []).append(row)

    # loc_map[loc_name][building_name] = list[section_obj]
    loc_map: Dict[str, Dict[str, List[Dict[str, Any]]]] = {}

    shared_field_names = [
        "HQ",
        "Client Name",
        "Location Name",
        "Country Code",
        "Address",
        "City",
        "State",
        "Country",
        "Post Code",
        "Building #",
        "Building Name",
        "Section Name",
        "Building Type",
        "Number of Stories",
        "# Stories",
        "Stories",
        "Gross Square Feet",
        "Gross SF",
        "GrossFloorArea",
        "Year Built",
        "Construction Quality",
        "Calculated Shape",
        "Measured Perimeter",
        "Architect",
        "OverheadAndProfit",
        "O&P",
    ]

    def _norm_cmp(v):
        if v is None:
            return ""
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v).strip()

    def _field_value(row: Dict[str, Any], field: str):
        # handle alias-style fields used in Data_Input/full uploader
        alias_map = {
            "Number of Stories": ["Number of Stories", "# Stories", "Stories"],
            "Gross Square Feet": ["Gross Square Feet", "Gross SF", "GrossFloorArea"],
            "Measured Perimeter": ["Measured Perimeter", "MeasuredPerimeter", "GrossPerimeter"],
            "Building Type": ["Building Type", "BuildingType"],
            "Construction Quality": ["Construction Quality", "ConstructionQualityCode"],
            "Address": ["AddressLine1", "Address", "Line1", "Street"],
            "Post Code": ["PostalCode", "Post Code", "Zip", "ZIP"],
            "State": ["State", "RegionCode", "Region"],
            "Country": ["CountryCode", "Country"],
            "Story Height": ["Story Height", "Height"],
            "Architect": ["Architect"],
            "OverheadAndProfit": ["OverheadAndProfit", "O&P"],
        }
        keys = alias_map.get(field, [field])
        return _get_any(row, keys, default=None)

    for key, rows in grouped.items():
        loc, bld, sec = key
        first = rows[0]

        if loc not in loc_first_row:
            loc_first_row[loc] = first
        else:
            if loc not in loc_addr_warned:
                r0 = loc_first_row[loc]

                def _addr_sig(r):
                    return (
                        _norm(_get_any(r, ["AddressLine1", "Address", "Line1", "Street"], default="")),
                        _norm(_get_any(r, ["AddressLine2", "Line2", "Suite"], default="")),
                        _norm(_get_any(r, ["City"], default="")),
                        _norm(_get_any(r, ["State", "RegionCode", "Region"], default="")),
                        _norm(_get_any(r, ["PostalCode", "Post Code", "Zip", "ZIP"], default="")),
                        _norm(_get_any(r, ["CountryCode", "Country"], default="USA")),
                    )

                if _addr_sig(first) != _addr_sig(r0):
                    print(f"⚠️  Location '{loc}': address fields differ across section rows. Using first occurrence (row {r0.get('_Row')}).")
                    loc_addr_warned.add(loc)

        # ---- validate repeated rows agree on shared section-level fields ----
        for field in shared_field_names:
            base_val = _norm_cmp(_field_value(first, field))
            for r in rows[1:]:
                test_val = _norm_cmp(_field_value(r, field))
                if test_val != "" and base_val != "" and test_val != base_val:
                    raise RuntimeError(
                        f"Data_Input rows for section {key} disagree on '{field}'. "
                        f"First row {first.get('_Row')} has {_field_value(first, field)!r}; "
                        f"row {r.get('_Row')} has {_field_value(r, field)!r}."
                    )

        # ---- shared section-level fields from first row ----
        stories = _to_int(_get_any(first, ["Number of Stories", "# Stories", "Stories"], default=1), default=1)
        gfa = _to_float(_get_any(first, ["Gross Square Feet", "Gross SF", "GrossFloorArea"], default=0.0), default=0.0)
        year_built = _to_int(_get_any(first, ["Year Built", "YearBuilt"], default=0), default=0)
        cq = _get_any(first, ["Construction Quality", "ConstructionQualityCode"], default="2")
        shape_code = str(_get_any(first, ["Calculated Shape", "ShapeCode"], default="1"))
        gross_perimeter_raw = _to_float(
            _get_any(first, ["Measured Perimeter", "MeasuredPerimeter", "GrossPerimeter"], default=0.0),
            default=0.0
        )
        gross_perimeter = int(math.floor(gross_perimeter_raw + 0.5)) if gross_perimeter_raw > 0 else 0
        building_type = _to_int(_get_any(first, ["Building Type", "BuildingType"], default=2), default=2)

        if building_type not in (1, 2):
            raise RuntimeError(
                f"Data_Input row {first.get('_Row')}: Building Type must be 1 or 2."
            )

        # ---- aggregate occupancies across repeated rows ----
        occupancies = []
        occ_total = 0

        for r in rows:
            occ_code_raw = _get_any(r, ["Occupancy", "Occupancy Code"], default=None)
            occ_code_int = _to_int(occ_code_raw, default=0)
            occ_pct_raw = _get_any(r, ["Occupancy %", "Occupancy Percent", "Percent Occupancy"], default=None)
            occ_pct = _to_int(occ_pct_raw, default=0)
            occ_height_raw = _field_value(r, "Story Height")
            occ_height = _to_int(occ_height_raw, default=0)

            if occ_code_int <= 0 and _norm_cmp(occ_pct_raw) == "":
                continue

            if occ_code_int <= 0:
                raise RuntimeError(
                    f"Data_Input row {r.get('_Row')}: Occupancy Code is required when Occupancy % is provided."
                )
            if occ_pct <= 0:
                raise RuntimeError(
                    f"Data_Input row {r.get('_Row')}: Occupancy % must be greater than 0 when Occupancy Code is provided."
                )
            if occ_height <= 0:
                raise RuntimeError(
                    f"Data_Input row {r.get('_Row')}: Story Height must be greater than 0 when Occupancy Code is provided."
                )

            occupancies.append({
                "ID": 0,
                "Code": occ_code_int,
                "CustomCode": "",
                "Height": occ_height,
                "Percent": occ_pct
            })
            occ_total += occ_pct

        if not occupancies:
            raise RuntimeError(f"Section {key} must have at least one occupancy entry.")

        if occ_total != 100:
            row_list = [r.get("_Row") for r in rows]
            raise RuntimeError(
                f"Section {key} has Occupancy % total {occ_total}, must equal 100. Rows: {row_list}"
            )

        # ---- aggregate construction types across repeated rows ----
        construction_types = []
        ct_total = 0

        for r in rows:
            ct_code_raw = _get_any(r, ["Construction Type", "Contruction Type", "ConstructionCode"], default=None)
            ct_code = _to_int(ct_code_raw, default=0)
            ct_pct_raw = _get_any(r, ["Construction %", "Contruction %", "Construction Percent"], default=None)
            ct_pct = _to_int(ct_pct_raw, default=0)

            if ct_code <= 0 and _norm_cmp(ct_pct_raw) == "":
                continue

            if ct_code <= 0:
                raise RuntimeError(
                    f"Data_Input row {r.get('_Row')}: Construction Type is required when Construction % is provided."
                )
            if ct_pct <= 0:
                raise RuntimeError(
                    f"Data_Input row {r.get('_Row')}: Construction % must be greater than 0 when Construction Type is provided."
                )

            construction_types.append({
                "ID": 0,
                "SectionID": 0,
                "ConstructionCode": str(ct_code),
                "Percent": ct_pct
            })
            ct_total += ct_pct

        if not construction_types:
            raise RuntimeError(f"Section {key} must have at least one construction type entry.")

        if ct_total != 100:
            row_list = [r.get("_Row") for r in rows]
            raise RuntimeError(
                f"Section {key} has Construction % total {ct_total}, must equal 100. Rows: {row_list}"
            )

        # ---- materials for this section key ----
        section_materials = materials_by_key.get((loc, bld, sec), [])
        section_substructures = substructures_by_key.get((loc, bld, sec), {})

        section_obj = {
            "ID": 0,
            "Name": sec,
            "Stories": stories,
            "GrossFloorArea": gfa,
            "YearBuilt": year_built if year_built > 0 else None,
            "ConstructionQualityCode": str(cq),
            "Architect": _to_float(_get_any(first, ["Architect"], default=7), default=7.0),
            "OverheadAndProfit": _to_float(_get_any(first, ["OverheadAndProfit", "O&P"], default=20), default=20.0),
            "ConstructionTypes": {
                "SectionID": 0,
                "Index": 0,
                "BuildingType": building_type,
                "ConstructionTypes": construction_types,
            },
            "Occupancies": {
                "SectionID": 0,
                "Occupancies": occupancies,
                "BuildingType": building_type,
            },
            "ShapeCode": shape_code,
            "GrossPerimeterType": 1 if gross_perimeter > 0 else 0,
            "GrossPerimeter": gross_perimeter if gross_perimeter > 0 else None,
            "BuildingID": 0,
            "BasementConstructionCode": section_substructures.get("BasementConstructionCode"),
            "BasementDepthOrStoryHeight": section_substructures.get("BasementDepthOrStoryHeight"),
            "BasementFinishOccupancyCode": section_substructures.get("BasementFinishOccupancyCode"),
            "Depreciation": {"Type": 0, "Percent": 0.0},
            "Hillside": {
                "Type": 0,
                "DegreeOfSlopeCode": 1,
                "SitePositionCode": 1,
                "SiteAccesibilityCode": 2,
                "SoilConditionCode": 2
            },
            "Materials": [
                {
                    "SectionID": 0,
                    "ItemID": int(m["ItemID"]),
                    "GroupID": int(m["GroupID"]),
                    "Value": m["Value"],
                    "Type": int(m.get("Type", 1)),
                    "ValueType": int(m["ValueType"])
                }
                for m in section_materials
            ],
        }

        if section_substructures.get("SectionSubstructureAreas"):
            section_obj["SectionSubstructureAreas"] = section_substructures["SectionSubstructureAreas"]
        if section_substructures.get("BasementConstructionCode") not in (None, "", 0):
            section_obj["BasementConstructionCode"] = section_substructures["BasementConstructionCode"]
        else:
            section_obj.pop("BasementConstructionCode", None)
        if section_substructures.get("BasementDepthOrStoryHeight") not in (None, "", 0):
            section_obj["BasementDepthOrStoryHeight"] = section_substructures["BasementDepthOrStoryHeight"]
        else:
            section_obj.pop("BasementDepthOrStoryHeight", None)
        if section_substructures.get("BasementFinishOccupancyCode") not in (None, "", 0):
            section_obj["BasementFinishOccupancyCode"] = section_substructures["BasementFinishOccupancyCode"]
        else:
            section_obj.pop("BasementFinishOccupancyCode", None)

        loc_map.setdefault(loc, {})
        loc_map[loc].setdefault(bld, [])
        loc_map[loc][bld].append(section_obj)

    # ---- Convert loc_map into API objects ----
    locations = []
    for loc_name, buildings in loc_map.items():
        lrow = loc_first_row.get(loc_name, base)

        location_number = str(_get_any(lrow, ["Location #", "Location Number", "Location No"], default="1"))
        is_hq = _to_bool(_get_any(lrow, ["HQ", "Headquarters", "IsHeadquarters"], default=False), default=False)

        line1 = _get_any(lrow, ["AddressLine1", "Address", "Line1", "Street"], default="")
        line2 = _get_any(lrow, ["AddressLine2", "Line2", "Suite"], default="")
        city = _get_any(lrow, ["City"], default="")
        region = _get_any(lrow, ["State", "RegionCode", "Region"], default="")
        postal = _get_any(lrow, ["PostalCode", "Post Code", "Zip", "ZIP"], default="")
        country = _get_any(lrow, ["CountryCode", "Country"], default="USA")

        buildings_list = []
        for bld_name, sections in buildings.items():
            bld_rows = [r for r in section_rows if r["_Key"][0] == loc_name and r["_Key"][1] == bld_name]
            brow = bld_rows[0] if bld_rows else lrow

            building_number = str(_get_any(brow, ["Building #", "Building Number"], default="1"))
            building_type = _to_int(_get_any(brow, ["Building Type", "BuildingType"], default=2), default=2)

            buildings_list.append({
                "ID": 0,
                "LocationID": 0,
                "LocationNumber": location_number,
                "Type": building_type,
                "Number": building_number,
                "Name": bld_name,
                "SeparateInsuranceExclusiveCosts": False,
                "CurrentCoverage": 0.0,
                "CoInsuranceRequirement": 100,
                "Sections": sections,
                "AcvExcludeLabor": False,
            })

        locations.append({
            "ID": 0,
            "PolicyID": 0,
            "IsHeadquarters": is_hq,
            "IsParticipateInContents": False,
            "Name": loc_name,
            "Number": location_number,
            "Address": {
                "ID": 0,
                "City": city,
                "RegionCode": region,
                "Line1": line1,
                "Line2": line2,
                "PostalCode": postal,
                "CountryCode": country,
                "Phone": "",
                "IsStandard": True,
                "GeolocationInfo": {
                    "Longitude": 0, "Latitude": 0, "Score": 0, "County": "", "BlockCode": "",
                    "LocationCode": "", "MatchCode": "", "Source": "", "LastRequestDate": "0001-01-01T00:00:00",
                    "Status": 1
                },
            },
            # Building-only create: request vendor defaults rather than imposing zones.
            # Explicit null (not omission) is documented; server resolution is unverified.
            "LocationProfile": None,
            "Buildings": buildings_list,
        })

    b_line1 = _get_any(base, ["AddressLine1", "Address", "Line1", "Street"], default="")
    b_line2 = _get_any(base, ["AddressLine2", "Line2", "Suite"], default="")
    b_city = _get_any(base, ["City"], default="")
    b_region = _get_any(base, ["State", "RegionCode", "Region"], default="")
    b_postal = _get_any(base, ["PostalCode", "Post Code", "Zip", "ZIP"], default="")
    b_country = _get_any(base, ["CountryCode", "Country"], default="USA")

    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "SecurityToken": token,
        "CalculateValuation": True,
        "ReturnUpdatedValuation": True,
        "ValuationID": 0,
        "Valuation": {
            "ID": 0,
            "ValuationNumber": valuation_number,
            "AccountNumber": account_number,
            "AccountName": account_name,
            "EffectiveDate": eff,
            "ExpirationDate": exp,
            "ClaimNumber": "",
            "LossControlNumber": "",
            "ValueBasis": value_basis,
            "AssignedUser": assigned_user,
            "Business": {
                "ID": 0,
                "Name": val_location_name,
                "Address": {
                    "ID": 0,
                    "City": b_city,
                    "RegionCode": b_region,
                    "Line1": b_line1,
                    "Line2": b_line2,
                    "PostalCode": b_postal,
                    "CountryCode": b_country,
                    "Phone": "",
                    "IsStandard": True,
                    "GeolocationInfo": {
                        "Longitude": 0, "Latitude": 0, "Score": 0, "County": "", "BlockCode": "",
                        "LocationCode": "", "MatchCode": "", "Source": "", "LastRequestDate": "0001-01-01T00:00:00",
                        "Status": 1
                    },
                },
            },
            "Locations": locations,
            "ContentsTotals": {
                "ValuationID": 0,
                "SystemBreakdown": {},
                "UserBreakdown": {},
                "SystemTotalEstimate": 0,
                "Notes": ""
            },
            "SelectedBusiness": "",
            "HqBusiness": val_location_name,
            "AssignedUser": assigned_user,
            "CustomFields": [],
        },
    }

    if client_display_name:
        payload["Valuation"]["ClientDisplayName"] = client_display_name

    return payload



def post_addvaluation(payload: Dict[str, Any]) -> Dict[str, Any]:
    resp = requests.post(ADDVALUATION_URL, headers=HEADERS_JSON, json=payload, timeout=180)
    try:
        data = resp.json()
    except Exception:
        data = {"raw_text": resp.text}
    if resp.status_code >= 400:
        raise RuntimeError(f"AddValuation failed ({resp.status_code}): {data}")
    return data

def get_valuation(token: str, valuation_id: int) -> Dict[str, Any]:
    """
    Calls: POST /api/Valuation/GetValuation
    Expects a full valuation object back (usually under 'Valuation').
    """
    url = os.getenv(
        "MSB_GETVALUATION_URL",
        "https://celad.msbcommercial.com/Valuation1.3.API.Host/api/Valuation/GetValuation",
    )

    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "SecurityToken": token,
        "ValuationID": int(valuation_id),
    }

    resp = requests.post(url, headers=HEADERS_JSON, json=payload, timeout=180)
    try:
        data = resp.json()
    except Exception:
        data = {"raw_text": resp.text}

    if resp.status_code >= 400:
        raise RuntimeError(f"GetValuation failed ({resp.status_code}): {data}")

    # Some tenants return {"Valuation": {...}}, others return the object directly.
    return data


def get_quicklink(valuation_id: int) -> Optional[str]:
    payload = {
        "logon": LOGON,
        "password": PASSWORD,
        "companyId": COMPANY_ID,
        "quickLinkInfo": {"userLogon": LOGON, "ValuationID": valuation_id},
    }
    try:
        resp = requests.post(QUICKLINK_URL, headers=HEADERS_JSON, json=payload, timeout=60)
        if resp.ok:
            return resp.json().get("Url")
    except Exception:
        return None
    return None


def _ensure_sheet(wb: openpyxl.Workbook, name: str):
    if name in wb.sheetnames:
        ws = wb[name]
        for row in ws.iter_rows():
            for cell in row:
                cell.value = None
        return ws
    return wb.create_sheet(title=name)


def _write_table(ws, headers: List[str], rows: List[List[Any]]):
    for c, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c, value=h)
    for r_idx, row in enumerate(rows, start=2):
        for c_idx, val in enumerate(row, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)


def write_results_to_workbook(wb: openpyxl.Workbook, resp: Dict[str, Any], warnings: List[str], quicklink: Optional[str]):
    valuation = resp.get("Valuation") or resp.get("valuation") or resp

    ws = _ensure_sheet(wb, "Results_Summary")
    totals = (valuation or {}).get("Totals") or {}
    vid = (valuation or {}).get("ID") or (valuation or {}).get("Id") or resp.get("NewID") or resp.get("NewId")

    summary_rows = [
        ["ValuationID", vid],
        ["ValuationNumber", (valuation or {}).get("ValuationNumber")],
        ["EffectiveDate", (valuation or {}).get("EffectiveDate")],
        ["ExpirationDate", (valuation or {}).get("ExpirationDate")],
        ["AssignedUser", (valuation or {}).get("AssignedUser")],
        ["RCV", totals.get("Rcv")],
        ["ACV", totals.get("Acv")],
        ["RCVPerUom", totals.get("RcvPerUom")],
        ["ACVPerUom", totals.get("AcvPerUom")],
        ["QuickLink", quicklink or ""],
    ]
    if warnings:
        summary_rows.append(["Warnings", "; ".join(warnings)])
    _write_table(ws, ["Field", "Value"], summary_rows)

    buildings_rows: List[List[Any]] = []
    sections_rows: List[List[Any]] = []
    materials_rows: List[List[Any]] = []

    locations = (valuation or {}).get("Locations") or []
    for loc in locations:
        loc_name = loc.get("Name")
        loc_num = loc.get("Number")
        for b in loc.get("Buildings") or []:
            bt = b.get("Totals") or {}
            buildings_rows.append([vid, loc_num, loc_name, b.get("Number"), b.get("Name"), bt.get("Rcv"), bt.get("Acv"), bt.get("RcvPerUom"), bt.get("AcvPerUom")])
            for s in b.get("Sections") or []:
                st = s.get("Totals") or {}
                sections_rows.append([vid, loc_num, loc_name, b.get("Number"), b.get("Name"), s.get("ID"), s.get("Name"), s.get("Stories"), s.get("GrossFloorArea"), s.get("YearBuilt"), st.get("Rcv"), st.get("Acv"), st.get("RcvPerUom"), st.get("AcvPerUom")])
                for m in s.get("Materials") or []:
                    materials_rows.append([vid, loc_num, loc_name, b.get("Number"), b.get("Name"), s.get("ID"), s.get("Name"), m.get("GroupID"), m.get("ItemID"), m.get("Value"), m.get("ValueType"), m.get("Type")])

    ws_b = _ensure_sheet(wb, "Results_Buildings")
    _write_table(ws_b, ["ValuationID", "LocationNumber", "LocationName", "BuildingNumber", "BuildingName", "Rcv", "Acv", "RcvPerUom", "AcvPerUom"], buildings_rows)

    ws_s = _ensure_sheet(wb, "Results_Sections")
    _write_table(ws_s, ["ValuationID", "LocationNumber", "LocationName", "BuildingNumber", "BuildingName", "SectionID", "SectionName", "Stories", "GrossFloorArea", "YearBuilt", "Rcv", "Acv", "RcvPerUom", "AcvPerUom"], sections_rows)

    ws_m = _ensure_sheet(wb, "Results_Materials_Applied")
    _write_table(ws_m, ["ValuationID", "LocationNumber", "LocationName", "BuildingNumber", "BuildingName", "SectionID", "SectionName", "GroupID", "ItemID", "Value", "ValueType", "Type"], materials_rows)

    if WRITE_RAW_JSON:
        ws_r = _ensure_sheet(wb, "Results_RawJSON")
        ws_r.cell(row=1, column=1, value="RawJSON")
        ws_r.cell(row=2, column=1, value=json.dumps(resp, indent=2))


def build_workbook_payload(wb: openpyxl.Workbook, token: str = "") -> Tuple[Dict[str, Any], List[str]]:
    """Single offline compilation path for all supported workbook layouts."""
    intro_kv = read_intro_kv(wb)
    section_rows = read_data_input_rows(wb)
    section_building_type_by_key = build_section_building_type_by_key(section_rows)
    section_keys = {row["_Key"] for row in section_rows}
    materials_by_key = {}
    warnings = []
    if "Takeoff_Input" in wb.sheetnames:
        lookup = read_material_lookup(wb)
        manifest_map = read_manifest_map(wb)
        takeoff_rows = read_takeoff_rows(wb)
        materials_by_key, warnings = normalize_takeoff_by_section(takeoff_rows, lookup, manifest_map)
    elif "Manifest" in wb.sheetnames or "Lookups_Materials" in wb.sheetnames:
        raise RuntimeError("Detailed workbook is missing Takeoff_Input; refusing to discard material takeoffs.")

    substructure_rows = read_substructure_rows(wb, section_building_type_by_key)
    substructures_by_key, substructure_warnings = normalize_substructures_by_section(substructure_rows)
    warnings.extend(substructure_warnings)
    for label, entries in (("Takeoff_Input", materials_by_key), ("Substructures_Input", substructures_by_key)):
        if set(entries) - section_keys:
            raise RuntimeError(f"{label} references a Location/Building/Section not found in the section input.")
    return build_addvaluation_payload(token, intro_kv, section_rows, materials_by_key, substructures_by_key), warnings


def main():
    workbook_path = WORKBOOK_PATH

    if len(sys.argv) >= 2:
        workbook_path = str(sys.argv[1]).strip()

    if not workbook_path:
        raise RuntimeError("Provide workbook path as argument, e.g. python API_Step2_030426.py \"C:\\path\\file.xlsx\"")

    wb_values = openpyxl.load_workbook(workbook_path, data_only=True)

    # Validate locally before authentication, and gate the unverified vendor-default path.
    payload, warnings = build_workbook_payload(wb_values)
    if DRY_RUN:
        print("DRY RUN: validated payload with explicit null location profiles; no API requests or output writes.")
        return
    if os.getenv("MSB_ALLOW_UNVERIFIED_LOCATION_PROFILE") != "1":
        raise RuntimeError(
            "Automatic location-profile resolution has not been verified against Cotality. "
            "Live testing requires explicit approval and MSB_ALLOW_UNVERIFIED_LOCATION_PROFILE=1."
        )
    wb_write = openpyxl.load_workbook(workbook_path)
    token = get_security_token()
    payload["SecurityToken"] = token

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    # Write outputs next to the workbook
    
    out_dir = resolve_output_dir_from_workbook_path(workbook_path)
    os.makedirs(out_dir, exist_ok=True)

    req_path = os.path.join(out_dir, f"addvaluation_request_{ts}.json")
    with open(req_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)
    print(f"Request JSON: {req_path}")

    resp = post_addvaluation(payload)

    resp_path = os.path.join(out_dir, f"addvaluation_response_{ts}.json")
    with open(resp_path, "w", encoding="utf-8") as f:
        json.dump(resp, f, indent=2)
    print(f"Response JSON: {resp_path}")

    new_id = resp.get("NewID", 0)
    if not new_id:
        raise RuntimeError(f"AddValuation did not return NewID. Response: {resp}")

    print(f"New Valuation ID: {new_id}")

    quicklink = get_quicklink(int(new_id))
    workbook_resp: Dict[str, Any] = resp
    workbook_warnings = list(warnings)

    try:
        workbook_resp = get_valuation(token, int(new_id))
    except Exception as exc:
        workbook_warnings.append(f"Upload succeeded, but GetValuation failed while building result tabs: {exc}")

    write_results_to_workbook(wb_write, workbook_resp, workbook_warnings, quicklink)
    wb_write.save(workbook_path)
    print(f"Updated workbook results tabs: {workbook_path}")

if __name__ == "__main__":
    main()
