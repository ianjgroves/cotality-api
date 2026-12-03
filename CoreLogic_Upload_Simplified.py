import os
import sys
import json
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple
import requests
import openpyxl


# =========================
# CONFIG
# =========================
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


# =========================
# HELPERS
# =========================
def _norm(v) -> str:
    return "" if v is None else str(v).strip()


def _to_int(v, default=0) -> int:
    try:
        if v in (None, ""):
            return default
        return int(float(v))
    except Exception:
        return default

def _get_any(d: Dict[str, Any], keys, default=None):
    for k in keys:
        if k in d:
            v = d.get(k)
            if v is not None and str(v).strip() != "":
                return v
    return default

def _to_float(v, default=0.0) -> float:
    try:
        if v in (None, ""):
            return default
        return float(v)
    except Exception:
        return default


def _to_bool(v, default=False) -> bool:
    if v in (None, ""):
        return default
    if isinstance(v, bool):
        return v
    s = str(v).strip().lower()
    if s in ("yes", "true", "1", "y"):
        return True
    if s in ("no", "false", "0", "n"):
        return False
    return default


def _parse_date(v):
    if v in (None, ""):
        return None

    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%dT00:00:00")

    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y"):
        try:
            dt = datetime.strptime(s, fmt)
            return dt.strftime("%Y-%m-%dT00:00:00")
        except Exception:
            pass

    return None

def resolve_output_dir_from_workbook_path(workbook_path: str) -> str:
    out_dir = os.path.dirname(os.path.abspath(workbook_path))
    if not out_dir:
        out_dir = os.getcwd()
    os.makedirs(out_dir, exist_ok=True)
    return out_dir



def _ensure_exp_after_eff(eff, exp):
    if eff and not exp:
        dt = datetime.strptime(eff[:10], "%Y-%m-%d")
        return dt.replace(year=dt.year + 1).strftime("%Y-%m-%dT00:00:00")
    return exp or eff


def _intro_value(intro_kv: Dict[str, Any], key: str, fallback: Any = None) -> Any:
    v = intro_kv.get(key)
    if v not in (None, ""):
        return v
    return fallback


    # ----API Helpers----

def get_security_token() -> str:
    if not (COMPANY_ID and LOGON and PASSWORD):
        raise RuntimeError("Missing env vars: MSB_COMPANY_ID, MSB_LOGON, MSB_PASSWORD")

    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "Password": PASSWORD,
    }

    resp = requests.post(TOKEN_URL, json=payload, timeout=60)

    try:
        data = resp.json()
    except Exception:
        raise RuntimeError(f"Login failed ({resp.status_code}): non-JSON response -> {resp.text}")

    if resp.status_code == 200 and data.get("IsValid"):
        token = data.get("SecurityToken")
        if token and token != "00000000-0000-0000-0000-000000000000":
            return token

    raise RuntimeError(f"Login failed ({resp.status_code}): {data}")

    # ----Read Intro----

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

    # ----Read Bulk_Sections----   

def read_bulk_sections_rows(wb: openpyxl.Workbook) -> List[Dict[str, Any]]:
    ws = wb["Simplified_Sections"]

    headers = []
    for c in range(1, ws.max_column + 1):
        h = ws.cell(row=2, column=c).value
        headers.append(str(h).strip() if h is not None else "")

    out: List[Dict[str, Any]] = []

    for r in range(3, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, len(headers) + 1)]

        if all(v is None or str(v).strip() == "" for v in vals):
            continue

        row = {headers[i]: vals[i] for i in range(len(headers)) if headers[i]}

        loc = _norm(row.get("Location Name"))
        bld = _norm(row.get("Building Name"))
        sec = _norm(row.get("Section Name"))

        if loc == "" and bld == "" and sec == "":
            continue

        if loc == "" or bld == "" or sec == "":
            raise RuntimeError(
                f"Bulk_Sections row {r}: Location Name, Building Name, and Section Name are required."
            )

        row["_Row"] = r
        row["_Key"] = (loc, bld, sec)
        out.append(row)

    if not out:
        raise RuntimeError("No section rows found in Simplified_Sections (rows 3+).")

    return out


def build_section_building_type_by_key(section_rows: List[Dict[str, Any]]) -> Dict[tuple, int]:
    out: Dict[tuple, int] = {}
    for row in section_rows:
        key = row.get("_Key")
        if not key:
            continue
        building_type = _to_int(row.get("Building Type"), default=0)
        if building_type <= 0:
            continue
        current = out.get(key)
        if current in (None, 0):
            out[key] = building_type
        elif current != building_type:
            raise RuntimeError(
                f"Bulk_Sections row {row.get('_Row')}: conflicting Building Type values within section {key}."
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
    by_description: Dict[str, set[int]] = {}

    for r in range(2, ws.max_row + 1):
        desc = _norm(ws.cell(r, desc_col).value)
        code = _to_int(ws.cell(r, code_col).value, default=0)
        building_type = _to_int(ws.cell(r, bt_col).value, default=0) if bt_col else 0
        if desc == "" or code <= 0:
            continue
        by_description.setdefault(desc, set()).add(code)
        if building_type > 0:
            by_building_type.setdefault(building_type, {})[desc] = code

    return by_building_type, by_description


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


def normalize_substructures_by_section(rows: List[Dict[str, Any]]) -> Dict[tuple, Dict[str, Any]]:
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

    return out

    # ----Build the bulk payload----

def build_addvaluation_payload_bulk(
    token: str,
    intro_kv: Dict[str, Any],
    section_rows: List[Dict[str, Any]],
    substructures_by_key: Dict[tuple, Dict[str, Any]],
) -> Dict[str, Any]:

    if not section_rows:
        raise RuntimeError("No section rows provided.")

    base = section_rows[0]

    valuation_number = _intro_value(
        intro_kv,
        "Valuation Name",
        fallback=f"BulkWorkbook_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    )

    assigned_user = _intro_value(intro_kv, "Assigned User", fallback=ASSIGNED_USER) or ASSIGNED_USER
    account_number = _intro_value(intro_kv, "Account Number", fallback="")
    account_name = _intro_value(intro_kv, "Account Name", fallback="")
    client_display_name = _intro_value(intro_kv, "Client Display Name", fallback=COMPANY_ALIAS)
    value_basis = _to_int(_intro_value(intro_kv, "Value Basis", fallback=2), default=2)

    eff = _parse_date(_intro_value(intro_kv, "Valuation Date", fallback=None))
    if not eff:
        eff = f"{datetime.now().date().isoformat()}T00:00:00"

    exp = _parse_date(_intro_value(intro_kv, "Expiration Date", fallback=None))
    exp = _ensure_exp_after_eff(eff, exp)

    # ---------- group rows by section key ----------
    grouped: Dict[tuple, List[Dict[str, Any]]] = {}
    for row in section_rows:
        key = row["_Key"]  # (Location, Building, Section)
        grouped.setdefault(key, []).append(row)

    # Track first row per location for location-level fields
    loc_first_row: Dict[str, Dict[str, Any]] = {}
    # Final nested map: loc -> building -> sections[]
    loc_map: Dict[str, Dict[str, List[Dict[str, Any]]]] = {}

    # Shared fields that must match across repeated rows for the same section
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
        "# Stories",
        "Gross SF",
        "Year Built",
        "Construction Quality",
        "Calculated Shape",
        "Measured Perimeter",
        "Substructure",
        "Substructure SF",
    ]

    def _norm_cmp(v):
        if v is None:
            return ""
        if isinstance(v, float):
            # normalize numeric comparisons a bit
            if v.is_integer():
                return str(int(v))
        return str(v).strip()

    for key, rows in grouped.items():
        loc, bld, sec = key
        first = rows[0]

        if loc not in loc_first_row:
            loc_first_row[loc] = first

        # ---------- validate repeated rows agree on shared section-level fields ----------
        for field in shared_field_names:
            base_val = _norm_cmp(first.get(field))
            for r in rows[1:]:
                test_val = _norm_cmp(r.get(field))
                if test_val != "" and base_val != "" and test_val != base_val:
                    raise RuntimeError(
                        f"Bulk_Sections rows for section {key} disagree on '{field}'. "
                        f"First row {first.get('_Row')} has {first.get(field)!r}; "
                        f"row {r.get('_Row')} has {r.get(field)!r}."
                    )

        # ---------- shared section-level fields from first row ----------
        building_type = _to_int(first.get("Building Type"), default=0)
        if building_type not in (1, 2):
            raise RuntimeError(
                f"Bulk_Sections row {first.get('_Row')}: Building Type must be 1 or 2."
            )

        stories = _to_int(first.get("# Stories"), default=1)
        gfa = _to_float(first.get("Gross SF"), default=0.0)
        year_built = _to_int(first.get("Year Built"), default=0)
        cq = first.get("Construction Quality") or "2"
        shape_code = str(first.get("Calculated Shape") or "1")
        gross_perimeter = _to_int(
            _get_any(first, ["Measured Perimeter", "MeasuredPerimeter", "GrossPerimeter"], default=0.0),
            default=0
        )

        # ---------- aggregate occupancies across all rows in the section ----------
        occupancies = []
        occ_total = 0

        for r in rows:
            occ_code = _to_int(r.get("Occupancy Code"), default=0)
            occ_pct_raw = r.get("Occupancy %")
            occ_pct = _to_int(occ_pct_raw, default=0)
            occ_height_raw = _get_any(r, ["Story Height", "Height"], default=None)
            occ_height = _to_int(occ_height_raw, default=0)

            # blank occupancy row -> ignore
            if occ_code <= 0 and _norm_cmp(occ_pct_raw) == "":
                continue

            if occ_code <= 0:
                raise RuntimeError(
                    f"Bulk_Sections row {r.get('_Row')}: Occupancy Code is required when Occupancy % is provided."
                )
            if occ_pct <= 0:
                raise RuntimeError(
                    f"Bulk_Sections row {r.get('_Row')}: Occupancy % must be greater than 0 when Occupancy Code is provided."
                )

            if occ_height <= 0:
                raise RuntimeError(
                    f"Data_Input row {r.get('_Row')}: Story Height must be greater than 0 when Occupancy Code is provided."
                )        

            occupancies.append({
                "ID": 0,
                "Code": occ_code,
                "CustomCode": "",
                "Height": occ_height,
                "Percent": occ_pct
            })
            occ_total += occ_pct

        if not occupancies:
            raise RuntimeError(
                f"Section {key} must have at least one occupancy entry."
            )

        if occ_total != 100:
            row_list = [r.get("_Row") for r in rows]
            raise RuntimeError(
                f"Section {key} has Occupancy % total {occ_total}, must equal 100. Rows: {row_list}"
            )

        # ---------- aggregate construction types across all rows in the section ----------
        construction_types = []
        ct_total = 0

        for r in rows:
            ct_code = _to_int(r.get("Construction Type"), default=0)
            ct_pct_raw = r.get("Construction %")
            ct_pct = _to_int(ct_pct_raw, default=0)

            # blank construction row -> ignore
            if ct_code <= 0 and _norm_cmp(ct_pct_raw) == "":
                continue

            if ct_code <= 0:
                raise RuntimeError(
                    f"Bulk_Sections row {r.get('_Row')}: Construction Type is required when Construction % is provided."
                )
            if ct_pct <= 0:
                raise RuntimeError(
                    f"Bulk_Sections row {r.get('_Row')}: Construction % must be greater than 0 when Construction Type is provided."
                )

            construction_types.append({
                "ID": 0,
                "SectionID": 0,
                "ConstructionCode": str(ct_code),
                "Percent": ct_pct
            })
            ct_total += ct_pct

        if not construction_types:
            raise RuntimeError(
                f"Section {key} must have at least one construction type entry."
            )

        if ct_total != 100:
            row_list = [r.get("_Row") for r in rows]
            raise RuntimeError(
                f"Section {key} has Construction % total {ct_total}, must equal 100. Rows: {row_list}"
            )

        # ---------- build one section object per grouped section ----------
        section_substructures = substructures_by_key.get((loc, bld, sec), {})
        section_obj = {
            "ID": 0,
            "Name": sec,
            "Stories": stories,
            "GrossFloorArea": gfa,
            "YearBuilt": year_built if year_built > 0 else None,
            "ConstructionQualityCode": str(cq),
            "Architect": 7.0,
            "OverheadAndProfit": 20.0,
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
                "SiteAccesibilityCode": 1,
                "SoilConditionCode": 1
            },
            "Materials": [],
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

    # ---------- build Locations / Buildings ----------
    locations = []
    for loc_name, buildings in loc_map.items():
        lrow = loc_first_row.get(loc_name, base)

        location_number = str(lrow.get("Location #") or "1")
        is_hq = _to_bool(lrow.get("HQ"), default=False)

        line1 = lrow.get("Address") or ""
        line2 = ""
        city = lrow.get("City") or ""
        region = lrow.get("State") or ""
        postal = lrow.get("Post Code") or ""
        country = lrow.get("Country Code") or lrow.get("Country") or "USA"

        buildings_list = []
        for bld_name, sections in buildings.items():
            # first matching row for this building within the location
            bld_rows = [r for r in section_rows if r["_Key"][0] == loc_name and r["_Key"][1] == bld_name]
            brow = bld_rows[0] if bld_rows else lrow

            building_number = str(brow.get("Building #") or "1")
            building_type = _to_int(brow.get("Building Type"), default=2)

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

    b_line1 = base.get("Address") or ""
    b_line2 = ""
    b_city = base.get("City") or ""
    b_region = base.get("State") or ""
    b_postal = base.get("Post Code") or ""
    b_country = base.get("Country Code") or base.get("Country") or "USA"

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
            "Business": {
                "ID": 0,
                "Name": base.get("Client Name") or base.get("Location Name") or "Business",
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
            "HqBusiness": base.get("Client Name") or base.get("Location Name") or "",
            "AssignedUser": assigned_user,
            "CustomFields": [],
        },
    }


    if client_display_name:
        payload["Valuation"]["ClientDisplayName"] = client_display_name

    return payload

# ----Add the submit wrapper----


def post_addvaluation(payload: Dict[str, Any]) -> Dict[str, Any]:
    headers = {"Content-Type": "application/json"}
    resp = requests.post(ADDVALUATION_URL, headers=headers, json=payload, timeout=120)

    try:
        data = resp.json()
    except Exception:
        raise RuntimeError(f"AddValuation returned non-JSON response: {resp.text}")

    if resp.status_code >= 400:
        raise RuntimeError(f"AddValuation failed ({resp.status_code}): {data}")

    return data


def get_valuation(token: str, valuation_id: int) -> Dict[str, Any]:
    payload = {
        "Logon": LOGON,
        "CompanyID": COMPANY_ID,
        "SecurityToken": token,
        "ValuationID": int(valuation_id),
    }

    resp = requests.post(GETVALUATION_URL, headers=HEADERS_JSON, json=payload, timeout=180)
    try:
        data = resp.json()
    except Exception:
        data = {"raw_text": resp.text}

    if resp.status_code >= 400:
        raise RuntimeError(f"GetValuation failed ({resp.status_code}): {data}")

    return data


def get_quicklink(valuation_id: int) -> str | None:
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


def write_results_to_workbook(wb: openpyxl.Workbook, resp: Dict[str, Any], quicklink: str | None):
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
    _write_table(ws, ["Field", "Value"], summary_rows)

    buildings_rows: List[List[Any]] = []
    sections_rows: List[List[Any]] = []
    materials_rows: List[List[Any]] = []

    for loc in (valuation or {}).get("Locations") or []:
        loc_name = loc.get("Name")
        loc_num = loc.get("Number")
        for bldg in loc.get("Buildings") or []:
            bt = bldg.get("Totals") or {}
            buildings_rows.append([
                vid,
                loc_num,
                loc_name,
                bldg.get("Number"),
                bldg.get("Name"),
                bt.get("Rcv"),
                bt.get("Acv"),
                bt.get("RcvPerUom"),
                bt.get("AcvPerUom"),
            ])
            for sec in bldg.get("Sections") or []:
                st = sec.get("Totals") or {}
                sections_rows.append([
                    vid,
                    loc_num,
                    loc_name,
                    bldg.get("Number"),
                    bldg.get("Name"),
                    sec.get("ID"),
                    sec.get("Name"),
                    sec.get("Stories"),
                    sec.get("GrossFloorArea"),
                    sec.get("YearBuilt"),
                    st.get("Rcv"),
                    st.get("Acv"),
                    st.get("RcvPerUom"),
                    st.get("AcvPerUom"),
                ])
                for mat in sec.get("Materials") or []:
                    materials_rows.append([
                        vid,
                        loc_num,
                        loc_name,
                        bldg.get("Number"),
                        bldg.get("Name"),
                        sec.get("ID"),
                        sec.get("Name"),
                        mat.get("GroupID"),
                        mat.get("ItemID"),
                        mat.get("Value"),
                        mat.get("ValueType"),
                        mat.get("Type"),
                    ])

    ws_b = _ensure_sheet(wb, "Results_Buildings")
    _write_table(
        ws_b,
        ["ValuationID", "LocationNumber", "LocationName", "BuildingNumber", "BuildingName", "Rcv", "Acv", "RcvPerUom", "AcvPerUom"],
        buildings_rows,
    )

    ws_s = _ensure_sheet(wb, "Results_Sections")
    _write_table(
        ws_s,
        ["ValuationID", "LocationNumber", "LocationName", "BuildingNumber", "BuildingName", "SectionID", "SectionName", "Stories", "GrossFloorArea", "YearBuilt", "Rcv", "Acv", "RcvPerUom", "AcvPerUom"],
        sections_rows,
    )

    ws_m = _ensure_sheet(wb, "Results_Materials_Applied")
    _write_table(
        ws_m,
        ["ValuationID", "LocationNumber", "LocationName", "BuildingNumber", "BuildingName", "SectionID", "SectionName", "GroupID", "ItemID", "Value", "ValueType", "Type"],
        materials_rows,
    )

    if WRITE_RAW_JSON:
        ws_r = _ensure_sheet(wb, "Results_RawJSON")
        ws_r.cell(row=1, column=1, value="RawJSON")
        ws_r.cell(row=2, column=1, value=json.dumps(resp, indent=2))


# ----Add main()----


def main():
    

    workbook_path = WORKBOOK_PATH

    # Command line usage:
    # python API_Step2_BulkUpload.py "C:\path\to\workbook.xlsx"
    if len(sys.argv) >= 2:
        workbook_path = str(sys.argv[1]).strip()

    if not workbook_path:
        raise RuntimeError(
            "Provide workbook path as argument, e.g. "
            "python API_Step2_BulkUpload.py \"C:\\path\\file.xlsx\""
        )

    wb_values = openpyxl.load_workbook(workbook_path, data_only=True)
    wb_write = openpyxl.load_workbook(workbook_path)

    intro_kv = read_intro_kv(wb_values)
    section_rows = read_bulk_sections_rows(wb_values)
    section_building_type_by_key = build_section_building_type_by_key(section_rows)
    substructure_rows = read_substructure_rows(wb_values, section_building_type_by_key)
    substructures_by_key = normalize_substructures_by_section(substructure_rows)

    # Validate locally before authentication, and gate the unverified vendor-default path.
    payload = build_addvaluation_payload_bulk("", intro_kv, section_rows, substructures_by_key)
    if DRY_RUN:
        print("DRY RUN: validated payload with explicit null location profiles; no API requests or output writes.")
        return
    if os.getenv("MSB_ALLOW_UNVERIFIED_LOCATION_PROFILE") != "1":
        raise RuntimeError(
            "Automatic location-profile resolution has not been verified against Cotality. "
            "Live testing requires explicit approval and MSB_ALLOW_UNVERIFIED_LOCATION_PROFILE=1."
        )
    token = get_security_token()
    payload["SecurityToken"] = token

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")

    # Write outputs next to the workbook
    out_dir = resolve_output_dir_from_workbook_path(workbook_path)

    req_path = os.path.join(out_dir, f"bulk_addvaluation_request_{ts}.json")
    with open(req_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)
    print(f"Request JSON: {req_path}")

    resp = post_addvaluation(payload)

    resp_path = os.path.join(out_dir, f"bulk_addvaluation_response_{ts}.json")
    with open(resp_path, "w", encoding="utf-8") as f:
        json.dump(resp, f, indent=2)
    print(f"Response JSON: {resp_path}")

    new_id = resp.get("NewID", 0)
    if not new_id:
        raise RuntimeError(f"AddValuation did not return NewID. Response: {resp}")

    print(f"New Valuation ID: {new_id}")

    quicklink = get_quicklink(int(new_id))
    workbook_resp: Dict[str, Any] = resp

    try:
        workbook_resp = get_valuation(token, int(new_id))
    except Exception as exc:
        print(f"WARNING: upload succeeded, but GetValuation failed while building result tabs: {exc}")

    write_results_to_workbook(wb_write, workbook_resp, quicklink)
    wb_write.save(workbook_path)
    print(f"Updated workbook results tabs: {workbook_path}")


if __name__ == "__main__":
    main()


