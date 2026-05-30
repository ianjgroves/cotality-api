import os
import sys
from datetime import datetime
from typing import Any, Dict, List

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

from CoreLogic_TemplateBuilder import (
    get_security_token,
    get_valuation_by_policy_number,
)


def flatten_building_value_rows(valuation: Dict[str, Any]) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []

    valuation_name = str(valuation.get("ValuationNumber", "") or "")

    for loc in valuation.get("Locations") or []:
        location_name = str(loc.get("Name", "") or "")

        for bldg in loc.get("Buildings") or []:
            totals = bldg.get("Totals") or {}
            gross_floor_area = sum(
                float(sec.get("GrossFloorArea") or 0)
                for sec in (bldg.get("Sections") or [])
            )
            rcv = float(totals.get("Rcv", 0) or 0)

            rows.append({
                "Valuation Name": valuation_name,
                "Location Name": location_name,
                "Building Number": bldg.get("Number", ""),
                "Building Name": bldg.get("Name", ""),
                "SF": gross_floor_area,
                "RCV Rounded (000s)": round(rcv / 1000.0) * 1000,
                "RCV": rcv,
                "ACV": totals.get("Acv", 0),
                "RCV Per UOM": totals.get("RcvPerUom", 0),
                "ACV Per UOM": totals.get("AcvPerUom", 0),
                "Exclusions": totals.get("Exclusions", 0),
                "Exclusions Depreciated": totals.get("ExclusionsDepreciated", 0),
                "SubTotal": totals.get("SubTotal", 0),
                "Subtotal Depreciated": totals.get("SubtotalDepreciated", 0),
            })

    return rows


def write_summary_workbook(rows: List[Dict[str, Any]], out_path: str) -> str:
    if not rows:
        raise RuntimeError("No building rows were found in the valuation.")

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)

    df = pd.DataFrame(rows)
    generated_at = datetime.now().strftime("%Y-%m-%d %I:%M:%S %p")

    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name="Building_Value_Summary", startrow=2)

    wb = load_workbook(out_path)
    ws = wb["Building_Value_Summary"]

    ws["A1"] = "Generated"
    ws["B1"] = generated_at
    ws["A1"].font = Font(bold=True)
    ws["B1"].font = Font(bold=True)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws["B1"].alignment = Alignment(horizontal="left", vertical="center")

    end_row = ws.max_row
    end_col = ws.max_column
    header_row = 3
    data_start_row = 4

    # Style header
    for c in range(1, end_col + 1):
        cell = ws.cell(row=header_row, column=c)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A4"

    # Currency / numeric formatting
    money_cols = {
        "RCV",
        "ACV",
        "Exclusions",
        "Exclusions Depreciated",
        "SubTotal",
        "Subtotal Depreciated",
    }
    per_uom_cols = {"RCV Per UOM", "ACV Per UOM"}
    sf_cols = {"SF"}
    rounded_cols = {"RCV Rounded (000s)"}

    headers = [ws.cell(row=header_row, column=c).value for c in range(1, end_col + 1)]
    for c, h in enumerate(headers, start=1):
        if h in money_cols:
            for r in range(data_start_row, end_row + 1):
                ws.cell(row=r, column=c).number_format = '$#,##0.00'
        elif h in per_uom_cols:
            for r in range(data_start_row, end_row + 1):
                ws.cell(row=r, column=c).number_format = '$#,##0.00'
        elif h in sf_cols:
            for r in range(data_start_row, end_row + 1):
                ws.cell(row=r, column=c).number_format = '#,##0.00'
        elif h in rounded_cols:
            for r in range(data_start_row, end_row + 1):
                ws.cell(row=r, column=c).number_format = '#,##0'

    total_row = end_row + 1
    sum_cols = {
        "SF",
        "RCV Rounded (000s)",
        "RCV",
        "ACV",
        "Exclusions",
        "Exclusions Depreciated",
        "SubTotal",
        "Subtotal Depreciated",
    }

    ws.cell(row=total_row, column=1, value="Totals")
    ws.cell(row=total_row, column=1).font = Font(bold=True)
    ws.cell(row=total_row, column=1).alignment = Alignment(horizontal="left", vertical="center")

    for c, h in enumerate(headers, start=1):
        if h not in sum_cols:
            continue
        col_letter = ws.cell(row=header_row, column=c).column_letter
        ws.cell(row=total_row, column=c, value=f"=SUM({col_letter}{data_start_row}:{col_letter}{end_row})")
        ws.cell(row=total_row, column=c).font = Font(bold=True)
        ws.cell(row=total_row, column=c).alignment = Alignment(horizontal="center", vertical="center")
        if h in money_cols:
            ws.cell(row=total_row, column=c).number_format = '$#,##0.00'
        elif h in sf_cols:
            ws.cell(row=total_row, column=c).number_format = '#,##0.00'
        elif h in rounded_cols:
            ws.cell(row=total_row, column=c).number_format = '#,##0'

    # Widths
    for c in range(1, end_col + 1):
        max_len = max(len(str(ws.cell(row=r, column=c).value or "")) for r in range(1, min(total_row, 100) + 1))
        ws.column_dimensions[ws.cell(row=header_row, column=c).column_letter].width = min(max(14, max_len + 2), 32)

    # Table
    table_ref = f"A{header_row}:{ws.cell(row=end_row, column=end_col).column_letter}{end_row}"
    tab = Table(displayName="tblBuildingValueSummary", ref=table_ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleLight9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tab)

    for c in range(1, end_col + 1):
        ws.cell(row=header_row, column=c).font = Font(bold=True, color="FFFFFF")

    wb.save(out_path)
    return out_path


def main() -> None:
    # Usage:
    # python CoreLogic_BuildingValueSummary.py "C:\\path\\summary.xlsx" "test co. 31226.2"
    if len(sys.argv) < 3:
        raise RuntimeError(
            'Usage: python CoreLogic_BuildingValueSummary.py "C:\\path\\summary.xlsx" "Valuation Name"'
        )

    out_path = str(sys.argv[1]).strip()
    valuation_number = str(sys.argv[2]).strip()

    if not out_path:
        raise RuntimeError("Output workbook path is required.")
    if not valuation_number:
        raise RuntimeError("Valuation Name is required.")

    token = get_security_token()
    valuation_resp = get_valuation_by_policy_number(token, valuation_number)
    valuation = valuation_resp["Valuation"]

    rows = flatten_building_value_rows(valuation)
    written = write_summary_workbook(rows, out_path)
    print(f"Building value summary workbook built: {written}")


if __name__ == "__main__":
    main()
