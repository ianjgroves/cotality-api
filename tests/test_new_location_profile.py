"""Offline regression coverage for new-location defaulting (no Cotality calls)."""
import copy
import json
import os
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from contextlib import ExitStack
from unittest.mock import patch

import requests
import openpyxl

import CoreLogic_Upload_Takeoffs as takeoffs
import CoreLogic_Upload_Simplified as simplified


INTRO = {
    "Valuation Name": "Synthetic valuation",
    "Valuation Date": "2026-11-06",
    "Expiration Date": "2027-11-06",
    "Assigned User": "TEST_USER",
}
LAYOUTS = ("detailed", "simplified", "legacy")


def synthetic_rows():
    # These are fictional addresses, not Cotality geographic classifications.
    rows = []
    for i, (location, building, postal) in enumerate([
        ("Site A", "Building 1", "00501"),
        ("Site A", "Building 2", "00501"),
        ("Site B", "Building 1", "99999"),
    ], 3):
        rows.append({
            "_Row": i,
            "_Key": (location, building, "Section 1"),
            "Location Name": location,
            "Location #": 1 if location == "Site A" else 2,
            "Building Name": building,
            "Section Name": "Section 1",
            "Address": "Fictional Street",
            "City": "Test City",
            "State": "ZZ",
            "Country Code": "USA",
            "Post Code": postal,
            "HQ": "Yes" if location == "Site A" else "No",
            "Building Type": 2,
            "# Stories": 1,
            "Gross SF": 10000,
            "Year Built": 2000,
            "Occupancy Code": 1000,
            "Occupancy %": 100,
            "Story Height": 12,
            "Construction Type": 2,
            "Construction %": 100,
            "Measured Perimeter": 400,
        })
    return rows


def make_workbook(layout, material=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Simplified_Sections" if layout == "legacy" else "Data_Input"
    rows = synthetic_rows()
    headers = [key for key in rows[0] if not key.startswith("_")]
    ws.append(["Synthetic input"])
    ws.append(headers)
    for row in rows:
        ws.append([row[key] for key in headers])
    intro = wb.create_sheet("Intro")
    intro.append(["Field", "Value"])
    for key, value in INTRO.items():
        intro.append([key, value])
    if layout == "detailed":
        materials = wb.create_sheet("Lookups_Materials")
        materials.append(["ItemId", "GroupId", "ItemDescription"])
        materials.append([100, 200, "Synthetic material"])
        manifest = wb.create_sheet("Manifest")
        manifest.append(["GroupDescription", "GroupId", "ValueType", "ValueSource"])
        manifest.append(["Synthetic category", 200, 1, "Quantity"])
        takeoff = wb.create_sheet("Takeoff_Input")
        takeoff.append(["Location", "Building", "Section", "Category", "Material", "ItemId", "Quantity", "UOM"])
        if material:
            takeoff.append(["Site A", "Building 1", "Section 1", "Synthetic category", "Synthetic material", 100, 4, "each"])
    sub = wb.create_sheet("Substructures_Input")
    sub.append(["Location", "Building", "Section", "Substructure Type", "Area SF"])
    sub.append(["Site A", "Building 1", "Section 1", "Crawlspace", 400])
    return wb


class NewLocationTests(unittest.TestCase):
    def setUp(self):
        blocked = patch.object(
            requests.sessions.Session, "request",
            side_effect=AssertionError("HTTP calls forbidden in regression tests"),
        )
        self.http = blocked.start()
        self.addCleanup(blocked.stop)
        self.addCleanup(self.http.assert_not_called)
        for key, value in (
            ("LOGON", "TEST_USER"), ("COMPANY_ID", "TEST_COMPANY"),
            ("ASSIGNED_USER", "TEST_USER"), ("PASSWORD", "TEST_ONLY"),
        ):
            override = patch.object(takeoffs, key, value)
            override.start()
            self.addCleanup(override.stop)

    def test_new_location_profile_is_explicit_json_null(self):
        for layout in LAYOUTS:
            with self.subTest(layout=layout):
                payload, _ = takeoffs.build_workbook_payload(make_workbook(layout), "TEST_TOKEN")
                locations = json.loads(json.dumps(payload))["Valuation"]["Locations"]
                self.assertEqual(len(locations), 2)
                for location in locations:
                    self.assertIn("LocationProfile", location)
                    self.assertIsNone(location["LocationProfile"])
                    self.assertEqual(location["ID"], 0)
                self.assertTrue(payload["CalculateValuation"])

    def test_addresses_and_building_hierarchy_are_preserved(self):
        for layout in LAYOUTS:
            with self.subTest(layout=layout):
                payload, _ = takeoffs.build_workbook_payload(make_workbook(layout))
                locations = payload["Valuation"]["Locations"]
                self.assertEqual([l["Address"]["PostalCode"] for l in locations], ["00501", "99999"])
                self.assertEqual([len(l["Buildings"]) for l in locations], [2, 1])
                for location in locations:
                    self.assertFalse(location["IsParticipateInContents"])
                    for building in location["Buildings"]:
                        section = building["Sections"][0]
                        self.assertEqual(section["GrossFloorArea"], 10000)
                        self.assertEqual(section["GrossPerimeter"], 400)
                        self.assertEqual(section["GrossPerimeterType"], 1)
                        self.assertEqual(section["Occupancies"]["Occupancies"][0]["Height"], 12)
                        self.assertEqual(section["ConstructionTypes"]["ConstructionTypes"][0]["ConstructionCode"], "2")

    def test_equal_sections_generate_identical_requests(self):
        payloads = [takeoffs.build_workbook_payload(make_workbook(layout)) for layout in LAYOUTS]
        self.assertEqual(payloads[0], payloads[1])
        self.assertEqual(payloads[0], payloads[2])

    def test_detailed_materials_are_the_only_optional_difference(self):
        detailed, warnings = takeoffs.build_workbook_payload(make_workbook("detailed", material=True))
        simple, _ = takeoffs.build_workbook_payload(make_workbook("simplified"))
        section = detailed["Valuation"]["Locations"][0]["Buildings"][0]["Sections"][0]
        self.assertEqual(section["SectionSubstructureAreas"], [{"AreaID": 3, "Area": 400.0}])
        self.assertEqual([(x["ItemID"], x["Value"]) for x in section["Materials"]], [(100, 4)])
        section["Materials"] = []
        self.assertEqual(detailed, simple)
        self.assertEqual(warnings, [])

    def test_legacy_compatibility_adapter_delegates(self):
        rows = synthetic_rows()
        original = copy.deepcopy(rows)
        self.assertIs(simplified.main, takeoffs.main)
        self.assertEqual(
            simplified.build_addvaluation_payload_bulk("TEST_TOKEN", INTRO, rows, {}),
            takeoffs.build_addvaluation_payload("TEST_TOKEN", INTRO, rows, {}, {}),
        )
        self.assertEqual(rows, original)
        self.assertEqual(simplified.read_bulk_sections_rows(make_workbook("legacy"))[0]["_Key"], rows[0]["_Key"])

    def test_common_builder_preserves_explicit_fees_and_rounds_perimeter(self):
        payloads = []
        for layout in LAYOUTS:
            wb = make_workbook(layout)
            ws = wb["Simplified_Sections" if layout == "legacy" else "Data_Input"]
            c = ws.max_column + 1
            ws.cell(2, c, "Architect")
            ws.cell(2, c + 1, "OverheadAndProfit")
            for row in range(3, ws.max_row + 1):
                ws.cell(row, c, 8.5)
                ws.cell(row, c + 1, 17.0)
            perimeter_col = next(cell.column for cell in ws[2] if cell.value == "Measured Perimeter")
            ws.cell(3, perimeter_col, 399.7)
            payload, _ = takeoffs.build_workbook_payload(wb)
            section = payload["Valuation"]["Locations"][0]["Buildings"][0]["Sections"][0]
            self.assertEqual(section["Architect"], 8.5)
            self.assertEqual(section["OverheadAndProfit"], 17.0)
            self.assertEqual(section["GrossPerimeter"], 400)
            payloads.append(payload)
        self.assertEqual(payloads[0], payloads[1])
        self.assertEqual(payloads[0], payloads[2])

    def test_ambiguous_workbook_is_rejected(self):
        wb = make_workbook("simplified")
        wb.create_sheet("Simplified_Sections")
        with self.assertRaisesRegex(RuntimeError, "exactly one"):
            takeoffs.build_workbook_payload(wb)

    def test_detailed_missing_takeoff_tab_is_rejected(self):
        wb = make_workbook("detailed", material=True)
        del wb["Takeoff_Input"]
        with self.assertRaisesRegex(RuntimeError, "missing Takeoff_Input"):
            takeoffs.build_workbook_payload(wb)

    def test_orphan_material_or_substructure_is_rejected(self):
        for tab in ("Takeoff_Input", "Substructures_Input"):
            wb = make_workbook("detailed", material=True)
            wb[tab]["A2"] = "No matching location"
            with self.subTest(tab=tab), self.assertRaisesRegex(RuntimeError, tab + " references"):
                takeoffs.build_workbook_payload(wb)

    def run_main_offline(self, layout, dry_run):
        wb = make_workbook(layout)
        with ExitStack() as stack:
            stack.enter_context(patch.object(takeoffs, "DRY_RUN", dry_run))
            load = stack.enter_context(patch.object(takeoffs.openpyxl, "load_workbook", return_value=wb))
            stack.enter_context(patch.object(sys, "argv", ["upload", "fictional.xlsx"]))
            stack.enter_context(patch.dict(os.environ, {"MSB_ALLOW_UNVERIFIED_LOCATION_PROFILE": "0"}))
            stack.enter_context(patch("builtins.open", side_effect=AssertionError("No output writes")))
            token = stack.enter_context(patch.object(takeoffs, "get_security_token", side_effect=AssertionError("No authentication")))
            submit = stack.enter_context(patch.object(takeoffs, "post_addvaluation", side_effect=AssertionError("No submission")))
            if dry_run:
                takeoffs.main()
            else:
                with self.assertRaisesRegex(RuntimeError, "has not been verified"):
                    takeoffs.main()
            token.assert_not_called()
            submit.assert_not_called()
            load.assert_called_once_with("fictional.xlsx", data_only=True)

    def test_dry_run_never_authenticates_or_writes(self):
        for layout in LAYOUTS:
            with self.subTest(layout=layout):
                self.run_main_offline(layout, True)

    def test_unverified_live_path_is_blocked_before_authentication(self):
        for layout in LAYOUTS:
            with self.subTest(layout=layout):
                self.run_main_offline(layout, False)

    def test_launcher_uses_same_upload_route(self):
        from corelogic_launcher import LauncherApp, UPLOAD_TAKEOFFS
        from unittest.mock import Mock
        launcher = Mock()
        LauncherApp.upload_simplified(launcher)
        launcher.upload_takeoffs_or_update.assert_called_once_with()
        self.assertEqual(UPLOAD_TAKEOFFS, "CoreLogic_Upload_Takeoffs.py")

    def test_common_results_schema(self):
        response = {"Valuation": {"ID": 123, "Totals": {"Rcv": 100000}, "Locations": []}}
        expected = ["Results_Summary", "Results_Buildings", "Results_Sections",
                    "Results_Materials_Applied", "Results_RawJSON"]
        for layout in LAYOUTS:
            wb = make_workbook(layout)
            with patch.object(takeoffs, "WRITE_RAW_JSON", True):
                takeoffs.write_results_to_workbook(wb, response, ["Synthetic warning"], None)
            self.assertEqual([name for name in wb.sheetnames if name.startswith("Results_")], expected)
            self.assertEqual(wb["Results_Summary"]["B2"].value, 123)

    def test_new_simplified_template_uses_common_data_input(self):
        import CoreLogic_TemplateBuilder as templates
        with TemporaryDirectory() as directory:
            path = str(Path(directory) / "synthetic.xlsx")
            occs = {"Data": [{"Id": 1, "Description": "Synthetic group", "BuildingType": 2,
                       "Occupancies": [{"Code": 1000, "Description": "Synthetic occupancy", "StoryHeight": 12}]}]}
            templates.export_bulk_sections_workbook({}, occs, [{"Logon": "TEST_USER"}], path, "Synthetic valuation")
            wb = openpyxl.load_workbook(path)
            try:
                self.assertIn("Data_Input", wb.sheetnames)
                self.assertNotIn("Simplified_Sections", wb.sheetnames)
                self.assertNotIn("Takeoff_Input", wb.sheetnames)
                self.assertEqual([c.value for c in wb["Data_Input"][2]], [x["header"] for x in templates.DATA_INPUT_SPEC])
                self.assertIn("tblDataInput", wb["Data_Input"].tables)
                self.assertEqual(wb["Data_Input"].sheet_state, "visible")
                self.assertEqual(wb["Lookups_Occupancies"].sheet_state, "hidden")
                # Populate a synthetic record, including a code value (Excel would cache the formula).
                row = synthetic_rows()[0]
                for col, cell in enumerate(wb["Data_Input"][2], 1):
                    wb["Data_Input"].cell(3, col, row.get(cell.value))
                for item in wb["Intro"].iter_rows(min_row=2):
                    if item[0].value in INTRO:
                        item[1].value = INTRO[item[0].value]
                wb.save(path)
                with_values = openpyxl.load_workbook(path, data_only=True)
                try:
                    payload, _ = takeoffs.build_workbook_payload(with_values)
                finally:
                    with_values.close()
                self.assertEqual(payload["Valuation"]["Locations"][0]["Name"], "Site A")
                self.assertEqual(payload["Valuation"]["Locations"][0]["Buildings"][0]["Sections"][0]["Materials"], [])
            finally:
                wb.close()


if __name__ == "__main__":
    unittest.main()
