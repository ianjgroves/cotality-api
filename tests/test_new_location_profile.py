"""Offline regression coverage for new-location defaulting (no Cotality calls)."""
import copy
import json
import os
import sys
import unittest
from contextlib import ExitStack
from unittest.mock import patch

import requests

import CoreLogic_Upload_Takeoffs as takeoffs
import CoreLogic_Upload_Simplified as simplified


INTRO = {
    "Valuation Name": "Synthetic valuation",
    "Valuation Date": "2026-11-06",
    "Expiration Date": "2027-11-06",
    "Assigned User": "TEST_USER",
}
UPLOADERS = (takeoffs, simplified)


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


def build(module, rows):
    if module is takeoffs:
        return module.build_addvaluation_payload(
            "TEST_TOKEN", INTRO, rows, {}, {}
        )
    return module.build_addvaluation_payload_bulk(
        "TEST_TOKEN", INTRO, rows, {}
    )


class NewLocationTests(unittest.TestCase):
    def setUp(self):
        blocked = patch.object(
            requests.sessions.Session, "request",
            side_effect=AssertionError("HTTP calls forbidden in regression tests"),
        )
        self.http = blocked.start()
        self.addCleanup(blocked.stop)
        for module in UPLOADERS:
            for key, value in (
                ("LOGON", "TEST_USER"), ("COMPANY_ID", "TEST_COMPANY"),
                ("ASSIGNED_USER", "TEST_USER"), ("PASSWORD", "TEST_ONLY"),
            ):
                override = patch.object(module, key, value)
                override.start()
                self.addCleanup(override.stop)
        self.addCleanup(self.http.assert_not_called)

    def test_new_location_profile_is_explicit_json_null(self):
        for module in UPLOADERS:
            with self.subTest(uploader=module.__name__):
                rows = synthetic_rows()
                original = copy.deepcopy(rows)
                payload = json.loads(json.dumps(build(module, rows)))
                locations = payload["Valuation"]["Locations"]
                self.assertEqual(len(locations), 2)
                for location in locations:
                    self.assertIn("LocationProfile", location)
                    self.assertIsNone(location["LocationProfile"])
                    self.assertEqual(location["ID"], 0)
                self.assertEqual(rows, original)
                self.assertTrue(payload["CalculateValuation"])

    def test_addresses_and_building_hierarchy_are_preserved(self):
        for module in UPLOADERS:
            with self.subTest(uploader=module.__name__):
                locations = build(module, synthetic_rows())["Valuation"]["Locations"]
                self.assertEqual([l["Address"]["PostalCode"] for l in locations],
                                 ["00501", "99999"])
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

    def run_main_offline(self, module, dry_run):
        with ExitStack() as stack:
            def mock(name, **kwargs):
                return stack.enter_context(patch.object(module, name, **kwargs))
            mock("DRY_RUN", new=dry_run)
            mock("read_intro_kv", return_value=INTRO)
            mock("read_data_input_rows" if module is takeoffs else
                 "read_bulk_sections_rows", return_value=synthetic_rows())
            mock("read_substructure_rows", return_value=[])
            mock("normalize_substructures_by_section",
                 return_value=({}, []) if module is takeoffs else {})
            if module is takeoffs:
                for name in ("read_material_lookup", "read_manifest_map", "read_takeoff_rows"):
                    mock(name, return_value={})
                mock("normalize_takeoff_by_section", return_value=({}, []))
            stack.enter_context(patch.object(module.openpyxl, "load_workbook"))
            stack.enter_context(patch.object(sys, "argv", ["upload", "fictional.xlsx"]))
            stack.enter_context(patch.dict(os.environ, {"MSB_ALLOW_UNVERIFIED_LOCATION_PROFILE": "0"}))
            stack.enter_context(patch("builtins.open", side_effect=AssertionError("No output writes")))
            token = mock("get_security_token", side_effect=AssertionError("No authentication"))
            submit = mock("post_addvaluation", side_effect=AssertionError("No submission"))
            if dry_run:
                module.main()
            else:
                with self.assertRaisesRegex(RuntimeError, "has not been verified"):
                    module.main()
            token.assert_not_called()
            submit.assert_not_called()

    def test_dry_run_never_authenticates_or_writes(self):
        for module in UPLOADERS:
            with self.subTest(uploader=module.__name__):
                self.run_main_offline(module, True)

    def test_unverified_live_path_is_blocked_before_authentication(self):
        for module in UPLOADERS:
            with self.subTest(uploader=module.__name__):
                self.run_main_offline(module, False)


if __name__ == "__main__":
    unittest.main()
