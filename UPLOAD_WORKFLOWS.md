# Unified valuation upload

Both the detailed (Takeoffs) and simplified workflows now compile the same
AddValuation request using CoreLogic_Upload_Takeoffs.py. The difference is input detail, not calculation logic.

| Workbook | Section sheet | Material overrides |
| --- | --- | --- |
| Detailed | Data_Input | Takeoff_Input (with existing lookups and Manifest) |
| New simplified | Data_Input | None |
| Legacy simplified | Simplified_Sections | None |

Substructures_Input is optional for both. Existing simplified Excel files
do not need to be converted. The old CoreLogic_Upload_Simplified.py command
is a thin compatibility adapter, and all launcher upload buttons use the same
engine. Result sheet names and columns are shared.

## Offline validation

On the development branch, the uploader defaults to offline validation:
it does not authenticate, submit a valuation or write results. The
new-location candidate correction sends an explicit null LocationProfile.
Server-side resolution still requires an approved controlled test; the live
path remains gated. No existing production valuation or workbook was changed.

Run the regression suite with the project's dependencies installed:

    python -m unittest discover -s tests -v

Fixtures are synthetic. The suite blocks HTTP calls.

## Remaining assumptions audit

The canonical detailed payload builder is intentionally unchanged by the
consolidation. Its defaults for fees, site conditions, depreciation,
construction quality, building geometry and dates still need separate
contract and business-rule review. Consolidation ensures that any future
correction applies equally to both input workflows. Do not treat these
remaining defaults as verified property data.
