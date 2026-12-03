"""Legacy CLI for simplified workbooks; all submission logic is shared.

New and legacy simplified workbooks can also be passed directly to
CoreLogic_Upload_Takeoffs.py. This module is retained for existing shortcuts.
"""
from CoreLogic_Upload_Takeoffs import (
    build_addvaluation_payload,
    main,
    read_data_input_rows,
)


def read_bulk_sections_rows(wb):
    return read_data_input_rows(wb)


def build_addvaluation_payload_bulk(token, intro_kv, section_rows, substructures_by_key):
    """Compatibility adapter for callers of the old simplified builder."""
    return build_addvaluation_payload(
        token, intro_kv, section_rows, {}, substructures_by_key
    )


if __name__ == "__main__":
    main()
