import pytest
from backend.core.scope import Scope


def test_range_guard_rejects_partial_overlap_and_file_switch():
    scope = Scope(file_id="f", kind="range", sheet="Data", selection="B2:C4")
    scope.check("update_cells", {"file_id":"f", "sheet":"Data", "updates":{"C4":4}})
    for args in ({"sheet":"Data", "updates":{"C4":4,"D4":5}}, {"sheet":"Elsewhere", "updates":{"B2":1}}):
        with pytest.raises(ValueError):
            scope.check("update_cells", {"file_id":"f", **args})
    with pytest.raises(ValueError):
        scope.check("delete_sheet", {"file_id":"f", "sheet":"Data"})
    with pytest.raises(ValueError):
        scope.check("update_cells", {"file_id":"other", "sheet":"Data", "updates":{"B2":1}})
