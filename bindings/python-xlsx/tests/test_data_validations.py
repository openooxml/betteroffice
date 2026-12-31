import pytest
from betteroffice_xlsx import Workbook


def target(a1):
    return {"sheetId": "sheet:0", "range": {"kind": "a1", "a1": a1}}


def test_a_rule_is_added_read_saved_replaced_and_removed(sample_bytes):
    workbook = Workbook.open(sample_bytes)
    rule = {"type": "list", "values": ["Yes", "No"], "prompt": "Pick one"}
    step = {"op": "addDataValidation", "target": target("K1:K9"), "rule": rule}
    assert workbook.apply_edits({"expectVersion": workbook.version(), "steps": [step]})["ok"]

    reopened = Workbook.open(workbook.save())
    (found,) = reopened.data_validations(0, "K3")
    assert found["ranges"] == ["K1:K9"]
    assert found["extension"] is False
    assert found["rule"].items() >= rule.items()

    cells = {"start": {"row": 0, "col": 10}, "end": {"row": 3, "col": 10}}
    whole = {"type": "whole", "operator": "greaterThan", "formula1": "0"}
    reopened.apply_ops(
        [{"type": "addDataValidation", "sheet": 0, "range": cells, "rule": whole}]
    )
    assert [item["ranges"] for item in reopened.data_validations(0, "K1:K9")] == [
        ["K5:K9"],
        ["K1:K4"],
    ]
    reopened.apply_ops([{"type": "removeDataValidation", "sheet": 0, "range": cells}])
    assert [item["ranges"] for item in reopened.data_validations(0, "K1:K9")] == [["K5:K9"]]
    reopened.undo()
    assert len(reopened.data_validations(0, "K1:K9")) == 2

    with pytest.raises(ValueError):
        reopened.data_validations(0, "nowhere")
    long = {"type": "list", "values": ["x" * 256]}
    refused = workbook.apply_edits(
        {"expectVersion": workbook.version(), "steps": [{**step, "rule": long}]}
    )
    assert refused["failure"]["code"] == "invalid-step"
