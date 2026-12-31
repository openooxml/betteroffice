import dataclasses
import hashlib
import json
import re
from pathlib import Path

import pytest

from betteroffice_xlsx import Workbook

ROOT = Path(__file__).resolve().parents[3]
PARITY = ROOT / "parity" / "xlsx"
EXPORT_OPTIONS = {
    "scope": "scope",
    "includeHiddenSheets": "include_hidden_sheets",
    "includeHiddenRows": "include_hidden_rows",
    "includeHiddenColumns": "include_hidden_columns",
    "includeDefinedNames": "include_defined_names",
    "includeHiddenNames": "include_hidden_names",
    "maxCells": "max_cells",
    "maxBytes": "max_bytes",
}


def map_strings(value, transform):
    if isinstance(value, str):
        return transform(value)
    if isinstance(value, list):
        return [map_strings(item, transform) for item in value]
    if isinstance(value, dict):
        return {key: map_strings(value[key], transform) for key in sorted(value)}
    return value


def history_state(workbook):
    state = workbook.history()
    return {
        "canUndo": state.can_undo,
        "canRedo": state.can_redo,
        "undoDepth": state.undo_depth,
        "redoDepth": state.redo_depth,
    }


def mutation_result(result):
    return {
        "applied": result.applied,
        "changed": sorted(result.changed),
        "limitedCells": sorted(result.limited),
    }


def export_options(args):
    return {EXPORT_OPTIONS[key]: value for key, value in args.items()}


def saved_bytes(workbook):
    saved = workbook.save_with_warnings()
    return {
        "sha256": hashlib.sha256(saved.bytes).hexdigest(),
        "byteLength": len(saved.bytes),
        "warnings": [
            {key: value for key, value in dataclasses.asdict(warning).items() if value is not None}
            for warning in saved.warnings
        ],
    }


def includes_target(step, target):
    return "targets" not in step or target in step["targets"]


def normalize_versions(value, expected, versions):
    if isinstance(value, str) and re.fullmatch(r"[0-9a-f]{32}-[0-9]+", value):
        for token, version in versions.items():
            if version == value:
                return token
        if not isinstance(expected, str) or not re.fullmatch(r"<version:([1-9][0-9]*)>", expected):
            raise AssertionError("Version is missing from the golden")
        if expected in versions:
            raise AssertionError("Different versions share a golden token")
        versions[expected] = value
        return expected
    if isinstance(value, list):
        reference = expected if isinstance(expected, list) else []
        return [
            normalize_versions(item, reference[index] if index < len(reference) else None, versions)
            for index, item in enumerate(value)
        ]
    if isinstance(value, dict):
        reference = expected if isinstance(expected, dict) else {}
        return {
            key: normalize_versions(value[key], reference.get(key), versions)
            for key in sorted(value)
        }
    return value


def refusal(call):
    try:
        call()
    except Exception as error:
        return {"error": str(error)}
    raise AssertionError("expected the call to fail")


def run():
    script = json.loads((PARITY / "script.json").read_text(encoding="utf-8"))
    expected = json.loads((PARITY / "expected.json").read_text(encoding="utf-8"))
    assert len(expected) == len(script["steps"]), "Golden step count differs"
    now_serial = script["calculation"]["nowSerial"]
    workbook = Workbook.open_recalculated(
        (ROOT / script["fixture"]).read_bytes(), now_serial=now_serial
    )

    def open_fixture(args):
        nonlocal workbook
        workbook = Workbook.open_recalculated(
            (ROOT / args["fixture"]).read_bytes(), now_serial=now_serial
        )
        return None

    def remove_newest_conditional_format(args):
        rules = workbook.conditional_formats(args["sheet"])
        newest = max(rules, key=lambda rule: rule["priority"])
        op = {"type": "removeConditionalFormat", "sheet": args["sheet"], "id": newest["id"]}
        return mutation_result(workbook.apply_ops([op], now_serial=now_serial))

    def open_collaborative(args):
        nonlocal workbook
        workbook = Workbook.open_collaborative(
            (ROOT / args["fixture"]).read_bytes(), client_id=args["clientId"]
        )
        return None

    operations = {
        "open": open_fixture,
        "openCollaborative": open_collaborative,
        "sheetNames": lambda args: workbook.sheet_names,
        "sheetInfo": lambda args: workbook.sheet_info(),
        "calculationStatus": lambda args: workbook.calculation_status(),
        "cell": lambda args: workbook.cell(args["sheet"], args["row"], args["col"]),
        "listDefinedNames": lambda args: workbook.list_defined_names(args),
        "conditionalFormats": lambda args: workbook.conditional_formats(args["sheet"]),
        "dataValidations": lambda args: workbook.data_validations(args["sheet"], args.get("range")),
        "rangeCells": lambda args: workbook.range_cells(args["sheet"], args["range"]),
        "searchText": lambda args: workbook.search_text(
            args["query"],
            case_sensitive=args.get("options", {}).get("caseSensitive", False),
            limit=args.get("options", {}).get("limit"),
        ),
        "selectionFormatting": lambda args: workbook.selection_formatting(
            args["sheet"], args["range"]
        ),
        "charts": lambda args: workbook.charts(args["sheet"]),
        "version": lambda args: workbook.version(),
        "readCells": lambda args: workbook.read_cells(args),
        "findText": lambda args: workbook.find_text(args),
        "validateEdits": lambda args: workbook.validate_edits(args),
        "applyEdits": lambda args: workbook.apply_edits(args),
        "applyOps": lambda args: mutation_result(
            workbook.apply_ops(args["ops"], now_serial=now_serial)
        ),
        "removeNewestConditionalFormat": remove_newest_conditional_format,
        "moveRange": lambda args: mutation_result(
            workbook.move_range(
                args["sheet"], args["source"], args["destination"], now_serial=now_serial
            )
        ),
        "setHyperlink": lambda args: mutation_result(
            workbook.set_hyperlink(args["sheet"], args["hyperlink"], now_serial=now_serial)
        ),
        "removeHyperlink": lambda args: mutation_result(
            workbook.remove_hyperlink(args["sheet"], args["range"], now_serial=now_serial)
        ),
        "editCharts": lambda args: mutation_result(
            workbook.edit_charts(args["edits"], now_serial=now_serial)
        ),
        "moveChart": lambda args: mutation_result(
            workbook.move_chart(
                args["sheet"], args["chart"], args["dx"], args["dy"], now_serial=now_serial
            )
        ),
        "captureFormat": lambda args: workbook.capture_format(args["sheet"], args["range"]),
        "applyFormat": lambda args: mutation_result(
            workbook.apply_format(
                args["sheet"], args["range"], args["format"], now_serial=now_serial
            )
        ),
        "historyState": lambda args: history_state(workbook),
        "undo": lambda args: mutation_result(workbook.undo(now_serial=now_serial)),
        "redo": lambda args: mutation_result(workbook.redo(now_serial=now_serial)),
        "exportStructured": lambda args: workbook.export_structured(**export_options(args)),
        "exportMarkdown": lambda args: workbook.export_markdown(
            **export_options(args["options"]), markdown_options=args["markdownOptions"]
        ),
        "save": lambda args: saved_bytes(workbook),
    }
    versions = {}

    def resolve(value):
        match = re.fullmatch(r"<version:([1-9][0-9]*)>", value)
        if match is None:
            return value
        if value not in versions:
            raise ValueError(f"Unknown version reference {value}")
        return versions[value]

    results = []
    for index, step in enumerate(script["steps"]):
        if not includes_target(step, "python"):
            continue
        op = step["op"]
        if op not in operations:
            raise AssertionError(f"Unknown parity op {op} at step {index}")
        try:
            args = map_strings(step["args"], resolve)
            if step.get("expectError") is True:
                result = refusal(lambda: operations[op](args))
            else:
                result = operations[op](args)
            results.append({
                "op": op,
                "result": normalize_versions(result, expected[index]["result"], versions),
            })
        except Exception as error:
            raise AssertionError(f"Parity step {index} ({op}) failed") from error
    return results


def assert_json_equal(expected, actual, path="$"):
    if type(expected) is bool or type(actual) is bool:
        if type(expected) is bool and type(actual) is bool and expected == actual:
            return
    elif type(expected) in (int, float) and type(actual) in (int, float):
        if expected == actual:
            return
    elif isinstance(expected, dict) and isinstance(actual, dict):
        if expected.keys() == actual.keys():
            for key in sorted(expected):
                assert_json_equal(expected[key], actual[key], f"{path}[{json.dumps(key)}]")
            return
    elif isinstance(expected, list) and isinstance(actual, list):
        if len(expected) == len(actual):
            for index, (expected_item, actual_item) in enumerate(zip(expected, actual)):
                assert_json_equal(expected_item, actual_item, f"{path}[{index}]")
            return
    elif type(expected) is type(actual) and expected == actual:
        return
    raise AssertionError(
        f"JSON mismatch at {path}\n"
        f"- expected: {json.dumps(expected, indent=2, ensure_ascii=False)}\n"
        f"+ actual: {json.dumps(actual, indent=2, ensure_ascii=False)}"
    )


@pytest.mark.parametrize(
    "expected,actual,path",
    [
        (True, 1, "$"),
        (1, True, "$"),
        (False, 0.0, "$"),
        (0.0, False, "$"),
        ({"result": [True]}, {"result": [1]}, '$["result"][0]'),
        ({"result": [1, 2]}, {"result": [2, 1]}, '$["result"][0]'),
        ({"result": [1]}, {"result": []}, '$["result"]'),
        ({"result": {"value": 1}}, {"result": {"other": 1}}, '$["result"]'),
    ],
)
def test_json_comparison_reports_mismatch_path(expected, actual, path):
    with pytest.raises(AssertionError) as error:
        assert_json_equal(expected, actual)
    assert f"JSON mismatch at {path}\n" in str(error.value)


def test_json_comparison_accepts_equal_numbers_and_booleans():
    assert_json_equal(
        {"numbers": [1, 2.5], "booleans": [True, False], "empty": None},
        {"empty": None, "booleans": [True, False], "numbers": [1.0, 2.5]},
    )


def test_scripted_api_parity_matches_shared_golden():
    actual = run()
    script = json.loads((PARITY / "script.json").read_text(encoding="utf-8"))
    expected = json.loads((PARITY / "expected.json").read_text(encoding="utf-8"))
    expected = [
        result for step, result in zip(script["steps"], expected)
        if includes_target(step, "python")
    ]
    assert_json_equal(expected, actual)


def test_step_targets_default_to_all_and_filter_explicit_lists():
    assert includes_target({"op": "version"}, "python")
    assert includes_target({"op": "version", "targets": ["python"]}, "python")
    assert not includes_target({"op": "cell", "targets": ["ts", "rust"]}, "python")


def test_version_normalization_preserves_golden_tokens_after_skipped_steps():
    version = "0123456789abcdef0123456789abcdef-0"
    versions = {}
    assert normalize_versions({"version": version}, {"version": "<version:3>"}, versions) == {
        "version": "<version:3>"
    }
    assert versions == {"<version:3>": version}
    with pytest.raises(AssertionError, match="Different versions"):
        normalize_versions("abcdef0123456789abcdef0123456789-0", "<version:3>", versions)
