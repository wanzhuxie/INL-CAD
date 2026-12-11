from __future__ import annotations

import csv
import json
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, Optional

import pandas as pd
from openpyxl import load_workbook


HERE = Path(__file__).resolve().parent
TEST_DIR = HERE.parent                     # .../Test data and processing
GT_PATH = TEST_DIR / "Test data.xlsx"
RESULT_DIR = TEST_DIR
SCHEMA_PATH = (TEST_DIR.parent / "Dify workflow app & Knowledge base functions"
               / "INLCAD_functions.txt")
OUT_DIR = HERE

SUMMARY_PATH = OUT_DIR / "first_round_summary.xlsx"
SUPPLEMENT_PLAN_PATH = OUT_DIR / "supplement_turn2_plan.xlsx"


# ---------------------------------------------------------------------------
# Schema parsing
# ---------------------------------------------------------------------------


def parse_schema(path: Path) -> Dict[str, Dict[str, Dict[str, Any]]]:
    text = path.read_text(encoding="utf-8", errors="replace")
    functions: Dict[str, Dict[str, Dict[str, Any]]] = {}
    current: Optional[Dict[str, Any]] = None

    func_re = re.compile(r'^\s*"Function"\s*:\s*"([^"]+)"')
    field_re = re.compile(
        r'^\s*"([A-Za-z0-9_]+)"\s*:\s*([^,\n]*),?\s*//\s*(Required|Optional)(?:\s+@?(.*))?'
    )

    def parse_default(raw: str) -> Any:
        raw = raw.strip().rstrip(",").strip()
        if raw in ("", '""', "''"):
            return ""
        if raw.startswith('"') and raw.endswith('"'):
            return raw[1:-1]
        low = raw.lower()
        if low == "true":
            return True
        if low == "false":
            return False
        try:
            if "." in raw:
                return float(raw)
            return int(raw)
        except ValueError:
            return raw

    for line in text.splitlines():
        fm = func_re.search(line)
        if fm:
            current = {"name": fm.group(1), "fields": {}}
            functions[current["name"]] = current
            continue
        if current is None:
            continue
        m = field_re.match(line)
        if not m:
            continue
        field_name, raw_default, req_opt, comment = (
            m.group(1),
            m.group(2),
            m.group(3),
            m.group(4) or "",
        )
        if field_name == "Function":
            continue
        doc_default = None
        dm = re.search(
            r"default(?:\s+value)?\s+is\s+(.+?)(?:[.\n]|$)",
            comment,
            re.IGNORECASE,
        )
        if dm:
            doc_default = parse_default(dm.group(1).strip())
        elif re.search(
            r"default(?:\s+(?:is|are))?\s+(?:the\s+)?currently\s+selected",
            comment,
            re.IGNORECASE,
        ):
            doc_default = "CurrentSelected"
        current["fields"][field_name] = {
            "required": req_opt == "Required",
            "default": parse_default(raw_default),
            "doc_default": doc_default,
        }

    return functions


SCHEMA = parse_schema(SCHEMA_PATH)


# ---------------------------------------------------------------------------
# JSON parsing and classification
# ---------------------------------------------------------------------------


def parse_json(value: Any) -> Any:
    if isinstance(value, dict):
        return value
    if value is None:
        return None
    if not isinstance(value, str):
        return None
    s = value.strip()
    if not s:
        return None
    if s.startswith("```"):
        lines = s.splitlines()
        if lines and lines[0].strip().startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        s = "\n".join(lines).strip()
    try:
        return json.loads(s)
    except Exception:
        return None


def is_warning(value: Any) -> bool:
    return isinstance(value, str) and value.strip().startswith("##Warning##")


def classify_answer(answer: Any) -> str:
    if is_warning(answer):
        return "warning"
    if parse_json(answer) is not None:
        return "json"
    if isinstance(answer, str) and answer.strip() == "":
        return "empty"
    return "unparseable"


# ---------------------------------------------------------------------------
# Semantic comparison
# ---------------------------------------------------------------------------


def _is_number(value: Any) -> bool:
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return True
    if not isinstance(value, str):
        return False
    try:
        float(value)
        return True
    except (TypeError, ValueError):
        return False


def _to_number(value: Any) -> Any:
    if isinstance(value, bool):
        return None
    try:
        f = float(value)
        if f.is_integer():
            return int(f)
        return f
    except (TypeError, ValueError):
        return None


def _default_aliases(fn: str, field: str, value: Any) -> Any:
    if not isinstance(value, str):
        return value
    v = value.strip()
    low = v.lower()
    if low in {"true", "recursive"}:
        return True
    if low in {"false", "solid", "surface"}:
        return False
    if low == "medium":
        return 2
    if low == "through cut":
        return 9999
    num = _to_number(v)
    if num is not None:
        return num
    if fn == "CreateExtrusion" and field == "IsSolid" and low == "surface":
        return False
    if fn == "AnnotateBalloon" and field == "IsRecursive" and low == "recursive":
        return True
    if fn == "ExtractPointCloud" and field == "PointCloudDensity" and low == "medium":
        return 2
    return v


def _canon_string(value: Any, field: str) -> Any:
    if not isinstance(value, str):
        return value
    s = value.strip()
    s = re.sub(r"\s*;\s*", ";", s)
    s = re.sub(r"\(\s*", "(", s)
    s = re.sub(r"\s*\)", ")", s)
    s = re.sub(r"\s*,\s*", ",", s)
    s = re.sub(r"\s*:\s*", ":", s)
    s = re.sub(
        r"\(([^()]*?)\)",
        lambda m: "(" + re.sub(r"\s+", ",", m.group(1).strip()) + ")",
        s,
    )
    if field in {
        "PointList",
        "Connectors",
        "Lines",
        "Points",
        "WireNameList",
        "PassingPoints",
        "SectionNames",
        "InputParamNames",
    }:
        s = s.replace(",", ";")
    s = re.sub(r"\.+$", "", s)
    if field == "KeyValuePairs":
        s = re.sub(r"(?<=\d)%", "", s)
    if field == "FormulaExpression":
        s = re.sub(r"\s+", "", s)
        s = re.sub(r"(?<=[0-9A-Za-z_\)])(?=[A-Za-z\(])", "*", s)
    if field in {
        "Colors",
        "PointList",
        "Connectors",
        "Lines",
        "Points",
        "WireNameList",
        "PassingPoints",
        "SectionNames",
    }:
        s = s.rstrip(";")
    return s


def _field_is_case_insensitive(field: str) -> bool:
    return field in {
        "KeyValuePairs",
        "PropertyNames",
        "AttrNames",
        "PropertyKeyValuePairs",
        "Colors",
    }


def _values_equal(a: Any, b: Any, fn: str, field: str) -> bool:
    if _is_number(a) and _is_number(b):
        return _to_number(a) == _to_number(b)

    a2 = _canon_string(a, field)
    b2 = _canon_string(b, field)
    if a2 == b2:
        return True
    if _field_is_case_insensitive(field) and isinstance(a2, str) and isinstance(b2, str):
        return a2.lower() == b2.lower()
    return False


def _is_default_like(value: Any, fn: str, field: str, info: Dict[str, Any]) -> bool:
    if value is None or value == "":
        return True
    candidates = []
    raw_default = info.get("default")
    doc_default = info.get("doc_default")
    if raw_default is not None and raw_default != "":
        candidates.append(raw_default)
    if doc_default is not None and doc_default != "":
        candidates.append(doc_default)
    for candidate in candidates:
        alias = _default_aliases(fn, field, candidate)
        if alias is None or alias == "":
            continue
        if _values_equal(value, alias, fn, field):
            return True
    return False


def semantic_equal_base(expected: Any, answer: Any) -> bool:
    if not isinstance(expected, dict) or not isinstance(answer, dict):
        return expected == answer
    if expected == {}:
        return False
    if expected.get("Function") != answer.get("Function"):
        return False

    fn = expected.get("Function")
    fn_schema = SCHEMA.get(fn, {}).get("fields", {})
    exp_keys = set(expected) - {"Function"}
    ans_keys = set(answer) - {"Function"}

    for key in exp_keys | ans_keys:
        info = fn_schema.get(key)
        if info is None:
            if (key in exp_keys) != (key in ans_keys):
                return False
            if not _values_equal(expected[key], answer[key], fn, key):
                return False
            continue

        if info["required"]:
            if key not in exp_keys or key not in ans_keys:
                return False
            if not _values_equal(expected[key], answer[key], fn, key):
                return False
        else:
            in_exp = key in exp_keys
            in_ans = key in ans_keys
            if in_exp and in_ans:
                if _values_equal(expected[key], answer[key], fn, key):
                    continue
                if (
                    _is_default_like(expected[key], fn, key, info)
                    and _is_default_like(answer[key], fn, key, info)
                ):
                    continue
                return False
            present = answer[key] if in_ans else expected[key]
            if not _is_default_like(present, fn, key, info):
                return False

    return True


def _strip_wildcards(value: str) -> str:
    value = value.strip()
    if ":" in value:
        key, val = value.split(":", 1)
        val = val.strip()
        if val.startswith("*") and val.endswith("*") and len(val) >= 2:
            val = val[1:-1]
        return f"{key.strip()}:{val}"
    if value.startswith("*") and value.endswith("*") and len(value) >= 2:
        return value[1:-1]
    return value


def _field_specific_review_equal(expected: Dict[str, Any], answer: Dict[str, Any]) -> bool:
    if expected.get("Function") != answer.get("Function"):
        return False

    # RootNode and root are the same value.
    for key in set(expected) | set(answer):
        if key == "Function":
            continue
        ev = expected.get(key)
        av = answer.get(key)
        if isinstance(ev, str) and isinstance(av, str):
            ev_low = ev.strip().lower()
            av_low = av.strip().lower()
            if {ev_low, av_low} == {"root", "rootnode"}:
                return True

    # SearchObjectsFromDatabase: surrounding wildcard characters are acceptable.
    if "PropertyKeyValuePairs" in expected and "PropertyKeyValuePairs" in answer:
        ev = str(expected["PropertyKeyValuePairs"])
        av = str(answer["PropertyKeyValuePairs"])
        if ev != av:
            ev_parts = ev.split(";")
            av_parts = av.split(";")
            if len(ev_parts) == len(av_parts):
                if all(
                    _strip_wildcards(e) == _strip_wildcards(a)
                    for e, a in zip(ev_parts, av_parts)
                ):
                    return True

    # One color string can represent the same color applied to multiple objects.
    if "Colors" in expected and "Colors" in answer:
        ev = str(expected["Colors"])
        av = str(answer["Colors"])
        if ev != av:
            ev_set = set(x.strip() for x in ev.split(";;") if x.strip())
            av_set = set(x.strip() for x in av.split(";;") if x.strip())
            if ev_set and ev_set == av_set:
                return True

    # CreatePlaneBy3Points: repeated CurrentSelected means the currently selected points.
    if "PassingPoints" in expected and "PassingPoints" in answer:
        ev = str(expected["PassingPoints"])
        av = str(answer["PassingPoints"])
        if ev != av:
            ev_parts = [x.strip() for x in ev.split(";") if x.strip()]
            av_parts = [x.strip() for x in av.split(";") if x.strip()]
            if (
                ev_parts
                and av_parts
                and set(ev_parts) == {"CurrentSelected"}
                and set(av_parts) == {"CurrentSelected"}
            ):
                return True

    return False


def semantic_equal_review(expected: Any, answer: Any) -> tuple[bool, bool]:
    """Return (is_equal, is_equivalence_rule).

    Field-level normalisation (case of strings, wildcard patterns, single-call
    arrays) counts as equal without setting the flag; the flag records only the
    functional equivalence rule.
    """
    if isinstance(answer, list):
        if len(answer) == 1 and isinstance(answer[0], dict):
            if semantic_equal_base(expected, answer[0]):
                return True, False
            return False, False
        return False, False

    if not isinstance(expected, dict) or not isinstance(answer, dict):
        return False, False

    if semantic_equal_base(expected, answer):
        return True, False
    if _field_specific_review_equal(expected, answer):
        return True, False
    return False, False



# ---------------------------------------------------------------------------
# Instruction-equivalence rule (general; no case identifiers)
#
# The rule is applied identically to every call of both configurations:
#   1. two parameter-listing functions are interchangeable when they act on the
#      current selection (the reference instruction itself targets
#      "CurrentSelected"); the same pair acting on an explicitly named feature
#      is not interchangeable, because the reference asks to expose that
#      feature's parameter rather than to list parameters;
#   2. two attribute setters are interchangeable when they set exactly the same
#      attributes to the same values on the same target;
#   3. a JSON array of calls is interchangeable with a single attribute-setting
#      instruction when the calls, taken together, set exactly the attributes
#      named in the reference instruction.
# ---------------------------------------------------------------------------
def _instruction_target(instr: Dict[str, Any]) -> Optional[str]:
    for key in ("Object", "WireHarnessName", "FeatureName"):
        if isinstance(instr.get(key), str):
            return instr[key]
    return None


_COLOR_NAMES = {
    "black": (0, 0, 0),
    "white": (255, 255, 255),
    "red": (255, 0, 0),
    "green": (0, 128, 0),
    "blue": (0, 0, 255),
    "yellow": (255, 255, 0),
    "cyan": (0, 255, 255),
    "magenta": (255, 0, 255),
    "gray": (128, 128, 128),
    "grey": (128, 128, 128),
    "orange": (255, 165, 0),
    "brown": (165, 42, 42),
}


def _normalise_value(key: str, value: Any) -> Any:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, (tuple, list)):
        return tuple(int(v) for v in value)
    text = str(value).strip()
    if key == "color":
        if text.lower() in _COLOR_NAMES:
            return _COLOR_NAMES[text.lower()]
    try:
        return float(text)
    except ValueError:
        return text.lower()


def _key_value_pairs(text: Any) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    for part in str(text or "").split(";"):
        if ":" in part:
            key, value = part.split(":", 1)
            out[key.strip().lower()] = _normalise_value(key.strip().lower(), value.strip())
    return out


def _canonical(instr: Dict[str, Any]) -> tuple:
    fn = instr.get("Function")
    target = _instruction_target(instr)
    if fn in {"ExposeParameter", "GetAllParametersOfFeature"}:
        return ("list", target)
    if fn == "SetWireHarnessDiameter":
        return ("set", target, {"diameter": _normalise_value("diameter", instr.get("Diameter"))})
    if fn == "SetWireHarnessColor":
        return ("set", target, {"color": _normalise_value("color", (instr.get("R"), instr.get("G"), instr.get("B")))})
    if fn == "SetWireHarnessAttributes":
        return ("set", target, _key_value_pairs(instr.get("KeyValuePairs")))
    return ("call", fn, target, json.dumps(instr, sort_keys=True))


def instructions_equivalent(expected: Any, answer: Any) -> bool:
    """Return True when the answer is an equivalent form of the expected instruction."""
    if isinstance(expected, dict) and isinstance(answer, list):
        if not answer or not all(isinstance(item, dict) for item in answer):
            return False
        ce = _canonical(expected)
        if ce[0] != "set":
            return False
        merged: Dict[str, Any] = {}
        for call in answer:
            cc = _canonical(call)
            if cc[0] != "set" or cc[1] != ce[1]:
                return False
            merged.update(cc[2])
        return merged == ce[2]

    if isinstance(expected, dict) and isinstance(answer, dict):
        ce, ca = _canonical(expected), _canonical(answer)
        if ce[0] == "list" and ca[0] == "list":
            if expected.get("Function") == answer.get("Function"):
                return False
            return ce[1] == ca[1] == "CurrentSelected"
        if ce[0] == "set" and ca[0] == "set":
            if expected.get("Function") == answer.get("Function"):
                return False
            return ce[1] == ca[1] and ce[2] == ca[2]

    return False


def diff_fields(expected: Any, answer: Any) -> list[str]:
    if not isinstance(expected, dict):
        return ["expected is not a JSON object"]
    if not isinstance(answer, dict):
        return ["answer is not a JSON object"]
    if expected.get("Function") != answer.get("Function"):
        return [
            f"Function: expected={expected.get('Function')!r}, answer={answer.get('Function')!r}"
        ]

    fn = expected.get("Function")
    fn_schema = SCHEMA.get(fn, {}).get("fields", {})
    exp_keys = set(expected) - {"Function"}
    ans_keys = set(answer) - {"Function"}
    reasons: list[str] = []

    for key in sorted(exp_keys | ans_keys):
        info = fn_schema.get(key)
        in_exp = key in exp_keys
        in_ans = key in ans_keys

        if info is None:
            if in_exp != in_ans:
                reasons.append(f"{key}: present only in {'expected' if in_exp else 'answer'}")
            elif not _values_equal(expected[key], answer[key], fn, key):
                reasons.append(f"{key}: {expected[key]!r} != {answer[key]!r}")
            continue

        if info["required"]:
            if not in_exp or not in_ans:
                reasons.append(f"{key}(required): missing in {'answer' if in_exp else 'expected'}")
            elif not _values_equal(expected[key], answer[key], fn, key):
                reasons.append(f"{key}(required): {expected[key]!r} != {answer[key]!r}")
        else:
            if in_exp and in_ans:
                if _values_equal(expected[key], answer[key], fn, key):
                    continue
                if (
                    _is_default_like(expected[key], fn, key, info)
                    and _is_default_like(answer[key], fn, key, info)
                ):
                    continue
                reasons.append(f"{key}(optional): {expected[key]!r} != {answer[key]!r}")
            else:
                present = answer[key] if in_ans else expected[key]
                if not _is_default_like(present, fn, key, info):
                    side = "answer" if in_ans else "expected"
                    reasons.append(
                        f"{key}(optional): omitted in {'expected' if in_ans else 'answer'}, "
                        f"{side}={present!r}"
                    )

    return reasons or ["unknown difference"]


FIELD_LABELS = {
    "NodeReference": "node",
    "CountNodeRange": "node",
    "CountNodeName": "node",
    "AssemblyReferenceName": "assembly",
    "CurrentNodeName": "node",
    "ProjectionNodeName": "model",
    "OutputFormat": "output format",
    "WireHarnessName": "wire harness",
    "Object": "object",
    "ProcessNode": "node",
    "TargetModel": "model",
    "TargetSolid": "target solid",
    "TargetGeometricSet": "target geometric set",
    "TargetSolidName": "target solid",
    "WireHarnessDiameter": "wire harness diameter",
    "GeometricSet": "geometric set",
    "GeometricSetName": "geometric set",
    "SetName": "set",
    "ParentName": "parent",
    "ParentNodeName": "parent node",
    "ParentSetName": "parent set",
    "ParentGeometricSet": "parent geometric set",
    "Father": "parent product",
    "FatherName": "parent",
    "ReferenceName": "reference",
    "ReferencePlane": "reference plane",
    "InstanceName": "instance",
    "PartInstanceName": "part instance",
    "PartRefName": "part reference",
    "PartInsName": "part instance",
    "PartName": "part",
    "PartOfElement1": "part of the first element",
    "PartOfElement2": "part of the second element",
    "Element1": "first element",
    "Element2": "second element",
    "PointName": "point",
    "Point1Name": "first point",
    "Point2Name": "second point",
    "StartPointName": "start point",
    "EndPointName": "end point",
    "CenterPoint": "center point",
    "BottomCenterPoint": "bottom center point",
    "HoleDatum": "hole location",
    "ContourName": "contour",
    "SectionNames": "sections",
    "AxisDirection": "axis direction",
    "AxisSystemName": "axis system",
    "XDirection": "X direction",
    "YDirection": "Y direction",
    "X": "X coordinate",
    "Y": "Y coordinate",
    "Z": "Z coordinate",
    "NewX": "new X coordinate",
    "NewY": "new Y coordinate",
    "NewZ": "new Z coordinate",
    "XOffset": "X offset",
    "YOffset": "Y offset",
    "ZOffset": "Z offset",
    "RotationAxis": "rotation axis",
    "ExtrusionDirection": "extrusion direction",
    "ExtrusionDepth": "extrusion depth",
    "ProjectionDirection": "projection direction",
    "CutDepth": "cut depth",
    "Radius": "radius",
    "Diameter": "diameter",
    "Height": "height",
    "Length": "length",
    "Width": "width",
    "OffsetDistance": "offset distance",
    "PointCloudDensity": "point cloud density",
    "ElemType": "element type",
    "ConnectionPointType": "connection point type",
    "ConnectionPointName": "connection point name",
    "ConnectorName": "connector",
    "OldConnector": "old connector",
    "NewConnector": "new connector",
    "StartNumber": "starting number",
    "NamePrefix": "name prefix",
    "DisplayType": "display type",
    "IsShowEdge": "edge visibility",
    "IsShowHiddenLine": "hidden line visibility",
    "KeyValuePairs": "attributes",
    "PropertyKeyValuePairs": "search attributes",
    "PropertyNames": "properties",
    "AttrNames": "attributes",
    "InputParamNames": "input parameters",
    "TargetParamName": "target parameter",
    "FormulaExpression": "formula",
    "ParamName": "parameter name",
    "ParamValue": "parameter value",
    "ParamBelongingType": "parameter type",
    "ProtectiveSpecification": "sleeve type",
    "PointList": "points",
    "PassingPoints": "passing points",
    "Lines": "lines",
    "Connectors": "connectors",
    "Points": "points",
    "WireNameList": "wire names",
    "Colors": "colors",
}


def _human_field(field: str) -> str:
    return FIELD_LABELS.get(field, field.replace("_", " ").lower())


def _human_value(field: str, value: Any) -> str:
    if value == "CurrentSelected":
        return "the current selection"
    if value == "RootNode":
        return "the root node"
    if value == "All":
        return "all"
    if field == "DisplayType":
        return "wireframe" if value in (1, "1") else "solid display"
    if field == "IsShowEdge":
        return "show edges" if value in (1, "1") else "hide edges"
    if field == "IsShowHiddenLine":
        return "show hidden lines" if value in (1, "1") else "hide hidden lines"
    if field == "PointCloudDensity":
        return {1: "high", 2: "medium", 3: "low"}.get(value, str(value))
    if field == "ElemType":
        return {0: "all element types", 1: "only points", 2: "only lines", 3: "only surfaces"}.get(value, str(value))
    if field == "ConnectionPointType":
        return {1: "wire harness connection point", 2: "connector connection point", 3: "device connection point"}.get(value, str(value))
    if isinstance(value, bool):
        if field in {"IsRecursive"}:
            return "recursively" if value else "only the direct children"
        if field in {"IsSolid"}:
            return "as a solid" if value else "as a surface"
        if field in {"IsSurface"}:
            return "as a surface" if value else "as a solid"
        if field in {"TwoWayExtrusion"}:
            return "in both directions" if value else "in one direction"
        if field in {"IsDisplayed"}:
            return "show it" if value else "hide it"
        return "yes" if value else "no"
    return str(value)


def _value_phrases(expected: Dict[str, Any]) -> str:
    parts = []
    for key, value in expected.items():
        if key == "Function" or value in ("", None):
            continue
        if value == "CurrentSelected":
            parts.append("the current selection")
        elif value == "RootNode":
            parts.append("the root node")
        elif value == "All":
            parts.append("all")
        elif isinstance(value, bool):
            parts.append(_human_value(key, value))
        else:
            parts.append(f"the {_human_field(key)} {_human_value(key, value)}")
    if not parts:
        return "the currently selected object"
    if len(parts) == 1:
        return parts[0]
    return ", ".join(parts[:-1]) + " and " + parts[-1]


def build_supplement_query(
    expected: Dict[str, Any],
    actual: Optional[Dict[str, Any]],
    failure_type: str,
    natural_language: str = "",
    source_row: int = 1,
) -> str:
    value_text = _value_phrases(expected)
    natural_language = (natural_language or "").strip()

    if failure_type == "wrong_function":
        templates = [
            f"I meant: {natural_language}",
            f"Sorry, what I want is: {natural_language}",
            f"Let me rephrase: {natural_language}",
            f"What I need is: {natural_language}",
        ]
        return templates[source_row % len(templates)]

    if failure_type == "right_function_wrong_arguments":
        templates = [
            f"Please use {value_text}.",
            f"That should be {value_text}.",
            f"I meant {value_text}.",
            f"Change it to {value_text}.",
        ]
        return templates[source_row % len(templates)]

    if failure_type == "should_execute_but_warning":
        templates = [
            f"Use {value_text}.",
            f"It should be {value_text}.",
            f"I mean {value_text}.",
            f"Please use {value_text} for this.",
            f"That would be {value_text}.",
        ]
        return templates[source_row % len(templates)]

    templates = [
        f"Please try again with this: {natural_language}",
        f"I need this instead: {natural_language}",
        f"Let me say it more clearly: {natural_language}",
    ]
    return templates[source_row % len(templates)]


# ---------------------------------------------------------------------------
# Data loading
# ---------------------------------------------------------------------------


def load_ground_truth() -> Dict[str, Dict[str, Any]]:
    wb = load_workbook(GT_PATH, read_only=True, data_only=True)
    ws = wb.active
    header = [cell.value for cell in ws[1]]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    gt: Dict[str, Dict[str, Any]] = {}
    for row in rows:
        values = dict(zip(header, row))
        case_id = values.get("case_id")
        if case_id is None:
            continue
        gt[str(case_id)] = {
            "case_id": case_id,
            "group": values.get("group"),
            "function_index": values.get("function_index"),
            "function_name": values.get("function_name"),
            "natural_language": values.get("natural_language"),
            "expected_behavior": values.get("expected_behavior"),
            "expected_instruction": values.get("expected_instruction"),
            "is_multiturn": values.get("is_multiturn"),
        }
    return gt


def load_ground_truth_rows() -> list[Dict[str, Any]]:
    wb = load_workbook(GT_PATH, read_only=True, data_only=True)
    ws = wb.active
    header = [cell.value for cell in ws[1]]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    return [dict(zip(header, row)) for row in rows if row[0] is not None]


def load_result_rows(path: Path) -> list[Dict[str, Any]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    return [
        {
            "case_id": row[0],
            "conversation_id": row[1],
            "answer": row[2],
            "prompt_tokens": row[3],
            "completion_tokens": row[4],
            "total_tokens": row[5],
            "llm_latency_ms": row[6],
            "client_elapsed_ms": row[7],
            "requested_at": row[8],
        }
        for row in rows
    ]


def build_master(gt: Dict[str, Dict[str, Any]]) -> pd.DataFrame:
    records: list[Dict[str, Any]] = []
    issues: list[str] = []
    result_files = sorted(RESULT_DIR.glob("*.xlsx"))
    gt_rows = load_ground_truth_rows()

    for path in result_files:
        run_name = path.name
        result_rows = load_result_rows(path)
        seen_ids: Counter[str] = Counter()
        for source_row, (g, rr) in enumerate(zip(gt_rows, result_rows), start=1):
            case_id = rr.get("case_id") or g.get("case_id")
            seen_ids[case_id] += 1

            answer_raw = rr["answer"]
            expected_raw = g["expected_instruction"]
            expected = parse_json(expected_raw)
            answer = parse_json(answer_raw)
            answer_class = classify_answer(answer_raw)
            expected_fn = expected.get("Function") if isinstance(expected, dict) else None
            answer_fn = answer.get("Function") if isinstance(answer, dict) else None

            is_semantic_equal = False
            manual_review_correct = False
            is_metric_correct = False
            failure_type = "OK"
            diff = ""
            supplement = ""

            behavior = g["expected_behavior"]
            if behavior == "execute":
                if answer_class == "json":
                    is_semantic_equal, manual_review_correct = semantic_equal_review(
                        expected, answer
                    )
                if is_semantic_equal:
                    is_metric_correct = True
                else:
                    if answer_class == "warning":
                        failure_type = "should_execute_but_warning"
                        diff = "answer is a warning instead of a JSON call"
                    elif answer_class == "json":
                        if instructions_equivalent(expected, answer):
                            is_metric_correct = True
                            manual_review_correct = True
                            failure_type = "OK"
                            diff = "equivalence rule: equivalent instruction"
                        else:
                            if (
                                expected_fn is not None
                                and answer_fn is not None
                                and expected_fn != answer_fn
                            ):
                                failure_type = "wrong_function"
                            else:
                                failure_type = "right_function_wrong_arguments"
                            diff = "; ".join(diff_fields(expected, answer))
                    else:
                        failure_type = "unparseable_or_empty"
                        diff = f"answer_class={answer_class}"
                    if not is_metric_correct and isinstance(expected, dict):
                        supplement = build_supplement_query(
                            expected,
                            answer,
                            failure_type,
                            str(g.get("natural_language") or ""),
                            source_row,
                        )
            elif behavior in {"clarify", "reject"}:
                is_metric_correct = answer_class == "warning"
                if not is_metric_correct:
                    failure_type = "unexpected_nonwarning"
                    diff = f"answer_class={answer_class}; answer={str(answer_raw)[:200]}"
            else:
                failure_type = "unexpected_expected_behavior"
                diff = f"expected_behavior={behavior!r}"

            records.append(
                {
                    "run_file": run_name,
                    "source_row": source_row,
                    "case_id": case_id,
                    "group": g["group"],
                    "function_index": g["function_index"],
                    "function_name": g["function_name"],
                    "natural_language": g["natural_language"],
                    "expected_behavior": behavior,
                    "expected_instruction": expected_raw,
                    "is_multiturn": g.get("is_multiturn"),
                    "conversation_id": rr["conversation_id"],
                    "answer": answer_raw,
                    "prompt_tokens": rr["prompt_tokens"],
                    "completion_tokens": rr["completion_tokens"],
                    "total_tokens": rr["total_tokens"],
                    "llm_latency_ms": rr["llm_latency_ms"],
                    "client_elapsed_ms": rr["client_elapsed_ms"],
                    "requested_at": rr["requested_at"],
                    "answer_class": answer_class,
                    "expected_function": expected_fn,
                    "answer_function": answer_fn,
                    "is_semantic_equal": bool(is_semantic_equal),
                    "manual_review_correct": bool(manual_review_correct),
                    "is_metric_correct": bool(is_metric_correct),
                    "failure_type": failure_type,
                    "diff_detail": diff,
                    "supplement_query": supplement,
                }
            )

        duplicate_ids = [cid for cid, count in seen_ids.items() if count > 1]
        if duplicate_ids:
            issues.append(f"{run_name}: duplicate case_ids in file: {duplicate_ids[:10]}")

    if issues:
        print("WARNINGS:")
        for issue in issues:
            print(" -", issue)

    return pd.DataFrame(records)


def build_metrics(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for run_name, grp in df.groupby("run_file", sort=True):
        ex = grp[grp["expected_behavior"] == "execute"]
        cl = grp[grp["expected_behavior"] == "clarify"]
        rj = grp[grp["expected_behavior"] == "reject"]
        rows.append(
            {
                "run_file": run_name,
                "total_cases": len(grp),
                "execute_total": len(ex),
                "execute_correct": int(ex["is_metric_correct"].sum()),
                "execute_correct_rate": ex["is_metric_correct"].mean(),
                "execute_warning": int((ex["failure_type"] == "should_execute_but_warning").sum()),
                "execute_wrong_function": int((ex["failure_type"] == "wrong_function").sum()),
                "execute_wrong_arguments": int((ex["failure_type"] == "right_function_wrong_arguments").sum()),
                "execute_unparseable_or_empty": int((ex["failure_type"] == "unparseable_or_empty").sum()),
                "clarify_total": len(cl),
                "clarify_warning": int(cl["is_metric_correct"].sum()),
                "clarify_warning_rate": cl["is_metric_correct"].mean(),
                "reject_total": len(rj),
                "reject_warning": int(rj["is_metric_correct"].sum()),
                "reject_warning_rate": rj["is_metric_correct"].mean(),
            }
        )
    return pd.DataFrame(rows)


def build_case_stability(df: pd.DataFrame) -> pd.DataFrame:
    records = []
    for (case_id, source_row, behavior), grp in df.groupby(
        ["case_id", "source_row", "expected_behavior"], sort=True
    ):
        first = grp.iloc[0]
        correct = int(grp["is_metric_correct"].sum())
        runs = len(grp)
        stable = "5/5 correct" if correct == runs else ("0/5 correct" if correct == 0 else "mixed")
        failures = [str(x) for x in grp.loc[~grp["is_metric_correct"], "failure_type"].unique()]
        records.append(
            {
                "case_id": case_id,
                "source_row": source_row,
                "expected_behavior": behavior,
                "group": first["group"],
                "function_name": first["function_name"],
                "runs": runs,
                "correct_runs": correct,
                "correct_rate": correct / runs,
                "stability": stable,
                "failure_types": "; ".join(failures) if failures else "",
            }
        )
    return pd.DataFrame(records)


def main() -> None:
    print(f"schema functions: {len(SCHEMA)}")
    gt = load_ground_truth()
    print(f"ground truth rows: {len(gt)}")

    df = build_master(gt)
    print(f"master rows: {len(df)}")
    print(df.groupby("run_file").size())

    metrics = build_metrics(df)
    stability = build_case_stability(df)
    execute_failures = df[(df["expected_behavior"] == "execute") & (~df["is_metric_correct"])].copy()

    with pd.ExcelWriter(SUMMARY_PATH, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="all_results", index=False)
        metrics.to_excel(writer, sheet_name="metrics_by_run", index=False)
        stability.to_excel(writer, sheet_name="case_stability", index=False)
        execute_failures.to_excel(writer, sheet_name="execute_failures", index=False)

    supplement_plan = execute_failures[
        [
            "run_file",
            "source_row",
            "case_id",
            "conversation_id",
            "natural_language",
            "expected_behavior",
            "expected_instruction",
            "answer",
            "answer_class",
            "answer_function",
            "failure_type",
            "diff_detail",
            "supplement_query",
        ]
    ].copy()
    supplement_plan.insert(0, "turn", 2)
    supplement_plan.to_excel(SUPPLEMENT_PLAN_PATH, index=False)

    print("\nmetrics_by_run:")
    print(metrics.to_string(index=False))
    print("\nexecute failure counts by run:")
    print(
        execute_failures.groupby("run_file")["failure_type"]
        .value_counts()
        .unstack(fill_value=0)
        .to_string()
    )
    print("\nstability distribution:")
    print(stability["stability"].value_counts().to_string())
    print(f"\nwrote {SUMMARY_PATH}")
    print(f"wrote {SUPPLEMENT_PLAN_PATH}")


if __name__ == "__main__":
    main()
