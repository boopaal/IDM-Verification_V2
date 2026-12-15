"""Analyze a raw Request JSON payload into editable FieldRule objects."""

from __future__ import annotations

import json
import re
from typing import Any

from .models import FieldRule, SpecBundle
from .spec_reader import STANDARD_HEADERS_JSON


def _infer_type_and_length(val: Any) -> tuple[str, str, int | None, int | None, str]:
    if isinstance(val, bool):
        return "Boolean", "", None, None, str(val).lower()
    if isinstance(val, int):
        s = str(val)
        return "Integer", str(len(s)), None, len(s), s
    if isinstance(val, float):
        s = str(val)
        return "Number", str(len(s)), None, len(s), s
    if val is None:
        return "String", "", None, None, ""
    s = str(val)
    if re.fullmatch(r"\d+", s):
        return "String (Numeric Only)", str(len(s)), None, len(s), s
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}(T.*)?", s):
        return "Datetime", str(len(s)), None, len(s), s
    return "String", str(max(len(s), 1)), None, max(len(s), 1), s


def analyze_raw_json(
    raw_json_text: str,
    source_name: str = "Raw Request JSON",
    endpoint: str = "",
) -> SpecBundle:
    """Walk a JSON payload and extract FieldRule entries for every leaf field."""
    obj = json.loads(raw_json_text)
    rules: list[FieldRule] = []
    seen_paths: set[str] = set()

    def walk(node: Any, path_prefix: str, key_name: str) -> None:
        if isinstance(node, dict):
            for k, v in node.items():
                next_path = f"{path_prefix}.{k}"
                walk(v, next_path, k)
        elif isinstance(node, list):
            arr_path = f"{path_prefix}[]"
            if not node:
                if arr_path not in seen_paths:
                    seen_paths.add(arr_path)
                    rules.append(
                        FieldRule(
                            order=len(rules),
                            side="input",
                            location="Body",
                            field_name=key_name,
                            path=arr_path,
                            data_type="Array",
                            mandatory="O",
                        )
                    )
            else:
                walk(node[0], arr_path, key_name)
        else:
            if path_prefix in seen_paths:
                return
            seen_paths.add(path_prefix)
            dtype, length_str, min_l, max_l, example = _infer_type_and_length(node)
            mand = "O" if (node is None or node == "") else "M"
            rules.append(
                FieldRule(
                    order=len(rules),
                    side="input",
                    location="Body",
                    field_name=key_name,
                    path=path_prefix,
                    data_type=dtype,
                    length=length_str,
                    min_length=min_l,
                    max_length=max_l,
                    mandatory=mand,
                    example=example,
                )
            )

    walk(obj, "$", "root")

    return SpecBundle(
        source_name=source_name,
        service_name="CustomJSONService",
        endpoint=endpoint,
        format_mode="JSON",
        sample_request=json.dumps(obj, indent=2),
        sample_headers=dict(STANDARD_HEADERS_JSON),
        input_rules=rules,
    )
