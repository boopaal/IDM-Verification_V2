"""Analyze a raw Request XML payload into editable FieldRule objects."""

from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET

from .models import FieldRule, SpecBundle

XML_HEADER_TAGS = {
    "cimb_rquid",
    "cimb_consumerid",
    "cimb_consumerpasswd",
    "cimb_servicename",
    "cimb_serviceversion",
    "cimb_srcsystem",
    "cimb_providerlist",
}


def _infer_xml_type_and_length(text: str) -> tuple[str, str, int | None, int | None]:
    s = (text or "").strip()
    if not s:
        return "String", "", None, None
    if s.lower() in ("true", "false"):
        return "Boolean", str(len(s)), None, len(s)
    if re.fullmatch(r"\d+", s):
        return "String (Numeric Only)", str(len(s)), None, len(s)
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}(T.*)?", s):
        return "Datetime", str(len(s)), None, len(s)
    return "String", str(len(s)), None, len(s)


def _local_tag(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def analyze_raw_xml(
    raw_xml_text: str,
    source_name: str = "Raw Request XML",
    endpoint: str = "",
) -> SpecBundle:
    """Parse an XML/SOAP request and extract FieldRule entries with exact XPaths."""
    cleaned = (raw_xml_text or "").strip()
    if not cleaned:
        raise ValueError("XML payload is empty.")

    # Validate XML well-formedness & register namespaces
    namespaces = dict(
        node for _, node in ET.iterparse(io.StringIO(cleaned), events=["start-ns"])
    )
    for prefix, uri in namespaces.items():
        ET.register_namespace(prefix, uri)

    root = ET.fromstring(cleaned)
    rules: list[FieldRule] = []
    seen_paths: set[str] = set()

    def walk(elem: ET.Element, parent_path: str) -> None:
        tag_name = _local_tag(elem.tag)
        cur_path = f"{parent_path}/{tag_name}"
        children = list(elem)
        if children:
            for child in children:
                walk(child, cur_path)
            return

        if cur_path in seen_paths:
            return
        seen_paths.add(cur_path)

        text_val = (elem.text or "").strip()
        dtype, length_str, min_l, max_l = _infer_xml_type_and_length(text_val)
        loc = "Header" if tag_name.lower() in XML_HEADER_TAGS else "Body"
        mand = "M" if text_val else "O"

        rules.append(
            FieldRule(
                order=len(rules),
                side="input",
                location=loc,
                field_name=tag_name,
                path=cur_path,
                data_type=dtype,
                length=length_str,
                min_length=min_l,
                max_length=max_l,
                mandatory=mand,
                example=text_val,
            )
        )

    walk(root, "")

    root_name = _local_tag(root.tag) or "CustomXMLService"
    return SpecBundle(
        source_name=source_name,
        service_name=root_name,
        endpoint=endpoint,
        format_mode="XML",
        sample_request=cleaned,
        sample_headers={"Content-Type": "application/xml"},
        input_rules=rules,
    )
