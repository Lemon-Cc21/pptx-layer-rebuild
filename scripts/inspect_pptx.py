"""Report the native slide objects in a PPTX without opening or changing it."""

from __future__ import annotations

import argparse
import json
import posixpath
import sys
import xml.etree.ElementTree as ET
from pathlib import Path, PurePosixPath
from urllib.parse import unquote, urlsplit
from zipfile import BadZipFile, ZipFile


def local_name(element: ET.Element) -> str:
    return element.tag.rsplit("}", 1)[-1]


def children(element: ET.Element | None, name: str) -> list[ET.Element]:
    if element is None:
        return []
    return [child for child in element if local_name(child) == name]


def first(element: ET.Element | None, name: str) -> ET.Element | None:
    return next(iter(children(element, name)), None)


def descendant(element: ET.Element, name: str) -> ET.Element | None:
    return next((node for node in element.iter() if local_name(node) == name), None)


def relation_id(element: ET.Element, name: str = "id") -> str | None:
    # Handle transitional and strict OOXML relationship namespaces.
    return next(
        (value for key, value in element.attrib.items() if key.endswith(f"/relationships}}{name}")),
        None,
    )


def load_xml(package: ZipFile, part: str) -> ET.Element:
    try:
        with package.open(part) as stream:
            return ET.parse(stream).getroot()
    except KeyError as error:
        raise ValueError(f"Missing package member {part}") from error
    except ET.ParseError as error:
        raise ValueError(f"Invalid XML in {part}: {error}") from error


def relations(package: ZipFile, part: str = "") -> dict[str, ET.Element]:
    if part:
        directory, filename = posixpath.split(part)
        member = posixpath.join(directory, "_rels", filename + ".rels")
    else:
        member = "_rels/.rels"
    try:
        package.getinfo(member)
    except KeyError:
        return {}
    root = load_xml(package, member)
    return {node.attrib["Id"]: node for node in children(root, "Relationship")}


def related_part(part: str, relationship: ET.Element | None) -> str | None:
    if relationship is None or relationship.get("TargetMode", "").lower() == "external":
        return None
    target = urlsplit(relationship.get("Target", ""))
    if target.scheme or target.netloc or target.query or target.fragment or not target.path:
        raise ValueError(f"Invalid internal relationship target in {part or 'package root'}")
    path = unquote(target.path)
    if "\\" in path or "\x00" in path:
        raise ValueError(f"Invalid internal relationship path in {part or 'package root'}")
    path = path.lstrip("/") if path.startswith("/") else posixpath.join(posixpath.dirname(part), path)
    path = posixpath.normpath(path)
    if path in (".", "..") or path.startswith("../"):
        raise ValueError(f"Relationship leaves the package from {part or 'package root'}")
    return path


def draw_objects(element: ET.Element, depth: int = 0):
    for child in element:
        tag = local_name(child)
        if tag == "grpSp":
            yield from draw_objects(child, depth + 1)
        elif tag == "AlternateContent":
            branch = first(child, "Choice")
            if branch is None:
                branch = first(child, "Fallback")
            if branch is not None:
                yield from draw_objects(branch, depth)
        elif tag in {"sp", "cxnSp", "pic", "graphicFrame", "contentPart"}:
            yield child, depth


def object_info(element: ET.Element, depth: int) -> dict:
    props = descendant(element, "cNvPr")
    return {
        "id": props.get("id") if props is not None else None,
        "name": props.get("name", "") if props is not None else "",
        "group_depth": depth,
    }


def text_body(body: ET.Element | None) -> str:
    def read_paragraph(paragraph: ET.Element) -> str:
        parts = []
        for node in paragraph.iter():
            name = local_name(node)
            if name == "t":
                parts.append(node.text or "")
            elif name == "br":
                parts.append("\n")
            elif name == "tab":
                parts.append("\t")
        return "".join(parts)

    return "\n".join(read_paragraph(paragraph) for paragraph in children(body, "p"))


def picture_box(picture: ET.Element) -> dict | None:
    transform = first(first(picture, "spPr"), "xfrm")
    offset, extent = first(transform, "off"), first(transform, "ext")
    if offset is None or extent is None:
        return None
    return {
        "x": int(offset.get("x", "0")),
        "y": int(offset.get("y", "0")),
        "width": int(extent.get("cx", "0")),
        "height": int(extent.get("cy", "0")),
    }


def picture_coverage(picture: ET.Element, box: dict | None, size: dict, depth: int) -> float | None:
    transform = first(first(picture, "spPr"), "xfrm")
    if depth or box is None or (transform is not None and int(transform.get("rot", "0")) % 10800000):
        return None
    width, height = size["width"], size["height"]
    visible_width = max(0, min(width, box["x"] + box["width"]) - max(0, box["x"]))
    visible_height = max(0, min(height, box["y"] + box["height"]) - max(0, box["y"]))
    return round(visible_width * visible_height / (width * height), 5)


def shape_info(element: ET.Element, basic: dict, text: str) -> dict:
    props = first(element, "spPr")
    custom_geometry, preset_geometry = first(props, "custGeom"), first(props, "prstGeom")
    outline = first(props, "ln")
    native_fill = {"solidFill", "gradFill", "pattFill", "blipFill", "grpFill"}
    has_decoration = (
        (props is not None and any(local_name(child) in native_fill for child in props))
        or (outline is not None and first(outline, "noFill") is None)
    )
    non_visual_shape_props = descendant(element, "cNvSpPr")
    is_text_box = (
        non_visual_shape_props is not None
        and non_visual_shape_props.get("txBox", "").lower() in {"1", "true"}
    )
    return {
        **basic,
        "kind": "connector" if local_name(element) == "cxnSp" else "shape",
        "geometry": "custom" if custom_geometry is not None else (
            preset_geometry.get("prst") if preset_geometry is not None else None
        ),
        "is_placeholder": descendant(element, "ph") is not None,
        "is_text_box": is_text_box,
        "has_text": bool(text.strip()),
        "has_decoration": has_decoration,
    }


def chart_info(package: ZipFile, slide_part: str, relationship: ET.Element | None, basic: dict) -> dict:
    chart_part = related_part(slide_part, relationship)
    workbooks = []
    if chart_part:
        chart = load_xml(package, chart_part)
        chart_relations = relations(package, chart_part)
        for node in chart.iter():
            if local_name(node) != "externalData":
                continue
            target = related_part(chart_part, chart_relations.get(relation_id(node)))
            if target and PurePosixPath(target).suffix.lower() in {".xlsx", ".xlsm", ".xlsb", ".xls"}:
                package.getinfo(target)
                workbooks.append(target)
    return {**basic, "part": chart_part, "has_embedded_workbook": bool(workbooks), "workbooks": workbooks}


def inspect_slide(package: ZipFile, slide_part: str, number: int, size: dict) -> dict:
    slide = load_xml(package, slide_part)
    slide_relations = relations(package, slide_part)
    tree = first(first(slide, "cSld"), "spTree")
    if tree is None:
        raise ValueError(f"No shape tree in {slide_part}")
    report = {
        "number": number,
        "part": slide_part,
        "text_objects": [],
        "shapes": [],
        "pictures": [],
        "tables": [],
        "charts": [],
        "other_objects": [],
    }
    for element, depth in draw_objects(tree):
        basic = object_info(element, depth)
        kind = local_name(element)
        if kind in {"sp", "cxnSp"}:
            text = text_body(first(element, "txBody"))
            report["shapes"].append(shape_info(element, basic, text))
            if text.strip():
                report["text_objects"].append({**basic, "text": text})
        elif kind == "pic":
            blip = descendant(element, "blip")
            image_id = relation_id(blip, "embed") if blip is not None else None
            image_part = related_part(slide_part, slide_relations.get(image_id))
            box = picture_box(element)
            report["pictures"].append({
                **basic,
                "image_part": image_part,
                "box_emu": box,
                "slide_coverage": picture_coverage(element, box, size, depth),
            })
        elif kind == "graphicFrame":
            graphic = descendant(element, "graphicData")
            table = first(graphic, "tbl")
            chart = first(graphic, "chart")
            if table is not None:
                rows = [[text_body(first(cell, "txBody")) for cell in children(row, "tc")]
                        for row in children(table, "tr")]
                report["tables"].append({
                    **basic,
                    "rows": len(rows),
                    "columns": len(children(first(table, "tblGrid"), "gridCol")),
                    "cells": rows,
                })
            elif chart is not None:
                report["charts"].append(chart_info(package, slide_part, slide_relations.get(relation_id(chart)), basic))
            else:
                report["other_objects"].append({**basic, "kind": graphic.get("uri") if graphic is not None else kind})
        else:
            report["other_objects"].append({**basic, "kind": kind})

    counts = {key: len(items) for key, items in report.items() if isinstance(items, list)}
    extra_shapes = any(
        shape["has_decoration"] or not (shape["is_placeholder"] or shape["is_text_box"])
        for shape in report["shapes"]
    )
    flattened = (
        len(report["pictures"]) == 1
        and (report["pictures"][0]["slide_coverage"] or 0) >= 0.9
        and not (counts["text_objects"] or counts["tables"] or counts["charts"] or counts["other_objects"] or extra_shapes)
    )
    return {**report, "counts": counts, "potential_flattened_picture": flattened}


def inspect(path: Path) -> dict:
    with ZipFile(path) as package:
        relationship = next(
            (relation for relation in relations(package).values() if relation.attrib["Type"].endswith("/officeDocument")),
            None,
        )
        presentation_part = related_part("", relationship) or "ppt/presentation.xml"
        root = load_xml(package, presentation_part)
        slide_size = first(root, "sldSz")
        if slide_size is None:
            raise ValueError("Presentation has no slide size")
        size = {"width": int(slide_size.attrib["cx"]), "height": int(slide_size.attrib["cy"])}
        if min(size.values()) <= 0:
            raise ValueError("Presentation slide dimensions must be positive")
        presentation_relations = relations(package, presentation_part)
        slides = []
        for number, slide in enumerate(children(first(root, "sldIdLst"), "sldId"), 1):
            part = related_part(presentation_part, presentation_relations.get(relation_id(slide)))
            if part is None:
                raise ValueError(f"Slide {number} does not have an internal relationship target")
            slides.append(inspect_slide(package, part, number, size))
    return {"slide_count": len(slides), "slide_size_emu": size, "slides": slides}


def positive_number(value: str) -> int:
    number = int(value)
    if number < 1:
        raise argparse.ArgumentTypeError("expected a positive number")
    return number


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="PPTX to inspect")
    parser.add_argument("--expect-slides", type=positive_number, help="fail unless the slide count matches")
    parser.add_argument("--require-text-slide", type=positive_number, action="append", default=[])
    parser.add_argument("--require-table-slide", type=positive_number, action="append", default=[])
    parser.add_argument("--require-chart-slide", type=positive_number, action="append", default=[])
    args = parser.parse_args()

    try:
        report = inspect(args.input)
    except (OSError, BadZipFile, ValueError, KeyError) as error:
        print(json.dumps({"passed": False, "error": str(error)}, ensure_ascii=False))
        return 1

    violations = []
    count = report["slide_count"]
    if args.expect_slides is not None and count != args.expect_slides:
        violations.append(f"Expected {args.expect_slides} slides, found {count}")
    for field, label, required in (
        ("text_objects", "editable text", args.require_text_slide),
        ("tables", "native table", args.require_table_slide),
        ("charts", "native chart", args.require_chart_slide),
    ):
        for number in required:
            if number > count or not report["slides"][number - 1]["counts"][field]:
                violations.append(f"Slide {number} is required to contain {label}")
    report.update(passed=not violations, violations=violations)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
