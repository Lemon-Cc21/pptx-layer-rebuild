"""Build a native, editable PowerPoint presentation from a layout manifest."""

import argparse
import json
import math
import shutil
import tempfile
from pathlib import Path, PureWindowsPath

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Emu


GEOMETRIES = {
    "rect": MSO_AUTO_SHAPE_TYPE.RECTANGLE,
    "roundRect": MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
    "ellipse": MSO_AUTO_SHAPE_TYPE.OVAL,
}
ALIGNMENTS = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
}
ANCHORS = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
CHART_TYPES = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS}


def number(value, label, minimum=None):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f"{label} must be a finite number")
    if minimum is not None and value < minimum:
        raise ValueError(f"{label} must be at least {minimum}")
    return value


def px(value):
    return Emu(round(value * 9525))


def position(obj):
    box = obj["box"]
    if not isinstance(box, list) or len(box) != 4:
        raise ValueError("box must contain x, y, width, and height")
    return tuple(px(number(v, "box coordinate", 0.01 if i >= 2 else None)) for i, v in enumerate(box))


def point(obj, key):
    coordinates = obj[key]
    if not isinstance(coordinates, list) or len(coordinates) != 2:
        raise ValueError(f"{key} must contain x and y")
    return tuple(px(number(value, key)) for value in coordinates)


def color(value):
    if not isinstance(value, str):
        raise ValueError("a color must be a six-digit RGB string")
    rgb = value.removeprefix("#").upper()
    if len(rgb) != 6 or any(digit not in "0123456789ABCDEF" for digit in rgb):
        raise ValueError(f"invalid six-digit RGB color: {value}")
    return RGBColor.from_string(rgb)


def paint(fill, value):
    if value in (None, "none"):
        fill.background()
        return
    fill.solid()
    fill.fore_color.rgb = color(value)


def stroke(line, value, width):
    paint(line.fill, value)
    if value not in (None, "none"):
        line.width = px(number(width, "stroke_width", 0.01))


def asset_path(folder, value):
    if not isinstance(value, str) or not value:
        raise ValueError("asset path must be a nonempty relative path")
    path = Path(value)
    windows_path = PureWindowsPath(value)
    if path.is_absolute() or windows_path.drive or windows_path.root or "://" in value:
        raise ValueError(f"asset path must be relative to the manifest: {value}")
    return folder / path


def add_image(shapes, obj, folder):
    picture = shapes.add_picture(str(asset_path(folder, obj["path"])), *position(obj))
    if "alt" in obj:
        if not isinstance(obj["alt"], str):
            raise ValueError("alt must be a string")
        picture._element.nvPicPr.cNvPr.set("descr", obj["alt"])
    return picture


def style_font(run, options):
    name = options.get("font", "Arial")
    if not isinstance(name, str) or not name:
        raise ValueError("font must be a nonempty family name")
    run.font.name = name
    run.font.size = px(number(options.get("size", 24), "font size", 1))
    run.font.bold = options.get("bold", False)
    run.font.italic = options.get("italic", False)
    run.font.color.rgb = color(options.get("color", "#20344D"))
    # The public font API writes the Latin face. PowerPoint also resolves
    # East Asian and complex-script glyphs through their own font records.
    properties = run._r.get_or_add_rPr()
    for script in ("ea", "cs"):
        face = OxmlElement(f"a:{script}")
        face.set("typeface", name)
        properties.append(face)


def add_text(frame, obj, margin=0):
    if "paragraphs" in obj and "text" in obj:
        raise ValueError("use either text or paragraphs")
    paragraphs = obj.get("paragraphs")
    if paragraphs is None:
        content = obj.get("text", "")
        if not isinstance(content, str):
            raise ValueError("text must be a string")
        paragraphs = content.split("\n")
    if not isinstance(paragraphs, list) or not paragraphs:
        raise ValueError("paragraphs must be a nonempty list")

    frame.clear()
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = obj.get("wrap", True)
    frame.vertical_anchor = ANCHORS[obj.get("valign", "top")]
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = px(margin)
    for index, item in enumerate(paragraphs):
        style = {} if isinstance(item, str) else item
        if not isinstance(style, dict):
            raise ValueError("each paragraph must be text or an object")
        runs = [{"text": item}] if isinstance(item, str) else style["runs"]
        if not isinstance(runs, list) or not runs:
            raise ValueError("paragraph runs must be a nonempty list")
        paragraph = frame.add_paragraph() if index else frame.paragraphs[0]
        paragraph.alignment = ALIGNMENTS[style.get("align", obj.get("align", "left"))]
        paragraph.space_before = paragraph.space_after = 0
        for spec in runs:
            if not isinstance(spec, dict) or not isinstance(spec.get("text"), str):
                raise ValueError("each text run must contain a text string")
            options = {**obj, **style, **spec}
            run = paragraph.add_run()
            run.text = spec["text"]
            style_font(run, options)


def set_table_sizes(items, sizes, field, attribute):
    if not isinstance(sizes, list) or len(sizes) != len(items):
        raise ValueError(f"{field} must contain one size for each {attribute}")
    for item, size in zip(items, sizes):
        setattr(item, attribute, px(number(size, field, 0.01)))


def add_table(shapes, obj, _folder):
    rows = obj["rows"]
    if not isinstance(rows, list) or not rows or not isinstance(rows[0], list) or not rows[0]:
        raise ValueError("rows must be a nonempty rectangular list of strings")
    ncols = len(rows[0])
    if any(not isinstance(row, list) or len(row) != ncols or any(not isinstance(v, str) for v in row) for row in rows):
        raise ValueError("rows must be a nonempty rectangular list of strings")
    graphic = shapes.add_table(len(rows), ncols, *position(obj))
    table = graphic.table
    table.first_row = False
    table.horz_banding = False
    margin = number(obj.get("margin", 5), "margin", 0)
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            cell = table.cell(r, c)
            cell.margin_left = cell.margin_right = cell.margin_top = cell.margin_bottom = px(margin)
            paint(cell.fill, obj.get("header_fill", "#E3ECF6") if r == 0 else obj.get("fill", "#FFFFFF"))
            style = {
                "text": value, "font": obj.get("font", "Arial"), "size": obj.get("size", 24),
                "color": obj.get("header_color", "#20344D") if r == 0 else obj.get("color", "#20344D"),
                "bold": r == 0, "align": obj.get("align", "left"), "valign": obj.get("valign", "middle"),
                "wrap": obj.get("wrap", True),
            }
            add_text(cell.text_frame, style)
    if "column_widths" in obj:
        set_table_sizes(table.columns, obj["column_widths"], "column_widths", "width")
    if "row_heights" in obj:
        set_table_sizes(table.rows, obj["row_heights"], "row_heights", "height")
    for merge in obj.get("merge", []):
        if not isinstance(merge, list) or len(merge) != 4 or any(type(v) is not int for v in merge):
            raise ValueError("merge entries must be [firstRow, firstCol, lastRow, lastCol]")
        r0, c0, r1, c1 = merge
        if not (0 <= r0 <= r1 < len(rows) and 0 <= c0 <= c1 < ncols):
            raise ValueError("merge indexes are outside the table or in reverse order")
        table.cell(r0, c0).merge(table.cell(r1, c1))
    return graphic


def add_chart(shapes, obj, _folder):
    categories = obj["categories"]
    if not isinstance(categories, list) or not categories or any(not isinstance(x, str) for x in categories):
        raise ValueError("categories must be a nonempty list of strings")
    series_specs = obj["series"]
    if not isinstance(series_specs, list) or not series_specs:
        raise ValueError("series must be a nonempty list")
    data = CategoryChartData()
    data.categories = categories
    for series in series_specs:
        values = series["values"]
        if not isinstance(values, list) or len(values) != len(categories):
            raise ValueError("series values must align with the chart categories")
        data.add_series(series["name"], tuple(None if v is None else number(v, "series value") for v in values))
    kind = obj.get("chart_type", "column")
    graphic = shapes.add_chart(CHART_TYPES[kind], *position(obj), data)
    chart = graphic.chart
    chart.has_legend = obj.get("legend", len(series_specs) > 1)
    if "title" in obj:
        chart.chart_title.text_frame.text = obj["title"]
    for series, settings in zip(chart.series, series_specs):
        if "fill" in settings:
            fill = series.format.line.fill if kind == "line" else series.format.fill
            paint(fill, settings["fill"])
    return graphic


def add_native_shape(shapes, obj, _folder):
    shape = shapes.add_shape(GEOMETRIES[obj.get("geometry", "rect")], *position(obj))
    paint(shape.fill, obj.get("fill"))
    stroke(shape.line, obj.get("stroke"), obj.get("stroke_width", 1))
    if "text" in obj or "paragraphs" in obj:
        add_text(shape.text_frame, obj, number(obj.get("margin", 5), "margin", 0))
    return shape


def add_textbox(shapes, obj, _folder):
    shape = shapes.add_textbox(*position(obj))
    add_text(shape.text_frame, obj, number(obj.get("margin", 0), "margin", 0))
    return shape


def add_connector(shapes, obj, _folder):
    connector = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *point(obj, "from"), *point(obj, "to"))
    stroke(connector.line, obj.get("stroke", "#526C8B"), obj.get("stroke_width", 1))
    if obj.get("arrow", False):
        arrow = OxmlElement("a:tailEnd")
        arrow.set("type", "triangle")
        connector._element.spPr.get_or_add_ln().append(arrow)
    return connector


BUILDERS = {
    "text": add_textbox, "image": add_image, "shape": add_native_shape,
    "line": add_connector, "table": add_table, "chart": add_chart,
}


def build(manifest, folder):
    if not isinstance(manifest, dict):
        raise ValueError("manifest must be an object")
    width = number(manifest["width"], "width", 1)
    height = number(manifest["height"], "height", 1)
    slides = manifest["slides"]
    if not isinstance(slides, list) or not slides:
        raise ValueError("slides must be a nonempty list")
    deck = Presentation()
    deck.slide_width, deck.slide_height = px(width), px(height)
    for i, page in enumerate(slides, 1):
        if not isinstance(page, dict) or not isinstance(page.get("objects", []), list):
            raise ValueError(f"slide {i} must be an object containing an objects list")
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        background = page.get("background", "#FFFFFF")
        try:
            if isinstance(background, dict):
                picture = add_image(slide.shapes, {**background, "box": [0, 0, width, height]}, folder)
                picture.name = background.get("name", "Background image")
            else:
                paint(slide.background.fill, background)
        except (KeyError, OSError, TypeError, ValueError) as error:
            raise ValueError(f"slide {i} background: {error}") from error

        for j, obj in enumerate(page.get("objects", []), 1):
            try:
                kind = obj["type"]
                if kind not in BUILDERS:
                    raise ValueError(f"unsupported type {kind!r}")
                shape = BUILDERS[kind](slide.shapes, obj, folder)
                shape.name = obj.get("name", f"{kind.title()} {j}")
            except (KeyError, OSError, TypeError, ValueError) as error:
                raise ValueError(f"slide {i}, object {j}: {error}") from error
    return deck


def save(deck, output):
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.SpooledTemporaryFile(max_size=32 * 1024 * 1024) as source:
        deck.save(source)
        source.seek(0)
        destination = output.open("xb")
        try:
            with destination:
                shutil.copyfileobj(source, destination)
        except OSError:
            output.unlink(missing_ok=True)
            raise


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", type=Path, help="UTF-8 JSON layout manifest")
    parser.add_argument("output", type=Path, help="new .pptx file")
    arguments = parser.parse_args()
    try:
        if arguments.output.suffix.lower() != ".pptx":
            raise ValueError("output must have the .pptx extension")
        if arguments.output.exists():
            raise FileExistsError(f"output already exists: {arguments.output}")
        manifest = json.loads(arguments.manifest.read_text(encoding="utf-8-sig"))
        deck = build(manifest, arguments.manifest.resolve().parent)
        save(deck, arguments.output)
    except (KeyError, OSError, TypeError, ValueError) as error:
        parser.error(str(error))
    print(arguments.output.resolve())


if __name__ == "__main__":
    main()
