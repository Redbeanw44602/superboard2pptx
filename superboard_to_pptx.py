"""Convert a Superboard ZIP archive to an editable PowerPoint presentation.

uv run superboard_to_pptx.py document.superboard output.pptx
"""

import argparse
import json
import math
import mimetypes
import sys
from collections import Counter, defaultdict
from http.client import HTTPException
from io import BytesIO
from pathlib import Path, PurePosixPath
from tempfile import NamedTemporaryFile, TemporaryDirectory
from unicodedata import east_asian_width
from urllib.parse import quote, unquote, urlsplit
from urllib.request import urlopen
from zipfile import BadZipFile, ZipFile

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR_TYPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.media import SPEAKER_IMAGE_BYTES, Video
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt


def items(obj):
    """Unwrap a serialized SyncRxList."""
    return obj.get("value", []) if isinstance(obj, dict) else obj or []


def name(obj):
    return obj.get("name") if isinstance(obj, dict) else obj


def xy(obj):
    return obj["x"], obj["y"]


def emu(value):
    return round(float(value) * 12700)


def element(tag, parent=None, **attributes):
    node = OxmlElement(tag)
    for key, value in attributes.items():
        node.set(qn(key) if ":" in key else key, str(value))
    if parent is not None:
        parent.append(node)
    return node


def color_value(value):
    return int(value.removeprefix("#"), 16) if isinstance(value, str) else int(value or 0)


def color_xml(parent, value):
    argb = color_value(value)
    color = element("a:srgbClr", parent, val=f"{argb & 0xFFFFFF:06X}")
    alpha = (argb >> 24) & 255
    if alpha != 255:
        element("a:alpha", color, val=round(alpha * 100000 / 255))


def fill_xml(parent, value):
    if not color_value(value):
        element("a:noFill", parent)
    else:
        color_xml(element("a:solidFill", parent), value)


DASHES = {"SystemDash": "sysDash", "Dash": "dash", "Dot": "dot", "DashDot": "dashDot"}
ARROWS = {"Triangle": "triangle", "Stealth": "stealth", "Diamond": "diamond",
          "Oval": "oval", "Arrow": "arrow", "Open": "arrow"}


def line_xml(line, stroke, arrows=(None, None)):
    width = stroke.get("width", 0)
    visible = width > 0 and color_value(stroke.get("color")) >> 24
    line.set("w", str(emu(width) if visible else 0))
    fill_xml(line, stroke["color"] if visible else 0)
    dash = DASHES.get(name(stroke.get("dashType")))
    if visible and dash:
        element("a:prstDash", line, val=dash)
    for tag, arrow in zip(("a:headEnd", "a:tailEnd"), arrows):
        if arrow in ARROWS:
            element(tag, line, type=ARROWS[arrow])


ALIGNMENTS = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT,
              "justify": PP_ALIGN.JUSTIFY}
ANCHORS = {"AlignTop": MSO_ANCHOR.TOP, "AlignMiddle": MSO_ANCHOR.MIDDLE,
           "AlignBottom": MSO_ANCHOR.BOTTOM}


def text_paragraphs(text):
    runs = []
    paragraph_style = {}
    for entry in items(text.get("textDataList")):
        attrs = entry.get("attributes") or {}
        value = entry.get("insert") or ""
        if value == "superboard_first_line_indent" and attrs.get("firstLineIndent") is not None:
            paragraph_style["firstLineIndent"] = attrs["firstLineIndent"]
            continue
        for index, piece in enumerate(value.split("\n")):
            if index:
                yield runs, {**paragraph_style, **{k: v for k, v in attrs.items() if v is not None}}
                runs, paragraph_style = [], {}
            if piece:
                runs.append((piece, attrs))
    if runs:
        yield runs, paragraph_style


def format_paragraph(paragraph, attrs, line_spacing):
    paragraph.alignment = ALIGNMENTS.get(attrs.get("align"), PP_ALIGN.LEFT)
    paragraph.space_before = Pt((attrs.get("paragraphHeight") or {}).get("pre", 0))
    paragraph.space_after = Pt((attrs.get("paragraphHeight") or {}).get("next", 0))
    if line_spacing is not None:
        paragraph.line_spacing = line_spacing
    props = paragraph._p.get_or_add_pPr()
    if attrs.get("firstLineIndent") is not None:
        props.set("indent", str(emu(attrs["firstLineIndent"])))
    if attrs.get("marginLeft") is not None:
        props.set("marL", str(emu(attrs["marginLeft"])))
    if attrs.get("list") == "bullet":
        if attrs.get("listColor") is not None:
            color_xml(element("a:buClr", props), attrs["listColor"])
        if attrs.get("listScale"):
            element("a:buSzPct", props, val=round(float(attrs["listScale"]) * 100000))
        if attrs.get("listFontname"):
            element("a:buFont", props, typeface=attrs["listFontname"])
        element("a:buChar", props, char=attrs.get("listChar") or "•")
    else:
        element("a:buNone", props)


def format_run(run, attrs):
    props = run._r.get_or_add_rPr()
    font = run.font
    if attrs.get("size"):
        font.size = Pt(float(attrs["size"]))
    font.bold = attrs.get("bold")
    font.italic = attrs.get("italic")
    font.underline = attrs.get("underline")
    if attrs.get("strike"):
        props.set("strike", "sngStrike")
    if attrs.get("wordSpace"):
        props.set("spc", str(round(float(attrs["wordSpace"]) * 100)))
    if attrs.get("color") is not None:
        color_xml(element("a:solidFill", props), attrs["color"])
    if color_value(attrs.get("background")) >> 24:
        color_xml(element("a:highlight", props), attrs["background"])
    if attrs.get("font"):
        for tag in ("a:latin", "a:ea", "a:cs"):
            element(tag, props, typeface=attrs["font"])
    if attrs.get("hyperLink"):
        run.hyperlink.address = attrs["hyperLink"]


def write_text(frame, text, cell=None):
    frame.clear()
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.word_wrap = True
    frame.vertical_anchor = ANCHORS.get(name(text.get("alignText")), MSO_ANCHOR.TOP)
    for side in ("left", "top", "right", "bottom"):
        setattr(cell or frame, f"margin_{side}", emu(text.get("padding" + side.title(), 0)))
    paragraphs = list(text_paragraphs(text))
    last_size = 18.0
    for index, (runs, attrs) in enumerate(paragraphs):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        font_size = max((float(s["size"]) for _, s in runs if s.get("size")), default=None)
        spacing = float(attrs["rowHeight"]) if attrs.get("rowHeight") else None
        if cell is None and font_size and spacing is not None:
            line_height = Pt(font_size * spacing)
            if len(paragraphs) > 1:
                # Preserve line heights when PowerPoint substitutes fonts.
                spacing = line_height
            elif frame.vertical_anchor == MSO_ANCHOR.TOP and attrs.get("align") == "center":
                # Excess leading can push a single centered heading onto its rule.
                available = frame._extents[1]  # height excluding top and bottom margins
                if Pt(font_size) <= available < line_height:
                    spacing = available
        format_paragraph(paragraph, attrs, spacing)
        if runs:
            for value, style in runs:
                run = paragraph.add_run()
                run.text = value
                format_run(run, style)
            last_size = next((float(s["size"]) for _, s in reversed(runs) if s.get("size")), last_size)
        else:
            # Keep the height of an intentional blank line in a multi-line box.
            last_size = float(attrs.get("size") or last_size)
            element("a:endParaRPr", paragraph._p, sz=round(last_size * 100))


def segments(shape):
    return items((shape.get("segments") or {}).get("segments"))


def bounds(shape):
    paths = segments(shape)
    if paths:
        left = min(p["leftTop"]["x"] for p in paths)
        top = min(p["leftTop"]["y"] for p in paths)
        right = max(p["leftTop"]["x"] + p["size"]["x"] for p in paths)
        bottom = max(p["leftTop"]["y"] + p["size"]["y"] for p in paths)
        return left, top, right - left, bottom - top
    return tuple(shape.get(k, 0) for k in ("startX", "startY", "width", "height"))


def emu_box(box):
    x, y, width, height = box
    return emu(x), emu(y), max(1, emu(width)), max(1, emu(height))


def matrix(shape):
    value = shape.get("matrix") or {}
    sx, sy = xy(value["s"]) if value.get("s") else (1, 1)
    tx, ty = xy(value["t"]) if value.get("t") else (0, 0)
    return sx, sy, value.get("r", 0), tx, ty


IDENTITY = (1, 1, 0, 0, 0)


def transform_point(x, y, transform):
    sx, sy, angle, tx, ty = transform
    cos, sin = math.cos(angle), math.sin(angle)
    return tx + cos * sx * x - sin * sy * y, ty + sin * sx * x + cos * sy * y


def transform_shape(shape, source_box, transform, group=False):
    if transform == IDENTITY:
        return
    x, y, width, height = source_box
    cx, cy = transform_point(x + width / 2, y + height / 2, transform)
    sx, sy, angle, _, _ = transform
    width, height = abs(width * sx), abs(height * sy)
    box = emu_box((cx - width / 2, cy - height / 2, width, height))
    shape.left, shape.top, shape.width, shape.height = box
    xfrm = shape._element.xfrm
    if angle:
        xfrm.set("rot", str(round(math.degrees(angle) * 60000) % 21600000))
    if sx < 0:
        xfrm.set("flipH", "1")
    if sy < 0:
        xfrm.set("flipV", "1")
    if group:
        ox, oy, ow, oh = emu_box(source_box)
        xfrm.chOff.x, xfrm.chOff.y = ox, oy
        xfrm.chExt.cx, xfrm.chExt.cy = ow, oh


PATH_COMMANDS = {"MoveTo": ("a:moveTo", 1), "LineTo": ("a:lnTo", 1),
                 "CubicBezierTo": ("a:cubicBezTo", 3), "QuadBezierTo": ("a:quadBezTo", 2),
                 "Close": ("a:close", 0)}


def write_geometry(shape, paths, box, warnings):
    left, top, _, _ = box
    sppr = shape._element.spPr
    old = sppr.find(qn("a:prstGeom"))
    geometry = element("a:custGeom")
    sppr.replace(old, geometry)
    for tag in ("a:avLst", "a:gdLst", "a:ahLst", "a:cxnLst"):
        element(tag, geometry)
    element("a:rect", geometry, l="l", t="t", r="r", b="b")
    path_list = element("a:pathLst", geometry)
    _, _, width, height = emu_box(box)
    for segment in paths:
        fill_modes = {"None": "none", "Lighten": "lighten", "LightenLess": "lightenLess",
                      "Darken": "darken", "DarkenLess": "darkenLess"}
        fill_mode = fill_modes.get(name(segment.get("fillMode")), "norm")
        path = element("a:path", path_list, w=width, h=height, fill=fill_mode,
                       stroke=int(segment.get("stroke", True)))
        for step in items(segment["segmentPoints"]):
            command = name(step["command"])
            points = [xy(point) for point in items(step["points"])]
            if command == "RelativeArcTo" and len(points) == 2:
                (rx, ry), (start, sweep) = points
                if rx > 0 and ry > 0:
                    element("a:arcTo", path, wR=emu(rx), hR=emu(ry),
                            stAng=round(math.degrees(start) * 60000) % 21600000,
                            swAng=round(math.degrees(sweep) * 60000))
            elif command in PATH_COMMANDS and len(points) == PATH_COMMANDS[command][1]:
                node = element(PATH_COMMANDS[command][0], path)
                for x, y in points:
                    element("a:pt", node, x=emu(x - left), y=emu(y - top))
            else:
                warnings[f"Unsupported path command {command}"] += 1


def remove_theme_style(shape):
    style = shape._element.find(qn("p:style"))
    if style is not None:
        shape._element.remove(style)


def set_paint(shape, paint):
    remove_theme_style(shape)
    sppr = shape._element.spPr
    fill = paint.get("fill") or {}
    # Use the API to insert the fill before any existing line element.
    if not color_value(fill.get("color")):
        shape.fill.background()
    else:
        shape.fill.solid()
        color_xml(sppr.find(qn("a:solidFill")), fill["color"])
    line_xml(sppr.get_or_add_ln(), paint.get("stroke") or {})


class Assets:
    def __init__(self, directories, base_url, table, *, require_assets=False, verbose=False):
        self.directories = directories
        self.base_url = base_url
        self.require_assets = require_assets
        self.verbose = verbose
        self.by_id = {entry["realId"]: entry["url"] for entry in items(table.get("tables"))}
        self.index = defaultdict(list)
        self.cache = {}
        self.missing = {}
        for directory in directories:
            for file in directory.rglob("*"):
                if file.is_file():
                    self.index[file.name].append(file)

    def load(self, resource, relative_path=""):
        uri = resource.get("uriString") or self.by_id.get(resource.get("id"), "")
        reference = uri.removeprefix("cs_path:").removeprefix("${ref-path}/")
        parsed = urlsplit(reference)
        path = PurePosixPath(unquote(parsed.path))
        filename = path.name or PurePosixPath(relative_path).name or resource.get("fileName") or ""
        key = uri or relative_path or filename
        if key in self.cache:
            return self.cache[key], filename

        safe_parts = path.parts and not path.is_absolute() and ".." not in path.parts
        preferred = [directory.joinpath(*path.parts) for directory in self.directories] if safe_parts else []
        available = [candidate for candidate in preferred if candidate.is_file()]
        if not available:
            names = (filename, PurePosixPath(relative_path).name, resource.get("fileName"))
            available = list(dict.fromkeys(candidate for n in names for candidate in self.index.get(n, [])))
        expected_size = resource.get("size")
        exact_size = [candidate for candidate in available if candidate.stat().st_size == expected_size]
        if exact_size:
            available = exact_size

        error = None
        data = None
        url = None
        if len(available) == 1:
            data = available[0].read_bytes()
        elif len(available) > 1:
            error = "multiple matching files"
        elif self.base_url and safe_parts:
            url = self.base_url + "/" + quote(path.as_posix(), safe="/")
            if self.verbose:
                print(f"Downloading asset from {url}", file=sys.stderr, flush=True)
            try:
                with urlopen(url, timeout=15) as response:
                    data = response.read()
            except (OSError, HTTPException) as exc:
                error = str(exc) or type(exc).__name__
        if data and expected_size and len(data) != expected_size:
            error = f"expected {expected_size} bytes, got {len(data)}"
            data = None
        if not data:
            if url is not None and self.require_assets:
                raise ValueError(f"Failed to download required asset from {url} ({error or 'empty response'})")
            self.missing[key] = (filename or "unnamed asset", error)
            data = None
        self.cache[key] = data
        return data, filename


def placeholder(shapes, box, label, background=False):
    shape = shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, *emu_box(box))
    fill = 0xFF42534A if background else 0xFFE8EDF2
    stroke = 0 if background else 0xFF8595A6
    set_paint(shape, {"fill": {"color": fill}, "stroke": {"width": 0.75, "color": stroke}})
    if not background:
        frame = shape.text_frame
        frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        frame.word_wrap = True
        frame.margin_left = frame.margin_right = Pt(2)
        frame.margin_top = frame.margin_bottom = Pt(1)
        paragraph = frame.paragraphs[0]
        paragraph.alignment = PP_ALIGN.CENTER
        run = paragraph.add_run()
        run.text = label
        format_run(run, {"font": "Arial", "size": min(12, max(6, box[3] / 4)), "color": 0xFF34465A})
    return shape


def add_picture(shapes, box, data, source, warnings):
    pic = shapes.add_picture(BytesIO(data), *emu_box(box))
    fmt = source.get("pptPictureFillFormat") or {}
    for side in ("left", "top", "right", "bottom"):
        setattr(pic, f"crop_{side}", float(fmt.get("crop" + side.title(), 0)) / 100)
    blip = pic._element.blipFill.blip
    for transform in items(source.get("transforms")):
        if name(transform.get("type")) == "ColorChange":
            change = element("a:clrChange")
            blip.insert(0, change)
            color_xml(element("a:clrFrom", change), transform["fromColor"])
            color_xml(element("a:clrTo", change), transform["toColor"])
        else:
            warnings[f"Unsupported image transform {name(transform.get('type'))}"] += 1
    stroke = (source.get("paint") or {}).get("stroke") or {}
    line_xml(pic._element.spPr.get_or_add_ln(), stroke)
    return pic


MEDIA_TYPES = {"AudioShape": "audio", "VideoShape": "video"}


def embed_media(slide, picture, data, filename, media_type):
    # Build both relationships here so grouped media work and write_timing
    # can assign unique timing IDs alongside the slide's animations.
    is_video = media_type == "video"
    content_type = mimetypes.guess_type(filename)[0] or ("video/mp4" if is_video else "audio/mpeg")
    media = Video.from_blob(data, content_type, filename if PurePosixPath(filename).suffix else None)
    part = slide.part
    media_part = part.package.get_or_add_media_part(media)
    media_id = part.relate_to(media_part, RT.MEDIA)
    file_id = part.relate_to(media_part, RT.VIDEO if is_video else RT.AUDIO)
    nv = picture._element.nvPicPr
    element("a:hlinkClick", nv.cNvPr, **{"r:id": "", "action": "ppaction://media"})
    element(f"a:{media_type}File", nv.nvPr, **{"r:link": file_id})
    ext = element("p:ext", element("p:extLst", nv.nvPr),
                  uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}")
    media_xml = etree.SubElement(ext, "{http://schemas.microsoft.com/office/powerpoint/2010/main}media",
                                nsmap={"p14": "http://schemas.microsoft.com/office/powerpoint/2010/main"})
    media_xml.set(qn("r:embed"), media_id)


def fit_table_label(text, width):
    paragraphs = list(text_paragraphs(text))
    if len(paragraphs) != 1:
        return text
    runs, style = paragraphs[0]
    if style.get("align") != "center" or not runs:
        return text
    if any(not attrs.get("size") or any(east_asian_width(c) not in ("W", "F") for c in value)
           for value, attrs in runs):
        return text

    # Full-width glyphs have a nominal advance of one em.
    required = sum(len(value) * float(attrs["size"]) for value, attrs in runs)
    left, right = text.get("paddingLeft", 0), text.get("paddingRight", 0)
    if width - left - right < required <= width:
        margin = min(left, right, (width - required) / 2)
        return {**text, "paddingLeft": margin, "paddingRight": margin}
    return text


def add_table(shapes, box, source):
    # Both slide and group shape trees accept a native graphic frame.
    rows, cols = source["rowNum"], source["columnNum"]
    frame = shapes._spTree.add_table(shapes._next_shape_id, "Table", rows, cols, *emu_box(box))
    shapes._recalculate_extents()
    graphic = shapes._shape_factory(frame)
    table = graphic.table
    table.first_row = table.horz_banding = False
    for axis, total, key, dimension in (
        (table.columns, emu(box[2]), "columnFlexWidthList", "width"),
        (table.rows, emu(box[3]), "rowFlexHeightList", "height"),
    ):
        weights = [entry["value"] for entry in items(source.get(key))]
        if len(weights) == len(axis) and sum(weights) > 0:
            previous = 0
            for index, item in enumerate(axis):
                end = round(total * sum(weights[:index + 1]) / sum(weights))
                setattr(item, dimension, end - previous)
                previous = end

    for data_row in items(source.get("rowDataList")):
        for data in items(data_row.get("cellDataList")):
            row_span, col_span = data.get("rowSpan", 1), data.get("colSpan", 1)
            # Merged-cell placeholders can have indices outside the table grid.
            if row_span == 0 or col_span == 0:
                continue
            row, col = data["rowIndex"], data["columnIndex"]
            cell = table.cell(row, col)
            if cell.is_spanned:
                continue
            if row_span > 1 or col_span > 1:
                cell.merge(table.cell(row + row_span - 1, col + col_span - 1))
            width = sum(table.columns[i].width.pt for i in range(col, col + col_span))
            text = fit_table_label(data.get("text") or {}, width)
            write_text(cell.text_frame, text, cell=cell)
            paint = data.get("paint") or {}
            props = cell._tc.get_or_add_tcPr()
            fill_xml(props, (paint.get("fill") or {}).get("color"))
            stroke = paint.get("stroke") or {}
            if source.get("splitColor") is not None:
                # Table grid lines have a separate color and no serialized width.
                stroke = {**stroke, "color": source["splitColor"], "width": 0.75}
            for index, side in enumerate(("L", "R", "T", "B")):
                line = element(f"a:ln{side}")
                props.insert(index, line)
                line_xml(line, stroke)
    return graphic


def add_connector(shapes, source):
    transform = matrix(source)
    start = transform_point(*xy(source["start"]), transform)
    end = transform_point(*xy(source["end"]), transform)
    shape = shapes.add_connector(MSO_CONNECTOR_TYPE.STRAIGHT, *map(emu, (*start, *end)))
    if not source.get("shadow"):
        remove_theme_style(shape)
    stroke = (source.get("paint") or {}).get("stroke") or {}
    arrows = name(source.get("startArrowheadType")), name(source.get("endArrowheadType"))
    line_xml(shape._element.spPr.get_or_add_ln(), stroke, arrows)
    return shape


ANIMATIONS = {"In_Fade": ("entr", 10), "In_Appear": ("entr", 1),
              "Out_Fade": ("exit", 10), "Action_Blink": ("emph", 0),
              "Sample": ("path", 0)}
PLAY_TIMING = {"AtClick": "clickEffect", "WithLast": "withEffect", "AtLastFinish": "afterEffect"}
MOTION_COMMANDS = {"MoveTo": "M", "LineTo": "L", "CubicBezierTo": "C", "Close": "Z"}


def motion_path(data, canvas):
    path = []
    origin = None
    for step in items(data.get("segmentPoints")):
        code = MOTION_COMMANDS.get(name(step["command"]))
        if code is None:
            return None
        path.append(code)
        for point in items(step["points"]):
            x, y = xy(point)
            if origin is None:
                origin = x, y
            path.extend((f"{(x - origin[0]) / canvas[0]:.8g}", f"{(y - origin[1]) / canvas[1]:.8g}"))
    return " ".join([*path, "E"]) if origin else None


def target(parent, shape_id):
    element("p:spTgt", element("p:tgtEl", parent), spid=shape_id)


def start_condition(node, delay):
    return element("p:cond", element("p:stCondLst", node), delay=delay)


def animation_behavior(parent, ids, shape_id, duration, attribute=None, **attrs):
    behavior = element("p:cBhvr", parent, **attrs)
    timing = element("p:cTn", behavior, id=next(ids), dur=duration, fill="hold")
    target(behavior, shape_id)
    if attribute:
        element("p:attrName", element("p:attrNameLst", behavior)).text = attribute
    return timing


def visibility(parent, ids, shape_id, visible, delay=0):
    setter = element("p:set", parent)
    timing = animation_behavior(setter, ids, shape_id, 1, "style.visibility")
    start_condition(timing, delay)
    element("p:strVal", element("p:to", setter), val="visible" if visible else "hidden")


def write_timing(slide, animations, media, canvas, warnings):
    supported = []
    for data, shape_id in sorted(animations, key=lambda entry: entry[0].get("order", 0)):
        effect = name(data["name"])
        path = motion_path(data.get("path") or {}, canvas) if effect == "Sample" else None
        if effect not in ANIMATIONS or (effect == "Sample" and path is None):
            warnings[f"Unsupported animation {effect}"] += 1
            continue
        if data.get("triggerShapeId") is not None:
            warnings["Interactive animation triggers converted to slide clicks"] += 1
        supported.append((data, shape_id, effect, path))
    if not supported and not media:
        return

    ids = iter(range(1, sys.maxsize))
    root = slide._element.get_or_add_childTnLst()
    next(ids)  # python-pptx uses id 1 for the timing root.
    if supported:
        seq = element("p:seq", root, concurrent=1, nextAc="seek")
        main = element("p:cTn", seq, id=next(ids), dur="indefinite", nodeType="mainSeq")
        steps = element("p:childTnLst", main)
        for action in ("prev", "next"):
            condition = element("p:cond", element(f"p:{action}CondLst", seq),
                                evt="on" + action.title(), delay=0)
            element("p:sldTgt", element("p:tgtEl", condition))
        click_effects = None
        elapsed = previous_start = 0
        for data, shape_id, effect, path in supported:
            kind = PLAY_TIMING.get(name(data.get("playTiming")), "clickEffect")
            if kind == "clickEffect" or click_effects is None:
                click = element("p:cTn", element("p:par", steps), id=next(ids), fill="hold")
                start_condition(click, "indefinite" if kind == "clickEffect" else 0)
                click_effects = element("p:childTnLst", click)
                elapsed = previous_start = 0

            delay = max(0, int(data.get("delayMS", 0)))
            duration = max(1, int(data.get("durationMS", 1)))
            start = delay + (previous_start if kind == "withEffect" else elapsed)
            previous_start = start
            elapsed = max(elapsed, start + duration)
            wrapper = element("p:cTn", element("p:par", click_effects),
                              id=next(ids), fill="hold")
            start_condition(wrapper, start)
            preset_class, preset_id = ANIMATIONS[effect]
            effect_node = element("p:cTn", element("p:par", element("p:childTnLst", wrapper)),
                                  id=next(ids), presetID=preset_id, presetClass=preset_class,
                                  presetSubtype=0, grpId=0, fill="hold", nodeType=kind)
            start_condition(effect_node, 0)
            behaviors = element("p:childTnLst", effect_node)
            if preset_class == "entr":
                visibility(behaviors, ids, shape_id, True)
            if effect in ("In_Fade", "Out_Fade"):
                fade = element("p:animEffect", behaviors, filter="fade",
                               transition="in" if preset_class == "entr" else "out")
                animation_behavior(fade, ids, shape_id, duration)
                if preset_class == "exit":
                    visibility(behaviors, ids, shape_id, False, duration - 1)
            elif effect == "Action_Blink":
                # Reverse the fade within the same emphasis effect and click.
                # An entrance effect would hide the object before the click.
                effect_node.set("dur", str(duration))
                fade = element("p:animEffect", behaviors, filter="fade", transition="out")
                fade_timing = animation_behavior(fade, ids, shape_id, max(1, duration // 2))
                fade_timing.set("autoRev", "1")
                fade_timing.set("fill", "remove")
            elif path:
                motion = element("p:animMotion", behaviors, origin="layout", path=path,
                                 pathEditMode="relative", rAng=0)
                animation_behavior(motion, ids, shape_id, duration, additive="base")

    for data, shape_id in media:
        media_type = MEDIA_TYPES[data["astype"]]
        playback = element("p:cMediaNode", element(f"p:{media_type}", root), vol=80000)
        attrs = {"repeatCount": "indefinite"} if data.get("isLoopPlay") else {}
        node = element("p:cTn", playback, id=next(ids), fill="hold", display=0, **attrs)
        start_condition(node, 0 if data.get("isAutoPlay") else "indefinite")
        target(playback, shape_id)


def write_transition(slide, data, warnings):
    transition_name = name(data.get("name"))
    if transition_name in (None, "None"):
        return
    if transition_name != "Wipe":
        warnings[f"Unsupported transition {transition_name}"] += 1
        return
    transition = element("p:transition", spd="slow", advClick=1)
    transition.set("{http://schemas.microsoft.com/office/powerpoint/2010/main}dur",
                   str(data.get("durationMS", 2000)))
    wipe = element("p:wipe", transition)
    if data.get("effectOption") == 3:
        wipe.set("dir", "d")
    slide._element.insert_element_before(transition, "p:timing", "p:extLst")


class SlideConverter:
    def __init__(self, slide, assets, warnings):
        self.slide = slide
        self.assets = assets
        self.warnings = warnings
        self.animations = []
        self.media = []

    def add(self, source, shapes, background=False, container=False):
        if source.get("visible") is False:
            return
        kind = source.get("astype")
        media_type = MEDIA_TYPES.get(kind)
        box = bounds(source)
        paint = source.get("paint") or {}
        fill = paint.get("fill") or {}
        text = source.get("text") or {}
        transform = matrix(source)
        children = items(source.get("childShapes"))
        animations = items(source.get("animationList"))
        has_paint = color_value(fill.get("color")) >> 24 or name(fill.get("astype")) == "ImageFill"
        stroke = paint.get("stroke") or {}
        has_paint = has_paint or (stroke.get("width", 0) > 0 and color_value(stroke.get("color")) >> 24)
        if container and not has_paint and transform == IDENTITY and not animations:
            for child in children:
                self.add(child, shapes, background)
            return

        if kind == "ShapeGroup" or (container and (transform != IDENTITY or animations)):
            graphic = shapes.add_group_shape()
            # ShapeGroup stores default paint but draws only its children.
            if kind != "ShapeGroup" and has_paint:
                base = {**source, "astype": "RectShape", "childShapes": None,
                        "animationList": None, "matrix": None, "id": None}
                self.add(base, graphic.shapes, background)
            for child in children:
                self.add(child, graphic.shapes, background)
            transform_shape(graphic, box, transform, group=True)
            shapes._recalculate_extents()
        elif media_type or kind == "ImageShape" or fill.get("astype") == "ImageFill":
            resource = (source.get("resource") if media_type else
                        source.get("imageRes") or fill.get("imageRes")) or {}
            fmt = source.get("pptPictureFillFormat") or {}
            data, filename = self.assets.load(resource, fmt.get("relativePath") or "")
            if data and media_type:
                poster = None
                if media_type == "video" and source.get("thumbnail"):
                    poster, _ = self.assets.load(source["thumbnail"])
                graphic = add_picture(shapes, box, poster or SPEAKER_IMAGE_BYTES, source, self.warnings)
                embed_media(self.slide, graphic, data, filename, media_type)
                self.media.append((source, graphic.shape_id))
            elif data:
                graphic = add_picture(shapes, box, data, source, self.warnings)
            else:
                label = f"Missing {media_type or 'image'}"
                graphic = placeholder(shapes, box, label, background)
            if filename:
                graphic._element._nvXxPr.cNvPr.set("descr", filename)
        elif kind == "TableShape":
            graphic = add_table(shapes, box, source)
        elif kind == "StraightConnectorShape":
            graphic = add_connector(shapes, source)
        elif kind in ("TextShape", "AutoShape", "RectShape"):
            if kind == "TextShape":
                graphic = shapes.add_textbox(*emu_box(box))
            else:
                graphic = shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, *emu_box(box))
                geometry = name((source.get("segments") or {}).get("autoShapeType"))
                if geometry != "Rectangle" and segments(source):
                    write_geometry(graphic, segments(source), box, self.warnings)
            set_paint(graphic, paint)
            if items(text.get("textDataList")):
                write_text(graphic.text_frame, text)
        else:
            self.warnings[f"Unsupported shape {kind}"] += 1
            graphic = None

        if kind != "ShapeGroup" and not (container and (transform != IDENTITY or animations)):
            if graphic is not None and kind != "StraightConnectorShape":
                transform_shape(graphic, box, transform)
                shapes._recalculate_extents()
            for child in children:
                self.add(child, shapes, background)

        if graphic is not None:
            if source.get("id") is not None:
                graphic.name = f"{kind} {source['id']}"
            self.animations.extend((data, graphic.shape_id) for data in animations)


def read_json(path):
    with path.open(encoding="utf-8-sig") as stream:
        return json.load(stream)


def page_paths(directory, document):
    files = {path.name: path for path in directory.glob("*.json") if path.stem.isdecimal()}
    ordered = []
    for filename in items(document.get("pages")):
        if filename not in files:
            raise ValueError(f"Missing page from document.json: {filename}")
        ordered.append(files.pop(filename))
    ordered.extend(sorted(files.values(), key=lambda path: int(path.stem)))
    if not ordered:
        raise ValueError(f"No numbered JSON pages in {directory}")
    return ordered


def convert(source, output, asset_dirs, asset_base_url, require_assets, *, verbose=False):
    """Convert a ZIP archive, with directory input for development and testing."""
    if source.is_dir():
        return _convert_directory(source, output, asset_dirs, asset_base_url, require_assets, verbose=verbose)

    with TemporaryDirectory(prefix="superboard-") as directory:
        try:
            with ZipFile(source) as archive:
                archive.extractall(directory)
        except (BadZipFile, RuntimeError) as exc:
            raise ValueError(f"Cannot extract ZIP archive {source}: {exc}") from exc
        return _convert_directory(Path(directory), output, asset_dirs, asset_base_url, require_assets, verbose=verbose)


def _convert_directory(source, output, asset_dirs, asset_base_url, require_assets, *, verbose):
    document_path = source / "document.json"
    document = read_json(document_path) if document_path.is_file() else {}
    files = page_paths(source, document)
    config = document.get("documentCfg") or {}
    first = read_json(files[0])
    size = config.get("canvasSize") or config.get("viewport") or first.get("backgroundShape") or first["rootShape"]
    canvas = float(size["width"]), float(size["height"])
    if min(canvas) <= 0:
        raise ValueError(f"Invalid canvas size: {canvas}")
    layouts = {layout["layoutId"]: items(layout.get("shapes"))
               for master in items(config.get("masterSlides"))
               for layout in items(master.get("layoutSlides"))}
    directories = list(dict.fromkeys([source.resolve(), *(path.resolve() for path in asset_dirs)]))
    assets = Assets(directories, asset_base_url, document.get("resourceTable") or {},
                    require_assets=require_assets, verbose=verbose)
    warnings = Counter()
    presentation = Presentation()
    presentation.slide_width, presentation.slide_height = map(emu, canvas)
    blank = next(layout for layout in presentation.slide_layouts if layout.name == "Blank")

    for index, path in enumerate(files):
        page = first if index == 0 else read_json(path)
        slide = presentation.slides.add_slide(blank)
        slide.name = path.stem
        converter = SlideConverter(slide, assets, warnings)
        if page.get("backgroundShape") is not None:
            converter.add(page["backgroundShape"], slide.shapes, background=True, container=True)
        else:
            for shape in layouts.get(page.get("backgroundLayoutId"), []):
                converter.add(shape, slide.shapes, background=True)
        converter.add(page["rootShape"], slide.shapes, container=True)
        if page.get("notes"):
            slide.notes_slide.notes_text_frame.text = page["notes"]
        write_transition(slide, page.get("animation") or {}, warnings)
        write_timing(slide, converter.animations, converter.media, canvas, warnings)

    for message, count in sorted(warnings.items()):
        print(f"Warning: {message} ({count})", file=sys.stderr)
    if assets.missing:
        print(f"Missing assets ({len(assets.missing)}):", file=sys.stderr)
        for filename, error in sorted(assets.missing.values(), key=lambda entry: entry[0]):
            print(f"  {filename}" + (f" ({error})" if error else ""), file=sys.stderr)
        if require_assets:
            raise ValueError("Missing required assets")

    # Save atomically so a failed conversion leaves any previous result intact.
    with NamedTemporaryFile(dir=output.parent, suffix=".pptx", delete=False) as temp:
        temp_path = Path(temp.name)
    try:
        presentation.save(temp_path)
        temp_path.replace(output)
    finally:
        temp_path.unlink(missing_ok=True)
    print(f"Created {output} ({len(files)} slides)")


def main():
    parser = argparse.ArgumentParser(description="Convert Superboard ZIP to editable PPTX.")
    parser.add_argument("source", type=Path,
                        help="Superboard ZIP (directories for dev/test only)")
    parser.add_argument("output", type=Path, help="Output .pptx file")
    parser.add_argument("--assets", type=Path, action="append", default=[], metavar="DIR",
                        help="Local asset directory (repeatable)")
    parser.add_argument("--asset-base-url", default="https://cdncs.ykt.cbern.com.cn/v0.1/static",
                        metavar="URL", help="Asset URL prefix (empty for local only)")
    parser.add_argument("--require-assets", action=argparse.BooleanOptionalAction, default=True,
                        help="Require assets and stop on download failure (default)")
    parser.add_argument("--verbose", action="store_true", help="Log remote asset downloads")
    args = parser.parse_args()
    if not (args.source.is_dir() or args.source.is_file()):
        parser.error(f"Expected a Superboard ZIP archive at {args.source}")
    if any(not path.is_dir() for path in args.assets):
        parser.error("--assets must point to an existing directory")
    if args.output.suffix.lower() != ".pptx":
        parser.error("Output filename must end in .pptx")
    if args.asset_base_url:
        url = urlsplit(args.asset_base_url)
        if url.scheme not in ("http", "https") or not url.netloc or url.query or url.fragment:
            parser.error("--asset-base-url must be an HTTP(S) URL without a query or fragment")
    try:
        convert(args.source, args.output, args.assets,
                args.asset_base_url.rstrip("/") if args.asset_base_url else None, args.require_assets,
                verbose=args.verbose)
    except (OSError, ValueError, KeyError) as exc:
        parser.exit(1, f"Conversion failed: {exc}\n")


if __name__ == "__main__":
    main()
