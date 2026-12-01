"""Native academic redesign and source-to-export acceptance checks."""

import base64
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
from collections import Counter
from dataclasses import asdict
from pathlib import Path

from PIL import Image, ImageDraw, ImageOps
from lxml import etree
from pptx.enum.shapes import MSO_SHAPE_TYPE

import render
from pptx_ingest import image_parts, page_numbers, read_page, source_deck, walk_shapes


INK, ACCENT, PAPER, PALE, RULE = "14362D", "C84B31", "F6F4EC", "E5EFE7", "DCE3DC"
WHITE, MUTED, DARK_RULE, LIGHT_TEXT = "FFFFFF", "47655B", "3F6558", "CFE2D6"
DEFAULT_THEME = "modern-tech"
THEMES = (DEFAULT_THEME, "warm-academic")
COPY_MODES = ("exact", "concise")
ORIGINAL_NOTES_HEADING = "【本页完整原文】"
NAVY, SLATE, GRAY, BLUE, CYAN = "0F172A", "334155", "64748B", "1D5BFF", "0EA5E9"
COOL, ICE, HAIRLINE = "F5F8FC", "EEF4FF", "E2E8F0"
DECORATION = "FrameDeck redesign / "
SECTION = re.compile(r"^\s*(第[一二三四五六七八九十\d]+(?:部分|[章节部])|[一二三四五六七八九十]+[、．])")
AGENDA = re.compile(r"\s*(目\s*录|汇报内容|汇报提纲|汇报目录|议程)\s*")
NUMBER = r"[-+−]?\d+(?:\.\d+)?"
METRIC = re.compile(rf"(?:[≥≤<>]\s*{NUMBER}|{NUMBER}\s*(?:°[CF]|℃|℉|kWh|kW|kPa|MPa|"
                    r"ms|min|s|h|d|W|Pa|Hz|mm|cm|m³|m|kg|g|[%％组次秒分小时天]))(?![A-Za-z0-9.])",
                    re.I)


def box(kind, x, y, w, h, **data):
    return dict(type=kind, x=x, y=y, w=w, h=h, **data)


def text_box(text, x, y, w, h, size, *, color=INK, bold=False, **data):
    return box("text", x, y, w, h, text=text, size=size, step=size * 1.35,
               color=color, bold=bold, **data)


def decoration(label, text, x, y, w, h, size, **options):
    return text_box(text, x, y, w, h, size, name=DECORATION + label, **options)


def panel(label, x, y, w, h, *, fill=WHITE, stroke=RULE, radius=12, shadow=False):
    return box("panel", x, y, w, h, name=DECORATION + label,
               fill=fill, stroke=stroke, corner_radius=radius, shadow=shadow)


def accent(x, y, w, h, color=ACCENT):
    return box("rule", x, y, w, h, color=color)


def grid(nodes, x, y, w, h, *, columns=None, gap=18):
    if not nodes:
        return []
    if columns is None:
        columns = min(len(nodes), 2 if len(nodes) <= 4 else math.ceil(math.sqrt(len(nodes) * w / h)))
    rows = math.ceil(len(nodes) / columns)
    cell_w = (w - gap * (columns - 1)) / columns
    cell_h = (h - gap * (rows - 1)) / rows
    if min(cell_w, cell_h) <= 0:
        return grid(nodes, x, y, w, h, columns=columns, gap=0)
    return [dict(n, x=x + (i % columns) * (cell_w + gap), y=y + (i // columns) * (cell_h + gap),
                 w=cell_w, h=cell_h) for i, n in enumerate(nodes)]


def with_captions(evidence, body):
    unassigned = []
    for block in body:
        label = block["paragraphs"][0]["text"]
        if len(block["paragraphs"]) > 2 or not re.match(r"^\s*(图|Fig\.?)\s*[\d一二三四五六七八九十]", label, re.I):
            unassigned.append(block)
            continue
        x, y, w, h = block["bounds"]
        candidates = []
        for node in evidence:
            a, b, c, d = node["bounds"]
            gap = y - (b + d)
            if -h <= gap <= max(2 * h, d * .2) and min(x + w, a + c) > max(x, a):
                candidates.append((abs(gap), abs(x + w / 2 - a - c / 2), node))
        if candidates:
            min(candidates, key=lambda item: item[:2])[-1].setdefault("captions", []).append(block)
        else:
            unassigned.append(block)
    return unassigned


def evidence_grid(evidence, x, y, w, h, *, modern=False, frame=True, stretch_charts=False, **options):
    result = []
    for node in grid(evidence, x, y, w, h, **options):
        a, b, width, height = (node[k] for k in ("x", "y", "w", "h"))
        if frame:
            result.append(panel("evidence frame", a, b, width, height,
                                stroke=HAIRLINE if modern else RULE, radius=0 if modern else 12))
        inset = min(16 if frame else 6, width / 12, height / 12)
        captions = node.get("captions", [])
        reserved = 0
        if captions:
            reserved = min(64, height * .32)
            result.append(accent(a + inset, b + height - reserved, width - 2 * inset, 1,
                                 HAIRLINE if modern else RULE))
            result += text_stack(captions, a + inset, b + height - reserved + 8,
                                 width - 2 * inset, reserved - 10, 20, color=GRAY if modern else MUTED)
        result.append(dict(node, x=a + inset, y=b + inset, w=width - 2 * inset,
                           h=height - 2 * inset - reserved, wide_chart=stretch_charts or (
                               options.get("columns") == 1 and width / height > 2.6)))
    return result


def block_lines(block, width, size, bold, margin):
    lines = []
    for paragraph in block["paragraphs"]:
        level = paragraph["level"]
        indent = level * margin
        text = paragraph["text"].replace("\v", "\n")
        source = paragraph["runs"]
        marked = [(c, bool(run.get("bold") or bold)) for run in source for c in run["text"]]
        if "".join(c for c, _ in marked) != text:
            marked = [(c, bold) for c in text]
        line, advance = [], 0
        font = render.font(size, bold)
        for char, weight in marked:
            char_width = (render.font(size, True) if weight else font).getlength(char)
            if char == "\n" or (line and advance + char_width > (width - indent) * .96):
                lines.append((indent, line))
                line, advance = [], 0
            if char != "\n":
                line.append((char, weight))
                advance += char_width
        lines.append((indent, line))
    return lines


def text_stack(blocks, x, y, w, h, maximum=27, *, bold=False, color=INK, indent=0):
    if not blocks:
        return []
    for size in range(maximum, 0, -1):
        step = size * 1.35
        gap = min(14, size * .5)
        parts = [block_lines(block, w, size, bold, indent) for block in blocks]
        heights = [step * len(lines) + size * .25 for lines in parts]
        if sum(heights) + (len(parts) - 1) * gap <= h:
            break
    else:
        raise ValueError("正文密度超过版面容量，请调整源稿版面")
    nodes = []
    for block, lines, height in zip(blocks, parts, heights):
        runs = []
        for i, (indent, chars) in enumerate(lines):
            if i:
                runs.append(dict(text="\n"))
            if indent:
                runs.append(dict(text=" " * round(indent / render.font(size).getlength(" "))))
            for char, weight in chars:
                if runs and runs[-1].get("bold") == weight and runs[-1]["text"] != "\n":
                    runs[-1]["text"] += char
                else:
                    runs.append(dict(text=char, bold=weight))
        paragraphs = [dict(p, bold=bold) for p in block["paragraphs"]]
        nodes.append(text_box("".join(run["text"] for run in runs), x, y, w, height, size,
                              bold=bold, color=color, runs=runs, paragraphs=paragraphs, indent=indent))
        y += height + gap
    return nodes


def source_shapes(slide):
    for layer in (slide, slide.slide_layout, slide.slide_layout.slide_master):
        for shape, bounds in walk_shapes(layer.shapes):
            yield (str(shape.part.partname), shape.shape_id), shape


def diagram_group(shape):
    if shape.shape_type != MSO_SHAPE_TYPE.GROUP:
        return False
    leaves = [leaf for leaf, _ in walk_shapes(shape.shapes)]
    pictures = [leaf for leaf in leaves if any(image_parts(leaf))]
    return (not any(pictures) and len(leaves) >= 2
            and any(leaf.has_text_frame and leaf.text.strip() for leaf in leaves)
            and any(leaf.shape_type in (MSO_SHAPE_TYPE.LINE, MSO_SHAPE_TYPE.AUTO_SHAPE) for leaf in leaves))


def visual_nodes(page, slide, *, include_diagrams=True, include_chrome=False):
    shapes = dict(source_shapes(slide))
    source_part = str(slide.part.partname)
    equation_ids = {eq["shape_id"] for eq in page.equations}
    retained = [s for s in slide.shapes if include_diagrams and diagram_group(s)
                and not any(leaf.has_table or leaf.has_chart or leaf.shape_id in equation_ids
                            for leaf, _ in walk_shapes(s.shapes))]
    retained_ids = {leaf.shape_id for s in retained for leaf, _ in walk_shapes(s.shapes)}
    originals = [dict(type="native_object", source_shape=s,
                      bounds=[s.left, s.top, s.width, s.height]) for s in retained]
    for (part, sid), shape in shapes.items():
        if part != source_part or sid in retained_ids or sid in equation_ids or shape.has_table or shape.has_chart:
            continue
        if shape.shape_type in (MSO_SHAPE_TYPE.DIAGRAM, MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT,
                                MSO_SHAPE_TYPE.LINKED_OLE_OBJECT, MSO_SHAPE_TYPE.MEDIA):
            originals.append(dict(type="native_object", source_shape=shape,
                                  bounds=[shape.left, shape.top, shape.width, shape.height]))
    logos, evidence = [], []
    seen = set()
    for asset in page.images:
        if asset["role"] == "chrome" and not include_chrome:
            continue
        key = (asset["part"], asset["shape_id"])
        if key in seen:
            continue
        seen.add(key)
        data = dict(type="image", file=asset["file"], source_shape=shapes[key],
                    bounds=asset["bounds"], aspect_ratio=asset["aspect_ratio"], name=asset["name"])
        (logos if asset["role"] == "logo" else evidence).append(data)
    evidence += [dict(type="native_chart", source_shape=shapes[source_part, ch["shape_id"]],
                      bounds=ch["bounds"]) for ch in page.charts]
    evidence += [dict(type="equation", source_shape=shapes[source_part, eq["shape_id"]],
                      bounds=eq["bounds"]) for eq in page.equations]
    evidence += originals
    tables = [dict(t, type="table") for t in page.tables]
    reading_order = lambda n: (n["bounds"][1], n["bounds"][0])
    return logos, sorted(evidence, key=reading_order), sorted(tables, key=reading_order), retained_ids


def fit_object(n):
    if n["type"] not in ("native_chart", "native_object", "equation"):
        return n
    if n["type"] == "native_chart" and n.get("wide_chart"):
        return n
    w, h = n["bounds"][2:]
    scale = min(n["w"] / max(1, w), n["h"] / max(1, h))
    width, height = max(1, w * scale), max(1, h * scale)
    return dict(n, x=n["x"] + (n["w"] - width) / 2, y=n["y"] + (n["h"] - height) / 2,
                w=width, h=height)


def metrics(blocks, limit=4):
    found = {}
    for block in blocks:
        for paragraph in block["paragraphs"]:
            for clause in re.split(r"[，。；、！？;\n\v]", paragraph["text"]):
                for match in METRIC.finditer(clause):
                    value = match.group().strip()
                    key = re.sub(r"\s+", "", value.replace("−", "-").replace("°C", "℃"))
                    prefix = clause[:match.start()].strip(" ：:()（）")
                    label = re.search(r"室外温度|环境温度|采样间隔|稳态窗口|有效测次|COP", prefix, re.I)
                    if label:
                        label = label.group()
                    elif value.endswith("组") and prefix in ("", "保留"):
                        label = "记录组数"
                    elif prefix and len(prefix) <= 9 and not prefix.endswith(("于", "到", "至", "为")):
                        label = prefix
                    else:
                        label = ""
                    if label and key not in found:
                        found[key] = (value, label)
    return list(found.values())[:limit]


def kpi_cards(values, x, y, w, h, columns):
    cells = grid([dict(value=v, label=label) for v, label in values],
                 x, y, w, h, columns=columns, gap=10)
    if len(cells) == 3 and columns == 2:
        cells[-1]["w"] = w
    nodes = []
    for i, cell in enumerate(cells):
        a, b, width, height = (cell[k] for k in ("x", "y", "w", "h"))
        nodes.append(panel("KPI card", a, b, width, height, fill=PALE))
        nodes.append(accent(a + 12, b + 14, 4, height - 28))
        value, label = cell["value"], cell["label"]
        size = next(s for s in range(39, 0, -1) if render.font(s, True).getlength(value) <= width - 38)
        nodes.append(decoration("KPI value", value, a + 26, b + height * .13, width - 36, 54,
                                size, color=ACCENT if i % 2 == 0 else INK, bold=True, keep_line_breaks=True))
        label_size = next(s for s in range(18, 0, -1) if render.font(s).getlength(label) <= width - 38)
        nodes.append(decoration("KPI label", label, a + 26, b + height * .65, width - 36, 27,
                                label_size, color=MUTED))
    return nodes


def text_card(blocks, x, y, w, h, *, badge=None, maximum=25):
    if not blocks:
        return []
    nodes = [panel("text card", x, y, w, h), accent(x + 1, y + 17, 4, h - 34)]
    offset = 20
    content = []
    if badge is not None:
        inset = 30 if h >= 300 else 0
        content.append(decoration("work number", f"{badge:02d}", x + 25, y + 20 + inset, 90, 62, 46,
                                  color=ACCENT, bold=True))
        offset = 86 + inset
    region = h - offset - 17
    first = blocks[0]["paragraphs"][0]
    if badge is not None and len(first["text"]) <= 15 and len(blocks[0]["paragraphs"]) > 1:
        title = dict(blocks[0], paragraphs=[first])
        content += text_stack([title], x + 26, y + offset, w - 46, 48, 33, bold=True)
        blocks = [dict(blocks[0], paragraphs=blocks[0]["paragraphs"][1:]), *blocks[1:]]
        offset += 55
        region -= 55
    content += text_stack(blocks, x + 26, y + offset, w - 46, region, maximum)
    return nodes + content


def summary_band(body, top, width, height):
    values = metrics(body, 3)
    if len(values) < 2:
        return text_card(body, 54, top, width, height)
    metrics_width = min(width * .49, len(values) * 178)
    summary_width = width - metrics_width - 14
    return (text_card(body, 54, top, summary_width, height, maximum=23)
            + kpi_cards(values, 54 + summary_width + 14, top, metrics_width, height, len(values)))


def chapter_number(title):
    match = SECTION.match(title)
    if not match:
        return 0
    token = re.search(r"[一二三四五六七八九十\d]+", match.group()).group()
    if token.isdecimal():
        return int(token)
    digits = "一二三四五六七八九"
    if re.fullmatch(r"[一二三四五六七八九]?十[一二三四五六七八九]?", token):
        tens, units = token.split("十", 1)
        return 10 * (digits.index(tens) + 1 if tens else 1) + (digits.index(units) + 1 if units else 0)
    return digits.index(token) + 1 if len(token) == 1 and token in digits and token != "十" else 0


def header(logos, heading, number, *, dark=False, cover=False):
    fore = LIGHT_TEXT if dark else MUTED
    rule = DARK_RULE if dark else RULE
    label = " ".join(heading.split())
    label_size = next(s for s in range(17, 0, -1) if render.font(s, True).getlength(label) <= 600)
    label_width = max(104, render.font(label_size, True).getlength(label) + 26)
    nodes = [
        decoration("heading", label, 54, 24, label_width, 32, label_size, color=WHITE, bold=True,
                   fill=ACCENT, corner_radius=12, align="center", valign="middle"),
        accent(54, 674, (714 if cover else 1172), 1, rule),
        decoration("page", f"{number:02d}", 1168, 681, 58, 28, 17, color=MUTED if cover else fore,
                   bold=True, align="right"),
    ]
    if not cover:
        nodes.append(accent(54, 70, 1172, 1, rule))
    if logos:
        width = min(350, 154 * len(logos))
        if dark:
            nodes.append(panel("logo plate", 1226 - width - 12, 16, width + 12, 45, stroke=None))
        nodes += grid(logos, 1226 - width, 20, width - 8, 37, columns=len(logos), gap=8)
    return nodes


def cover_layout(title, body, evidence, art=None, *, tables=()):
    nodes = [panel("cover split", 0, 0, 820, 720, fill=INK, stroke=None, radius=0),
             accent(54, 187, 6, 166)]
    title_width = 686
    if title and "\v" not in title[0]["paragraphs"][0]["text"]:
        line_width = render.font(68, True).getlength(title[0]["paragraphs"][0]["text"])
        if title_width * .96 < line_width < title_width * 1.29:
            title_width = math.ceil(line_width * .67)
    title_nodes = text_stack(title, 77, 184, title_width, 240, 68, bold=True, color=WHITE)
    nodes += title_nodes
    top = title_nodes[-1]["y"] + title_nodes[-1]["h"] + 15 if title_nodes else 220
    details = text_stack(body, 77, top, 680, 649 - top, 30, color=LIGHT_TEXT)
    nodes += details
    if details:
        rule_y = details[-1]["y"] + details[-1]["h"] + 15
        if rule_y < 653:
            nodes.append(accent(77, rule_y, 154, 1, DARK_RULE))
        top = rule_y + 12
    nodes += table_grid(tables, 77, top, 680, 650 - top, 21)
    if art:
        nodes.append(art_node(art, "cover art", 852, 118, 374, 270 if evidence else 504))
        if evidence:
            nodes += evidence_grid(evidence, 852, 402, 374, 220)
    elif evidence:
        nodes += evidence_grid(evidence, 852, 118, 374, 504)
    else:
        nodes.append(panel("research geometry", 852, 118, 374, 504, fill=PALE))
        nodes += [accent(883, 370, 312, 1, "9EB8A9"), accent(1039, 182, 1, 376, "9EB8A9")]
        for radius in (152, 129, 106, 83, 60, 37):
            nodes.append(box("ellipse", 1039 - radius, 370 - radius, 2 * radius, 2 * radius,
                             stroke="739B89", stroke_width=1))
        for x, y, radius, color in ((1039, 370, 9, ACCENT), (1145, 370, 6, INK), (1039, 241, 5, INK)):
            nodes.append(box("ellipse", x - radius, y - radius, 2 * radius, 2 * radius, fill=color))
        nodes += [accent(879, 145, 35, 3), accent(1161, 594, 38, 2, DARK_RULE)]
    return nodes


def divider_layout(title, body, chapter, chapters, art=None, *, evidence=(), marker=()):
    nodes = [art_node(art, "divider art", 0, 0, 1280, 720, crop=True)] if art else [
        panel("chapter field", 818, 100, 408, 548, fill="1B4035", stroke=None)]
    nodes.append(accent(54, 192, 90, 6))
    if evidence:
        nodes += evidence_grid(evidence, 838, 167, 368, 386, frame=False)
    if marker:
        nodes += text_stack(marker, 54, 207, 150, 36, 20, color=LIGHT_TEXT, bold=True)
    elif not evidence:
        nodes.append(decoration("chapter number", f"{chapter:02d}", 835, 212, 374, 290, 210,
                                color="426A59", bold=True, align="center", valign="middle"))
    title_nodes = text_stack(title, 54, 246, 756, 221, 68, bold=True, color=WHITE)
    nodes += title_nodes
    top = title_nodes[-1]["y"] + title_nodes[-1]["h"] + 16 if title_nodes else 320
    nodes += text_stack(body, 54, top, 730, 565 - top, 32, color=LIGHT_TEXT)
    count = min(max(chapters, chapter), 20)
    width = (482 - 7 * (count - 1)) / count
    for i in range(count):
        nodes.append(accent(54 + i * (width + 7), 600, width, 5,
                            ACCENT if i + 1 == min(chapter, count) else DARK_RULE))
    return nodes


def agenda_layout(body, y, h):
    items = [dict(block, paragraphs=[p]) for block in body for p in block["paragraphs"] if p["text"].strip()]
    nodes = []
    if not items:
        return nodes
    columns = 1 if len(items) == 1 else 2 if len(items) <= 4 else 3 if len(items) <= 12 else 4
    for i, item in enumerate(grid(items, 54, y, 1172, h, columns=columns)):
        x, top, width, height = (item[k] for k in ("x", "y", "w", "h"))
        if height < 52:
            return text_card(body, 54, y, 1172, h)
        badge = min(55, round(height * .33))
        nodes += [panel("agenda card", x, top, width, height),
                  accent(x + 1, top + 14, 4, height - 28),
                  decoration("agenda number", f"{i + 1:02d}", x + 26, top + height * .12, 90,
                             badge * 1.4, badge, color=ACCENT, bold=True)]
        label_top = top + height * .52
        nodes += text_stack([item], x + 27, label_top, width - 53, top + height - label_top - 8,
                            37, bold=True)
    return nodes


def table_grid(tables, x, y, w, h, size):
    nodes = []
    for n in grid(tables, x, y, w, h, columns=1):
        a, b, width, height = (n[k] for k in ("x", "y", "w", "h"))
        pad = min(12, height / 8)
        nodes += [panel("table frame", a, b, width, height, shadow=True),
                  dict(n, x=a + pad, y=b + pad, w=width - 2 * pad, h=height - 2 * pad,
                       size=min(size, 18), editorial=True)]
    return nodes


def art_node(file, label, x, y, w, h, *, crop=False):
    return box("image", x, y, w, h, file=file, name=DECORATION + label,
               decorative_art=True, crop_to_fill=crop)


def modern_header(logos, heading, number, *, cover=False, dark=False):
    nodes = []
    if not (cover or dark):
        label = " ".join(heading.split())
        size = next(s for s in range(17, 0, -1) if render.font(s, True).getlength(label) <= 680)
        nodes += [decoration("heading", label, 64, 30, 680, 26, size, color=BLUE, bold=True),
                  accent(64, 69, 1152, 1, HAIRLINE)]
    nodes.append(decoration("page", f"{number:02d}", 1158, 675, 58, 24, 15,
                            color="BFDBFE" if dark else GRAY, align="right"))
    if logos:
        width = min(352, sum(224 if n["aspect_ratio"] > 5 else 150 for n in logos))
        if dark:
            nodes.append(panel("logo plate", 1208 - width, 18, width + 8, 43,
                               stroke=None, radius=16))
        nodes += grid(logos, 1216 - width, 24, width - 8 if dark else width, 31,
                      columns=len(logos), gap=8)
    return nodes


def modern_geometry(*, dark=False):
    lines = "234263" if dark else "D7E6FA"
    nodes = [box("ellipse", 1033 - r, 350 - r, 2 * r, 2 * r, stroke=lines)
             for r in (168, 133, 98, 63)]
    nodes += [accent(850, 350, 366, 1, lines), accent(1033, 166, 1, 368, lines),
              box("ellipse", 1027, 344, 12, 12, fill=CYAN if dark else BLUE)]
    return nodes


def modern_cover(title, body, evidence, art, *, tables=()):
    if art:
        nodes = [art_node(art, "cover art", 620, 70, 660, 340 if evidence else 630)]
    elif evidence:
        nodes = []
    else:
        nodes = modern_geometry()
    if evidence:
        nodes += evidence_grid(evidence, 664, 417 if art else 145, 552, 224 if art else 460,
                               modern=True)
    eyebrow_y = 129 if tables else 162
    nodes += [decoration("cover eyebrow", "RESEARCH REPORT", 64, eyebrow_y, 360, 30, 18,
                         color=BLUE, bold=True),
              accent(64, eyebrow_y + 42, 74, 2, BLUE)]
    titles = text_stack(title, 64, eyebrow_y + 63, 544, 194 if tables else 221, 68, bold=True, color=NAVY)
    nodes += titles
    top = titles[-1]["y"] + titles[-1]["h"] + 15 if titles else 245
    if body:
        subtitle = dict(body[0], paragraphs=body[0]["paragraphs"][:1])
        details = [dict(body[0], paragraphs=body[0]["paragraphs"][1:]), *body[1:]]
        details = [block for block in details if block["paragraphs"]]
        subtitle_nodes = text_stack([subtitle], 64, top, 528, 69, 29, color=SLATE)
        nodes += subtitle_nodes
        top += subtitle_nodes[0]["h"] + 27
        nodes += text_stack(details, 64, top, 528, (454 if tables else 658) - top, 20, color=GRAY)
        if details:
            top = nodes[-1]["y"] + nodes[-1]["h"] + 16
    nodes += [dict(n, editorial=True, modern=True, size=19, cell_padding=10)
              for n in grid(tables, 64, top, 544, 644 - top, columns=1)]
    return nodes


def modern_divider(title, body, chapter, art, *, evidence=(), marker=()):
    nodes = ([art_node(art, "divider art", 0, 0, 1280, 720, crop=True)]
             if art else [] if evidence else modern_geometry(dark=True))
    nodes.append(accent(64, 220, 79, 2, CYAN))
    if marker:
        nodes += text_stack(marker, 64, 241, 220, 32, 19, color="7DD3FC", bold=True)
    else:
        nodes.append(decoration("chapter number", f"PART {chapter:02d}", 64, 241, 220, 30, 19,
                                color="7DD3FC", bold=True))
    if evidence:
        nodes += evidence_grid(evidence, 718, 143, 498, 466, modern=True, frame=False)
    titles = text_stack(title, 64, 294, 622 if evidence else 765, 219, 72, bold=True, color=WHITE)
    nodes += titles
    top = titles[-1]["y"] + titles[-1]["h"] + 10 if titles else 320
    nodes += text_stack(body, 64, top, 715, 648 - top, 28, color="BFDBFE")
    return nodes


def modern_agenda(body, y, h):
    items = [dict(block, paragraphs=[p]) for block in body for p in block["paragraphs"]]
    if not items:
        return []
    columns = 2 if len(items) <= 6 else 3
    nodes = []
    for i, item in enumerate(grid(items, 64, y, 1152, h, columns=columns, gap=44), 1):
        x, top, width, height = (item[k] for k in ("x", "y", "w", "h"))
        if height < 85:
            return text_stack(body, 64, y, 1152, h, 31, color=SLATE)
        nodes += [accent(x, top, width, 1, HAIRLINE), accent(x, top, 36, 2, BLUE),
                  decoration("agenda number", f"{i:02d}", x, top + 16, 89, 67, 48,
                             color="A6BBDD", bold=True)]
        nodes += text_stack([item], x + 100, top + 33, width - 112, height - 39,
                            32, bold=True, color=NAVY)
    return nodes


def modern_kpis(values, y):
    nodes = []
    for i, (value, label) in enumerate(values):
        width = 1152 / len(values)
        x = 64 + i * width
        if i:
            nodes.append(accent(x, y + 16, 1, 62, HAIRLINE))
        size = next(s for s in range(42, 0, -1) if render.font(s, True).getlength(value) <= width - 40)
        nodes += [decoration("KPI value", value, x + 25, y + 8, width - 40, 56, size,
                             color=BLUE if i == 0 else NAVY, bold=True),
                  decoration("KPI label", label, x + 25, y + 65, width - 40, 24, 17, color=GRAY)]
    return nodes


def modern_conclusion(body, top, bottom):
    if not body:
        return []
    if len(body) == 1:
        block = body[0]
        sections = []
        for paragraph in block["paragraphs"]:
            if re.match(r"^\s*创新点[一二三四五六七八九十\d]+[：:]", paragraph["text"]):
                sections.append([])
            if not sections:
                break
            sections[-1].append(paragraph)
        else:
            if 2 <= len(sections) <= 4:
                nodes = []
                for item in grid([dict(block, paragraphs=p) for p in sections],
                                 64, top, 1152, bottom - top, columns=1, gap=11):
                    y, h = item["y"], item["h"]
                    nodes += [panel("innovation", 64, y, 1152, h, stroke=None, radius=0),
                              accent(64, y + 10, 3, h - 20, BLUE)]
                    nodes += text_stack([item], 82, y + 8, 1116, h - 16, 21, color=SLATE)
                return nodes
    banner = len(body) > 1 and re.match(r"^\s*(结论|小结|总结|关键发现|主要发现)[：: ]",
                                       body[-1]["paragraphs"][0]["text"])
    if not banner:
        return text_stack(body, 64, top + 10, 1152, bottom - top - 10, 27, color=SLATE)
    y = bottom - 101
    nodes = [panel("conclusion banner", 64, y, 1152, 101, fill=NAVY, stroke=None),
             accent(88, y + 23, 4, 55, CYAN)]
    nodes += text_stack(body[-1:], 109, y + 27, 1070, 65, 30, bold=True, color=WHITE)
    cards = grid(body[:-1], 64, top, 1152, y - top - 23, columns=2, gap=24)
    if cards[0]["h"] < 100:
        return nodes + text_stack(body[:-1], 64, top, 1152, y - top - 23, 26, color=SLATE)
    for i, item in enumerate(cards, 1):
        x, b, w, h = (item[k] for k in ("x", "y", "w", "h"))
        nodes += [panel("conclusion topic", x, b, w, h, fill=ICE if i % 2 else "F8FAFC",
                        stroke=None, radius=0),
                  accent(x, b, w, 2, BLUE),
                  decoration("work number", f"{i:02d}", x + 22, b + 16, 85, 52, 37,
                             color="A6BBDD", bold=True)]
        paragraphs = item["paragraphs"]
        if len(paragraphs) > 1 and len(paragraphs[0]["text"]) <= 16:
            paragraphs = [dict(paragraphs[0], runs=[dict(run, bold=True) for run in paragraphs[0]["runs"]]),
                          *paragraphs[1:]]
        nodes += text_stack([dict(item, paragraphs=paragraphs)], x + 22, b + 72,
                            w - 44, h - 82, 25, color=SLATE)
    return nodes


def modern_chart_layout(body, evidence, top, bottom):
    charts = [n for n in evidence if n["type"] == "native_chart"]
    supporting = [n for n in evidence if n["type"] != "native_chart"]
    if len(charts) == 1:
        height = bottom - top
        body_height = height - (100 if supporting else 0)
        nodes = text_stack(body, 64, top + 8, 446, body_height - 8, 22, color=SLATE)
        nodes += evidence_grid(supporting, 64, top + body_height + 8, 446, 92,
                               modern=True, frame=False)
        return nodes + evidence_grid(charts, 534, top + 24, 682, height - 48,
                                     modern=True, stretch_charts=True)
    if len(charts) == 2:
        width = 878 if supporting else 1152
        height = min(bottom - top, 330 if body else 440)
        nodes = evidence_grid(charts, 64, top, width, height, modern=True, stretch_charts=True)
        nodes += text_stack(body, 64, top + height + 12, width, bottom - top - height - 12,
                            19, color=SLATE)
        if supporting:
            nodes += evidence_grid(supporting, 956, top, 260, bottom - top,
                                   columns=1, modern=True, frame=False)
        return nodes
    return None


def modern_layout(page, logos, title, body, evidence, tables, heading, *, cover, chapter, art, marker):
    section = SECTION.match(heading) if heading == page.title.strip() else None
    if section:
        heading = section.group().strip()
    header_nodes = modern_header(logos, heading, page.number, cover=cover, dark=bool(chapter))
    if cover:
        return WHITE, modern_cover(title, body, evidence, art.get("cover"), tables=tables) + header_nodes
    if chapter:
        return NAVY, modern_divider(title, body, chapter, art.get("divider"),
                                    evidence=evidence, marker=marker) + header_nodes
    nodes = header_nodes + text_stack(title, 64, 89, 1152, 136, 53, bold=True, color=NAVY)
    title_bottom = max((n["y"] + n["h"] for n in nodes if "paragraphs" in n), default=133)
    top, bottom = max(180, title_bottom + 14), 651
    if not (tables or evidence):
        if AGENDA.fullmatch(page.title):
            nodes += [accent(49, 103, 2, 44, BLUE), *modern_agenda(body, top + 32, bottom - top - 65)]
            return WHITE, nodes
        return COOL, nodes + modern_conclusion(body, top + 10, bottom)
    chart_only = len(evidence) == 1 and evidence[0]["type"] == "native_chart"
    if not tables and not chart_only and any(n["type"] == "native_chart" for n in evidence):
        chart_nodes = modern_chart_layout(body, evidence, top, bottom)
        if chart_nodes is not None:
            return COOL, nodes + chart_nodes
    if tables or chart_only:
        if body:
            notes = text_stack(body, 64, top, 1152, min(116, (bottom - top) * .31), 19, color=SLATE)
            nodes += notes
            top = notes[-1]["y"] + notes[-1]["h"] + 16
        height = bottom - top
        if tables:
            width = 584 if evidence else 1152
            nodes += [dict(n, editorial=True, modern=True, size=18)
                      for n in grid(tables, 64, top, width, height, columns=1)]
        if evidence:
            gallery = bool(tables and len(evidence) > 1)
            if gallery:
                nodes.append(panel("evidence gallery", 672, top, 544, height, stroke=HAIRLINE, radius=0))
            nodes += evidence_grid(evidence, 672 if tables else 64, top,
                                   544 if tables else 1152, height, columns=1,
                                   modern=True, frame=not gallery)
        return COOL, nodes
    left = (480 if len(evidence) == 1 else 438) if body else 0
    values = metrics(body) if len(evidence) == 1 and evidence[0]["type"] == "image" else []
    if len(values) >= 2:
        bottom -= 103
        nodes += [accent(64, bottom + 16, 1152, 1, HAIRLINE), *modern_kpis(values, bottom + 22)]
    if body:
        nodes += text_stack(body, 64, top + 12, left - 28, bottom - top - 12, 25, color=SLATE)
    nodes += evidence_grid(evidence, 64 + left, top, 1152 - left, bottom - top, modern=True)
    return COOL, nodes


def academic_scene(page, slide, heading, chapters=2, *, theme="warm-academic", art=None):
    logos, evidence, tables, retained_ids = visual_nodes(page, slide)
    blocks = sorted((b for b in page.text if b["shape_id"] not in retained_ids),
                    key=lambda b: (b["bounds"][1], b["bounds"][0]))
    title = [b for b in blocks if b["shape_id"] == page.title_id]
    body = with_captions(evidence, [b for b in blocks if b["shape_id"] != page.title_id])
    eyebrows = [b for b in body if b.get("role") == "section_eyebrow"]
    cover = (page.number == 1 and len(body) <= 6 and len(evidence) <= 1
             and all(n["type"] == "image" for n in evidence) and len(tables) <= 1
             and all(len(t["cells"]) <= 6 and len(t["cells"][0]) == 2 for t in tables))
    chapter = chapter_number(page.title)
    slide_height = slide.part.package.presentation_part.presentation.slide_height
    marker = [b for b in body if title and len(b["paragraphs"]) == 1
              and re.fullmatch(r"\s*\d{1,2}\s*", b["paragraphs"][0]["text"])
              and b["bounds"][0] < title[0]["bounds"][0]
              and abs(b["bounds"][1] - title[0]["bounds"][1]) < slide_height * .08]
    if len(marker) == 1:
        chapter = chapter or int(marker[0]["paragraphs"][0]["text"])
    else:
        marker = []
    divider = (not cover and bool(chapter) and not tables and len(body) <= 2
               and (not evidence or (len(evidence) == 1 and evidence[0]["type"] == "image")))
    if divider:
        body = [b for b in body if b not in marker]
    eyebrow = next((b for b in eyebrows if len(b["paragraphs"]) == 1), None) if not (cover or divider) else None
    if eyebrow:
        heading = " ".join(p["text"] for p in eyebrow["paragraphs"])
        body.remove(eyebrow)
    if chapter:
        if not eyebrow and SECTION.match(page.title):
            heading = page.title.strip() if len(page.title) <= 32 else SECTION.match(page.title).group().strip()
    bg = INK if divider else PAPER
    art = art or {}
    if theme == DEFAULT_THEME:
        bg, nodes = modern_layout(page, logos, title, body, evidence, tables, heading,
                                  cover=cover, chapter=chapter if divider else 0, art=art, marker=marker)
    elif cover:
        nodes = cover_layout(title, body, evidence, art.get("cover"), tables=tables)
        nodes += header(logos, heading, page.number, dark=True, cover=True)
    elif divider:
        nodes = divider_layout(title, body, chapter, chapters, art.get("divider"),
                               evidence=evidence, marker=marker)
        nodes += header(logos, heading, page.number, dark=True)
    else:
        nodes = header(logos, heading, page.number)
        title_nodes = text_stack(title, 54, 87, 1172, 120, 51, bold=True)
        nodes += title_nodes
        top = max(172, round(title_nodes[-1]["y"] + title_nodes[-1]["h"] + 12)) if title_nodes else 87
        bottom, width = 650, 1172
        height = bottom - top
        agenda = not evidence and not tables and bool(AGENDA.fullmatch(page.title))
        chart = len(evidence) == 1 and evidence[0]["type"] == "native_chart"
        if agenda:
            nodes += agenda_layout(body, top, height)
        elif tables or chart:
            if body:
                band_h = min(132, height * .36) if sum(len(b["paragraphs"]) for b in body) <= 4 else height * .39
                nodes += summary_band(body, top, width, band_h)
                top += band_h + 16
                height = bottom - top
            if tables and evidence:
                pair = len(evidence) == 2 and all(n["type"] == "image" for n in evidence)
                left = 554 if pair else 614
                nodes += table_grid(tables, 54, top, left, height, 23)
                nodes += evidence_grid(evidence, 72 + left, top, width - left - 18, height)
            elif tables:
                nodes += table_grid(tables, 54, top, width, height, 26)
            else:
                nodes += evidence_grid(evidence, 54, top, width, height, columns=1)
        elif evidence:
            if body:
                left = 476 if len(evidence) == 1 else 420
                values = metrics(body)
                if len(values) >= 2:
                    metric_h = 190 if len(values) > 2 else 96
                    nodes += kpi_cards(values, 54, top, left, metric_h, 2)
                    nodes += text_card(body, 54, top + metric_h + 14, left, height - metric_h - 14,
                                       maximum=25 if len(evidence) == 1 else 23)
                else:
                    nodes += text_card(body, 54, top, left, height)
                nodes += evidence_grid(evidence, 72 + left, top, width - left - 18, height)
            else:
                nodes += evidence_grid(evidence, 54, top, width, height)
        else:
            conclusion = []
            if len(body) > 1 and re.match(r"^\s*(结论|小结|总结|关键发现|主要发现)[：: ]",
                                          body[-1]["paragraphs"][0]["text"]):
                conclusion = [body.pop()]
                banner_h = min(104, height * .26)
                y = bottom - banner_h
                nodes += [panel("conclusion banner", 54, y, width, banner_h, fill=INK, stroke=None),
                          accent(73, y + 23, 5, banner_h - 46)]
                nodes += text_stack(conclusion, 91, y + 27, width - 62, banner_h - 35,
                                    29, bold=True, color=WHITE)
                height -= banner_h + 16
            if len(body) > 6:
                nodes += text_card(body, 54, top, width, height)
            else:
                for i, block in enumerate(grid(body, 54, top, width, height, columns=min(len(body), 3))):
                    badge = i + 1 if 1 < len(body) <= 3 and block["h"] > 180 else None
                    nodes += text_card([block], block["x"], block["y"], block["w"], block["h"],
                                       badge=badge, maximum=28)
    if eyebrow:
        label = next(n for n in nodes if n.get("name") == DECORATION + "heading")
        label.update(name="section_eyebrow", paragraphs=[dict(p, bold=True) for p in eyebrow["paragraphs"]])
    return dict(width=1280, height=720, bg=bg, notes=page.notes, nodes=[fit_object(n) for n in nodes],
                source_part=slide.part)


def original_scene(page, slide, width, height):
    scale = min(1280 / width, 720 / height)
    logos, evidence, tables, retained_ids = visual_nodes(page, slide, include_diagrams=False, include_chrome=True)
    nodes = []
    for node in [*logos, *evidence, *tables]:
        x, y, w, h = (v * scale for v in node["bounds"])
        if w >= 6 and h >= 6:
            nodes.append(dict(node, x=x, y=y, w=w, h=h))
    for block in page.text:
        x, y, w, h = (v * scale for v in block["bounds"])
        if w >= 8 and h >= 8:
            try:
                nodes += text_stack([block], x, y, w, h, 42 if block["shape_id"] == page.title_id else 24,
                                    bold=block["shape_id"] == page.title_id)
            except ValueError:
                nodes.append(text_box("原有文字 · 见 PPTX", x, y, w, h, 9))
    return dict(width=round(width * scale), height=round(height * scale), bg="FFFFFF", nodes=nodes)


def slide_title(slide):
    placeholder = slide.shapes.title
    if placeholder is not None and placeholder.text.strip():
        return placeholder.text
    candidates = [(bounds[1], bounds[0], shape.text) for shape, bounds in walk_shapes(slide.shapes)
                  if shape.has_text_frame and shape.text.strip()]
    return min(candidates, default=(0, 0, ""), key=lambda item: item[:2])[2]


def paragraph_inventory(page):
    return Counter((p["text"], p["level"]) for b in page.text if not b["name"].startswith(DECORATION)
                   for p in b["paragraphs"] if p["text"].strip())


def table_inventory(page):
    return Counter((tuple(map(tuple, t["cells"])), tuple(t["merges"])) for t in page.tables)


def number_tokens(text):
    return Counter(re.findall(r"[-+−]?\d+(?:[.,]\d+)*(?:[eE][+-]?\d+)?[%％]?", text))


def visible_numbers(page):
    text = [item for item, _ in paragraph_inventory(page).elements()]
    text.extend(cell for t in page.tables for row in t["cells"] for cell in row)
    return number_tokens("\n".join(text))


def quantity_values(page):
    return {re.sub(r"\s+", "", match.group()) for text, _ in paragraph_inventory(page)
            for match in METRIC.finditer(text)}


def number_inventory(page):
    return visible_numbers(page) + number_tokens(page.notes)


def copy_notes(page, copy_mode):
    if copy_mode == "exact":
        return page.notes
    originals = "\n\n".join("\n".join(p["text"] for p in block["paragraphs"]) for block in page.text)
    return "\n\n".join(filter(None, (page.notes, ORIGINAL_NOTES_HEADING + "\n" + originals)))


def equation_inventory(page):
    def structure(element):
        return (element.tag, tuple(sorted(element.attrib.items())), element.text, element.tail,
                tuple(structure(child) for child in element))

    return Counter((item["format"], tuple(structure(etree.fromstring(xml.encode("utf-8"))) for xml in item["math_xml"]),
                    tuple(item["preview_hashes"])) for item in page.equations)


def part_fingerprint(part, seen=None):
    seen = set() if seen is None else seen
    if part in seen:
        return ()
    seen.add(part)
    return (part.content_type, hashlib.sha256(part.blob).hexdigest(),
            tuple((rid, r.reltype, r.target_ref if r.is_external else part_fingerprint(r.target_part, seen))
                  for rid, r in sorted(part.rels.items()) if r.reltype.rsplit("/", 1)[-1] != "slide"))


def chart_inventory(slide):
    return Counter(part_fingerprint(shape.chart.part) for shape, _ in walk_shapes(slide.shapes) if shape.has_chart)


def verify_redesign(source, output, pages=None, *, decorative_images=None, copy_mode="exact"):
    if copy_mode not in COPY_MODES:
        raise ValueError("copy_mode 须为 exact 或 concise")
    original, exported = source_deck(source), source_deck(output)
    selection = page_numbers(pages, len(original.slides))
    decorative_images = {int(page): images for page, images in (decorative_images or {}).items()}
    if len(selection) != len(exported.slides):
        return dict(passed=False, error="导出页数与选定页数不符", pages=[])
    entries = []
    for i, number in enumerate(selection):
        source_slide, output_slide = original.slides[number - 1], exported.slides[i]
        expected = read_page(source_slide, number, original.slide_width, original.slide_height)
        actual = read_page(output_slide, number, exported.slide_width, exported.slide_height, inherited=False)
        art = Counter((item["name"], item["sha256"]) for item in decorative_images.get(number, []))
        expected_images = Counter(x["sha256"] for x in expected.images if x["role"] != "chrome")
        images = Counter()
        for image in actual.images:
            key = image["name"], image["sha256"]
            if art[key]:
                art[key] -= 1
            else:
                images[image["sha256"]] += 1
        checks = {
            "paragraphs": (paragraph_inventory(expected) == paragraph_inventory(actual)
                           if copy_mode == "exact" else bool(paragraph_inventory(actual)) or not expected.text),
            "tables": table_inventory(expected) == table_inventory(actual),
            "images": expected_images == images,
            "charts": chart_inventory(source_slide) == chart_inventory(output_slide),
            "notes": copy_notes(expected, copy_mode) == actual.notes,
            "numbers": (number_inventory(expected) == number_inventory(actual) if copy_mode == "exact"
                        else visible_numbers(expected).keys() == visible_numbers(actual).keys()),
            "equations": equation_inventory(expected) == equation_inventory(actual),
        }
        counts = {key: [len(getattr(page, key)) for page in (expected, actual)]
                  for key in ("tables", "charts", "equations")}
        if copy_mode == "concise":
            checks["quantities"] = quantity_values(expected) <= quantity_values(actual)
        checks["decorative_art"] = not any(art.values())
        counts["images"] = [sum(expected_images.values()), sum(images.values())]
        counts["decorative_art"] = len(actual.images) - sum(images.values())
        counts["numbers"] = [(len(visible_numbers(page)) if copy_mode == "concise" else
                              sum(number_inventory(page).values())) for page in (expected, actual)]
        entries.append(dict(source_page=number, output_page=i + 1, passed=all(checks.values()),
                            checks=checks, counts=counts))
    return dict(passed=all(entry["passed"] for entry in entries), pages=entries)


COM_EXPORT = r"""
param($ProgId, $Source, $Destination, $Pages, $Width)
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject $ProgId
$deck = $null
try {
    $deck = $app.Presentations.Open($Source, -1, 0, 0)
    $width = [int]$Width
    $height = [int]($width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
    foreach ($number in $Pages.Split(',')) {
        $file = Join-Path $Destination ("{0}.png" -f $number)
        $deck.Slides.Item([int]$number).Export($file, 'PNG', $width, $height)
    }
} finally {
    if ($deck) { $deck.Close() }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
"""


def office_images(source, pages, directory, *, width=1280):
    directory.mkdir()
    images = [directory / f"{p}.png" for p in pages]
    failures = []

    def run(args, label, env=None):
        try:
            subprocess.run(args, capture_output=True, check=True, timeout=45, env=env)
            return True
        except (OSError, subprocess.SubprocessError) as error:
            failures.append(f"{label}: {type(error).__name__}")
            return False

    powershell = shutil.which("powershell.exe")
    if powershell and os.name == "nt":
        variables = ("PROG", "SOURCE", "DIR", "PAGES", "WIDTH")
        args = " ".join("$env:FRAMEDECK_REDESIGN_" + key for key in variables)
        code = f"& {{\n{COM_EXPORT}\n}} {args}"
        encoded = base64.b64encode(code.encode("utf-16-le")).decode("ascii")
        for progid, label in (("PowerPoint.Application", "PowerPoint"), ("KWPP.Application", "WPS")):
            for path in images:
                path.unlink(missing_ok=True)
            env = os.environ.copy()
            values = (progid, str(source), str(directory), ",".join(map(str, pages)), str(width))
            env.update({"FRAMEDECK_REDESIGN_" + key: value for key, value in zip(variables, values)})
            if run([powershell, "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded], label, env) and all(p.is_file() for p in images):
                return images, label, failures
    executable = ("soffice.com" if os.name == "nt" else "soffice")
    lo = shutil.which(executable)
    if lo is None and os.name == "nt":
        candidate = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "LibreOffice/program" / executable
        if candidate.is_file():
            lo = str(candidate)
    pdftoppm = shutil.which("pdftoppm")
    if lo and pdftoppm:
        profile = directory / "profile"
        pdf = directory / (source.stem + ".pdf")
        if run([lo, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--convert-to", "pdf",
                "--outdir", str(directory), str(source)], "LibreOffice") and pdf.is_file():
            for path in images:
                path.unlink(missing_ok=True)
            for p in pages:
                run([pdftoppm, "-png", "-f", str(p), "-l", str(p), "-singlefile",
                     "-scale-to", str(width), str(pdf), str(directory / str(p))], "pdftoppm")
            if all(p.is_file() for p in images):
                return images, "LibreOffice", failures
    return None, "解析还原（近似，部分对象为占位）", failures


def comparison(before, after, pages, labels, dest, *, modern=False, concepts=None):
    panel_w, panel_h = 880, 495
    gutter, header, margin = 18, 48, 24
    pitch = panel_h + header + gutter
    columns = (before, after) if concepts is None else (before, concepts, after)
    im = Image.new("RGB", (len(columns) * (panel_w + gutter) - gutter + 2 * margin, len(pages) * pitch + 2 * margin),
                   "#E9EFF8" if modern else "#E6EFEB")
    draw = ImageDraw.Draw(im)
    for i, number in enumerate(pages):
        top = margin + pitch * i
        for col, (images, label) in enumerate(zip(columns, labels, strict=True)):
            x = margin + col * (panel_w + gutter)
            draw.text((x, top + 9), f"原稿第 {number:02d} 页  ·  {label}",
                      font=render.font(21, True), fill="#0F172A" if modern else "#193734")
            with Image.open(images[i]) as page:
                image = ImageOps.pad(page.convert("RGB"), (panel_w, panel_h), Image.Resampling.LANCZOS, "#FFFFFF")
            im.paste(image, (x, top + header))
    im.save(dest)


def run(source, out, pages=None, style=None, *, theme=DEFAULT_THEME, cover_art=None, divider_art=None):
    source, out = Path(source).resolve(), Path(out).resolve()
    if style is not None:
        if style != "academic":
            raise ValueError("旧版 --style 参数仅支持 academic")
        theme = "warm-academic"
    if theme not in THEMES:
        raise ValueError(f"未知翻新主题：{theme}")
    art, hashes = {}, {}
    for role, file in (("cover", cover_art), ("divider", divider_art)):
        if file is not None:
            path = Path(file).resolve()
            try:
                with Image.open(path) as image:
                    if image.format not in ("JPEG", "PNG"):
                        raise ValueError("请使用 JPEG 或 PNG")
                    image.verify()
                hashes[path] = hashlib.sha256(path.read_bytes()).hexdigest()
            except (OSError, ValueError) as error:
                raise ValueError(f"无法读取 --{role}-art 图片：{path}（{error}）") from error
            art[role] = path
    if source.suffix.lower() != ".pptx" or not source.is_file():
        raise ValueError(f"找不到可读的 .pptx 文件：{source}")
    if out.exists() and (not out.is_dir() or any(out.iterdir())):
        raise ValueError("请使用新的输出目录或空目录")
    deck = source_deck(source)
    selection = page_numbers(pages, len(deck.slides))
    out.parent.mkdir(parents=True, exist_ok=True)
    modern = theme == DEFAULT_THEME
    suffix = f"{len(selection)}p" + ("_modern" if modern else "")
    native_name = f"redesigned_{suffix}.pptx"
    montage_name = f"before_after_{suffix}.png"
    with tempfile.TemporaryDirectory(prefix="redesign-") as temp:
        work = Path(temp)
        with tempfile.TemporaryDirectory(prefix=".redesign-", dir=out.parent) as transaction:
            stage = Path(transaction) / "result"
            stage.mkdir()
            source_slides = [deck.slides[i - 1] for i in selection]
            imported = [read_page(slide, i, deck.slide_width, deck.slide_height, stage)
                        for i, slide in zip(selection, source_slides)]
            scenes = []
            heading = "学术汇报"
            by_page = dict(zip(selection, imported))
            titles = [by_page[i].title if i in by_page else slide_title(slide)
                      for i, slide in enumerate(deck.slides, 1)]
            chapters = max(map(chapter_number, titles), default=0)
            for i, (slide, title) in enumerate(zip(deck.slides, titles), 1):
                if i in by_page:
                    scenes.append((i, academic_scene(by_page[i], slide, heading, chapters,
                                                     theme=theme, art=art)))
                if 0 < len(title) <= 32 and SECTION.match(title):
                    heading = title.strip()
            ordered = dict(scenes)
            scenes = [ordered[i] for i in selection]
            manifest = {i: [dict(name=n["name"], sha256=hashes[n["file"]])
                            for n in ordered[i]["nodes"] if n.get("decorative_art")] for i in selection}
            manifest = {i: items for i, items in manifest.items() if items}
            (stage / "source_pages.json").write_text(json.dumps([asdict(p) for p in imported],
                                                               ensure_ascii=False, indent=2), encoding="utf-8")
            render.decks(scenes, stage, stage, editable_name=native_name)
            report = verify_redesign(source, stage / native_name, selection, decorative_images=manifest)
            if not report["passed"]:
                failures = [f"{p['source_page']}: " + ", ".join(k for k, ok in p["checks"].items() if not ok)
                            for p in report["pages"] if not p["passed"]]
                raise ValueError("保真校验未通过：" + "；".join(failures))
            before, before_kind, before_errors = office_images(source, selection, work / "before")
            after, after_kind, after_errors = office_images(stage / native_name, list(range(1, len(selection) + 1)), work / "after")
            if before is None:
                before = [work / f"before-{i}.png" for i in selection]
                for page, slide, path in zip(imported, source_slides, before):
                    render.proof(original_scene(page, slide, deck.slide_width, deck.slide_height), stage, path)
            if after is None:
                after_kind = "原生场景预览（部分对象为占位）"
                after = [work / f"after-{i}.png" for i in selection]
                for scene, path in zip(scenes, after):
                    render.proof(scene, stage, path)
            comparison(before, after, selection, ("原页 / " + before_kind, "优化页 / " + after_kind),
                       stage / montage_name, modern=modern)
            report.update(source=str(source), output=native_name, comparison=montage_name, theme=theme,
                          style="academic" if not modern else theme, decorative_images=manifest,
                          preview=dict(before=before_kind, after=after_kind, before_attempts=before_errors,
                                       after_attempts=after_errors))
            (stage / "fidelity_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
            if out.is_dir():
                out.rmdir()
            stage.rename(out)
    return report
