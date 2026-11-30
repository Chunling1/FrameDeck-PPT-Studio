"""Read source slide content without passing it through generated-plan schemas."""

import hashlib
import io
import math
import re
from pathlib import Path

from PIL import Image, ImageDraw
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from models import ImportedPage

MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
MATH = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
A14_MATH = "{http://schemas.microsoft.com/office/drawing/2010/main}m"
REL_NS = qn("r:id").split("}")[0] + "}"


def math_elements(element):
    return [child for child in element.iter()
            if child.tag in (A14_MATH, MATH + "oMathPara", MATH + "oMath")
            and not any(p.tag in (A14_MATH, MATH + "oMathPara", MATH + "oMath")
                        for p in child.iterancestors())]


def equation_data(shape):
    element = shape._element
    math_nodes = math_elements(element)
    if math_nodes:
        kind = "omml"
    elif any(
        rid in shape.part.rels and not shape.part.rels[rid].is_external
        and (b"Equation Native" in shape.part.related_part(rid).blob
             or "Equation Native".encode("utf-16-le") in shape.part.related_part(rid).blob
             or "equation" in ole.get("progId", "").casefold()
             or "mathtype" in ole.get("progId", "").casefold())
        for ole in element.iter(qn("p:oleObj")) if (rid := ole.get(qn("r:id")))
    ):
        kind = "ole"
    else:
        return None
    wrapper = element.getparent()
    if wrapper is not None and wrapper.tag == MC + "Choice":
        element = wrapper.getparent()
    relations = {}
    for child in element.iter():
        for attr, rid in child.attrib.items():
            if attr.startswith(REL_NS) and rid in shape.part.rels:
                rel = shape.part.rels[rid]
                relations[rid] = (rel.target_ref if rel.is_external else
                                  hashlib.sha256(rel.target_part.blob).hexdigest())
    return dict(format=kind, xml=etree.tostring(element, encoding="unicode"),
                math_xml=[etree.tostring(node, encoding="unicode") for node in math_nodes],
                preview_hashes=sorted(relations.values()))


def page_numbers(pages, total):
    if pages is None:
        result = list(range(1, total + 1))
    else:
        tokens = pages.split(",") if isinstance(pages, str) else list(pages)
        try:
            result = [int(str(token).strip()) for token in tokens]
        except ValueError:
            raise ValueError("页码须为逗号分隔的正整数") from None
    if not result or len(set(result)) != len(result) or any(not 1 <= i <= total for i in result):
        raise ValueError(f"页码必须唯一，且在 1–{total} 范围内")
    return result


def source_deck(source):
    if isinstance(source, bytes):
        return Presentation(io.BytesIO(source))
    return Presentation(str(source) if isinstance(source, Path) else source)


def walk_shapes(shapes, project=None):
    """Yield leaf shapes and slide-coordinate bounds, including nested group transforms."""
    if project is None:
        def project(x, y):
            return x, y
    def members():
        yield from shapes
        for wrapper in shapes._spTree.findall(MC + "AlternateContent"):
            for choice in wrapper.findall(MC + "Choice"):
                candidate = next((el for el in choice if el.tag == qn("p:sp") and math_elements(el)), None)
                if candidate is not None:
                    yield shapes._shape_factory(candidate)
                    break

    for shape in members():
        x, y, w, h = (getattr(shape, key) or 0 for key in ("left", "top", "width", "height"))
        rotation = math.radians(shape.rotation or 0)
        cos, sin = math.cos(rotation), math.sin(rotation)
        transforms = shape._element.xpath("./p:spPr/a:xfrm | ./p:grpSpPr/a:xfrm | ./p:xfrm")
        xf = transforms[0] if transforms else None
        flip_x = -1 if xf is not None and xf.get("flipH") in ("1", "true") else 1
        flip_y = -1 if xf is not None and xf.get("flipV") in ("1", "true") else 1

        def transform(local_x, local_y):
            dx = (local_x - x - w / 2) * flip_x
            dy = (local_y - y - h / 2) * flip_y
            return project(x + w / 2 + dx * cos - dy * sin, y + h / 2 + dx * sin + dy * cos)

        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            cx, cy = (int(xf.chOff.get(k)) for k in ("x", "y"))
            cw, ch = (int(xf.chExt.get(k)) for k in ("cx", "cy"))

            def group_transform(local_x, local_y):
                return transform(x + (local_x - cx) * w / (cw or w or 1),
                                 y + (local_y - cy) * h / (ch or h or 1))

            yield from walk_shapes(shape.shapes, group_transform)
        else:
            corners = [transform(a, b) for a in (x, x + w) for b in (y, y + h)]
            xs, ys = zip(*corners)
            yield shape, [round(min(xs)), round(min(ys)), round(max(xs) - min(xs)), round(max(ys) - min(ys))]


def chart_data(chart):
    plots = []
    for plot in chart._chartSpace.xpath("./c:chart/c:plotArea/*[c:ser]"):
        series = []
        for item in plot.findall(qn("c:ser")):
            data = {}
            for field in ("tx", "cat", "val", "xVal", "yVal", "bubbleSize"):
                elements = item.xpath(f"./c:{field}")
                if elements:
                    data[field] = {
                        "values": [value.text or "" for value in elements[0].xpath(".//c:v")],
                        "formulas": [value.text or "" for value in elements[0].xpath(".//c:f")],
                        "points": [dict(index=p.get("idx"), value="".join(p.itertext()))
                                   for p in elements[0].xpath(".//c:pt")],
                    }
            series.append(data)
        grouping = plot.find(qn("c:grouping"))
        plots.append(dict(type=plot.tag.split("}")[-1], series=series,
                          grouping=grouping.get("val") if grouping is not None else None))
    return plots


def image_parts(shape):
    for blip in shape._element.xpath("./p:blipFill/a:blip | ./p:spPr/a:blipFill/a:blip"):
        for element in blip.iter():
            rel = element.get(qn("r:embed"))
            if rel:
                yield shape.part.related_part(rel)


def picture_asset(part, number, shape, bounds, width, height, root, index, inherited=False):
    blob = part.blob
    checksum = hashlib.sha256(blob).hexdigest()
    suffix = part.partname.ext.lower()
    try:
        with Image.open(io.BytesIO(blob)) as image:
            pixel_width, pixel_height = image.size
    except (OSError, ValueError):
        pixel_width, pixel_height = (max(1, round(value / 9525)) for value in bounds[2:])
    _, y, w, h = bounds
    ratio = pixel_width / pixel_height
    role = "figure"
    if inherited:
        if ratio >= 8.0 or ratio <= .125:
            role = "chrome"
        elif .2 <= ratio <= 7.8 and w * h < width * height * .12 and y < height * .18:
            role = "logo"
    elif w <= width * .23 and h <= height * .19 and (y < height * .16 or y + h > height * .84):
        role = "logo"
    file = f"assets/{checksum}.{suffix}"
    if root is not None:
        (root / "assets").mkdir(parents=True, exist_ok=True)
        (root / file).write_bytes(blob)
    return dict(id=f"P{number}-A{index}", shape_id=shape.shape_id, inherited=inherited,
                part=str(shape.part.partname),
                name=shape.name, file=file, sha256=checksum, policy="exact",
                role=role, aspect_ratio=ratio,
                width=pixel_width, height=pixel_height, bounds=bounds,
                description=shape._element.xpath("./*/p:cNvPr/@descr | ./*/p:cNvPr/@title"))


def paragraph_data(p):
    return dict(text=p.text, level=p.level, runs=[dict(text=r.text, bold=r.font.bold) for r in p.runs])


def title_block(blocks, title_id, width, height):
    candidates = [b for b in blocks if b.get("role") != "section_eyebrow"] or blocks
    # A standalone chapter number is commonly larger and higher than the adjacent title.
    titles = [b for b in candidates if not re.fullmatch(r"\s*\d{1,2}\s*", b["paragraphs"][0]["text"])]
    candidates = titles or candidates
    placeholder = next((b for b in candidates if b["shape_id"] == title_id), None)
    if placeholder is not None or not candidates:
        return placeholder
    top = min(b["bounds"][1] for b in candidates)
    upper = [b for b in candidates if b["bounds"][1] <= top + height * .045]
    return min(upper, key=lambda b: (b["bounds"][0] >= width * .45, -b["font_size"],
                                     b["bounds"][1], b["bounds"][0]))


def table_data(table):
    return {
        "cells": [[cell.text for cell in row.cells] for row in table.rows],
        "merges": [(i, j, cell.span_height, cell.span_width)
                   for i, row in enumerate(table.rows) for j, cell in enumerate(row.cells)
                   if cell.is_merge_origin],
    }


def read_page(slide, number, width, height, asset_root=None, *, inherited=True):
    text, tables, charts, images, equations = [], [], [], [], []
    placeholder = slide.shapes.title
    title_id = placeholder.shape_id if placeholder is not None and placeholder.text.strip() else None
    for shape, bounds in walk_shapes(slide.shapes):
        location = dict(shape_id=shape.shape_id, bounds=bounds, name=shape.name)
        if equation := equation_data(shape):
            equations.append(dict(location, **equation))
        if shape.has_text_frame and shape.text.strip():
            paragraphs = shape.text_frame.paragraphs
            size = max((r.font.size.pt for p in paragraphs for r in p.runs
                        if r.text.strip() and r.font.size is not None), default=0)
            block = dict(**location, font_size=size, paragraphs=[paragraph_data(p) for p in paragraphs])
            x, y, w, _ = bounds
            if y < height * .16 and (x >= width * .45 or (x >= width * .44 and x + w >= width * .95)):
                block["role"] = "section_eyebrow"
            text.append(block)
        if shape.has_table:
            tables.append(dict(**location, **table_data(shape.table)))
        if shape.has_chart:
            chart = shape.chart
            titles = chart._chartSpace.xpath("./c:chart/c:title//a:t | ./c:chart/c:title//c:v")
            rid = chart._chartSpace.xlsx_part_rId
            relation = chart.part.rels.get(rid) if rid else None
            book = relation.target_part if relation is not None and not relation.is_external else None
            workbook = None
            if book is not None:
                blob = book.blob
                digest = hashlib.sha256(blob).hexdigest()
                file = f"assets/{digest}.{book.partname.ext}"
                workbook = dict(file=file, sha256=digest)
                if asset_root is not None:
                    (asset_root / "assets").mkdir(parents=True, exist_ok=True)
                    (asset_root / file).write_bytes(blob)
            charts.append(dict(**location, plots=chart_data(chart), title="".join(t.text or "" for t in titles),
                               workbook=workbook))
        for part in image_parts(shape):
            images.append(picture_asset(part, number, shape, bounds, width, height, asset_root, len(images) + 1))
    if inherited:
        # Picture placeholders inherit geometry but do not display the template's sample image.
        layers = [slide.slide_layout]
        if slide.slide_layout._element.get("showMasterSp") not in ("0", "false"):
            layers.append(slide.slide_layout.slide_master)
        if slide._element.get("showMasterSp") not in ("0", "false"):
            for layer in layers:
                for shape, bounds in walk_shapes(layer.shapes):
                    if not shape.is_placeholder:
                        for part in image_parts(shape):
                            images.append(picture_asset(part, number, shape, bounds, width, height,
                                                        asset_root, len(images) + 1, inherited=True))
    block = title_block(text, title_id, width, height)
    title_id = block["shape_id"] if block else None
    title = "\n".join(p["text"] for p in block["paragraphs"]) if block else ""
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return ImportedPage(number, title, title_id, text, tables, charts, images,
                        notes.text if notes else "", equations=equations)


def ingest_pptx(source, asset_root=None, pages=None):
    deck = source_deck(source)
    imported = [read_page(deck.slides[i - 1], i, deck.slide_width, deck.slide_height, asset_root)
                for i in page_numbers(pages, len(deck.slides))]
    for page in imported:
        visual_inventory(page)
        if asset_root is not None:
            render_references(page, Path(asset_root), (deck.slide_width, deck.slide_height))
    return imported


CHART_LABELS = {
    "lineChart": "折线图", "line3DChart": "折线图", "barChart": "柱状／条形图",
    "bar3DChart": "柱状／条形图", "pieChart": "饼图", "doughnutChart": "环形图",
    "scatterChart": "散点图", "bubbleChart": "气泡图", "areaChart": "面积图",
    "radarChart": "雷达图",
}


def image_caption(image, page):
    description = " · ".join(text for text in image["description"]
                             if text and text != image["name"] and not re.fullmatch(r"image\d*\.\w+", text, re.I))
    if description:
        return description
    if image["role"] == "figure":
        x, y, w, h = image["bounds"]
        nearby = []
        for block in page.text:
            text = "\n".join(p["text"] for p in block["paragraphs"])
            a, b, c, d = block["bounds"]
            gap = b - (y + h)
            if (re.match(r"^\s*(?:图|Fig\.?\s*)\s*[\d一二三四五六七八九十]", text, re.I)
                    and -d <= gap <= max(2 * d, h * .2) and min(x + w, a + c) > max(x, a)):
                nearby.append((abs(gap), abs(x + w / 2 - a - c / 2), text))
        if nearby:
            return min(nearby)[2]
    return image["name"]


def visual_inventory(page):
    """Describe source assets before rendering their visual references."""
    assets = []
    by_shape = {}
    for index, image in enumerate(page.images):
        if image["role"] == "chrome":
            continue
        key = image["part"], image["shape_id"]
        if key in by_shape:
            by_shape[key].setdefault("alternate_files", []).append(image["file"])
            continue
        kind = "logo" if image["role"] == "logo" else "image"
        caption = image_caption(image, page)
        tag = f"{'Logo' if kind == 'logo' else '原图'}：{caption}"
        asset = dict(id=f"A{len(by_shape) + 1}", kind=kind, image_index=index,
                     tag=tag, summary=caption, caption=caption,
                     **{key: image[key] for key in ("file", "width", "height", "aspect_ratio", "bounds")})
        by_shape[key] = asset
        assets.append(asset)
    for kind, prefix, items in (("table", "T", page.tables), ("chart", "C", page.charts)):
        for index, item in enumerate(items):
            w, h = item["bounds"][2:]
            asset = dict(id=f"{prefix}{index + 1}", kind=kind,
                         file=f"assets/p{page.number:02d}_{kind}_{index + 1}.png",
                         aspect_ratio=max(1, w) / max(1, h), bounds=item["bounds"])
            if kind == "table":
                rows, cols = len(item["cells"]), len(item["cells"][0])
                headers = " / ".join(cell.replace("\n", " ").strip() for cell in item["cells"][0] if cell.strip())
                if cols > 1 and item["cells"][0][0].strip() in {"项目", "指标", "参数", "考核指标"}:
                    labels = " / ".join(row[0].replace("\n", " ").strip() for row in item["cells"][1:] if row[0].strip())
                    headers = "；".join(filter(None, (headers, labels)))
                tag = f"表格（{rows}行{cols}列）"
                summary = f"{tag}：{headers}" if headers else tag
                asset.update(table_index=index, rows=rows, cols=cols, tag=summary, summary=summary)
            else:
                types = list(dict.fromkeys(plot["type"] for plot in item["plots"]))
                names = [series["tx"]["values"][0] for plot in item["plots"] for series in plot["series"]
                         if series.get("tx", {}).get("values")]
                label = " / ".join(CHART_LABELS.get(t, t) for t in types) or "原生图表"
                subject = " · ".join(filter(None, (item["title"], " vs ".join(names))))
                summary = f"{label}：{subject}" if subject else label
                asset.update(chart_index=index, chart_type=" / ".join(types), series_names=names,
                             tag=summary, summary=summary)
            assets.append(asset)
    for index, equation in enumerate(page.equations):
        w, h = equation["bounds"][2:]
        prefix = f"assets/p{page.number:02d}_equation_{index + 1}"
        assets.append(dict(id=f"E{index + 1}", kind="equation", equation_index=index,
                           file=prefix + ".xml", bounds=equation["bounds"],
                           aspect_ratio=max(1, w) / max(1, h),
                           tag="原始公式", summary=f"原始公式（{equation['format']}）"))
    page.visual_assets = assets
    return assets


def crop_asset(page_image, bounds, slide_size, output):
    if page_image is None:
        return False
    with Image.open(page_image) as image:
        x, y, w, h = bounds
        sx, sy = image.width / slide_size[0], image.height / slide_size[1]
        left, top, right, bottom = (round(v) for v in (x * sx, y * sy, (x + w) * sx, (y + h) * sy))
        if not (0 <= left < right <= image.width and 0 <= top < bottom <= image.height):
            return False
        image.convert("RGB").crop((left, top, right, bottom)).save(output)
    return True


def render_references(page, root, slide_size, *, power_point_page=None, office_page=None):
    import render

    (root / "assets").mkdir(parents=True, exist_ok=True)
    for asset in page.visual_assets:
        file = root / asset["file"]
        kind = asset["kind"]
        if kind == "equation":
            file.write_text(page.equations[asset["equation_index"]]["xml"], encoding="utf-8")
            preview = file.with_suffix(".png")
            if crop_asset(office_page, asset["bounds"], slide_size, preview):
                asset["reference_file"] = preview.relative_to(root).as_posix()
            continue
        if kind in ("image", "logo"):
            try:
                with Image.open(file) as image:
                    if image.format in ("PNG", "JPEG", "WEBP"):
                        continue
                    reference = f"assets/p{page.number:02d}_{asset['id']}.png"
                    image.convert("RGBA").save(root / reference)
            except (OSError, ValueError):
                if office_page is None:
                    # Legacy ingest callers can still use the original file.
                    continue
                reference = f"assets/p{page.number:02d}_{asset['id']}.png"
                if not crop_asset(office_page, asset["bounds"], slide_size, root / reference):
                    continue
            asset["reference_file"] = reference
            continue
        ratio = asset["aspect_ratio"]
        width = max(400, min(1800, round(1100 * ratio)))
        height = max(400, min(1500, round(width / ratio)))
        if kind == "table":
            table = page.tables[asset["table_index"]]
            im = Image.new("RGB", (width, height), "white")
            render.draw_table(ImageDraw.Draw(im), dict(table, x=12, y=12, w=width - 24,
                                                       h=height - 24, size=height // 13, editorial=True,
                                                       modern=True))
            im.save(file)
            asset["renderer"] = "Pillow"
        else:
            cropped = crop_asset(power_point_page, asset["bounds"], slide_size, file)
            if not cropped:
                render.chart_reference(page.charts[asset["chart_index"]], width, height, file)
            asset["renderer"] = "PowerPoint" if cropped else "Pillow"
