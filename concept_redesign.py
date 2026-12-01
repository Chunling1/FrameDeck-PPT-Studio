"""Plan and compile an image-guided redesign with original PowerPoint evidence."""

import hashlib
import json
import math
import re
import shutil
import tempfile
from collections import Counter
from contextlib import contextmanager
from dataclasses import asdict
from pathlib import Path

from PIL import Image

import agent_backend
import redesign
import render
import visual_anchors
from pptx_ingest import page_numbers, read_page, render_references, source_deck, visual_inventory


PLAN = (
    "阅读原页文字、备注与全部附图，按 visual_assets 的 ID 核实素材内容，输出 JSON。"
    "asset_tags 为 {asset_id: 标签}。layout_plan 包含 reading_order、hierarchy 两个字符串，以及 "
    "placements 为 {asset_id: {region: 摆放区域, share: 占整页面积百分比}}。"
    "image_prompt 用自然画面语言描述整页背景、图文层级、阅读动线、对齐、留白与各 ID 的位置和比例。"
    "本页证据来自附件，所有原图、Logo、表格及图表按来源组织，切勿假造文案或数据。"
    "备注供理解，原本未上屏的备注不上屏。风格样张只用于视觉语言。"
)
COMPILER = (
    "按附带的整页构图图像测量位置和样式，输出 JSON。"
    "使用 canvas 画布像素、6 位 HEX 色值。返回 background、panels、texts、rules、crops 和 native_slots。"
    "panels 每项含 x/y/w/h/fill，可选 corner_radius、stroke、stroke_width、shadow 和 "
    "accent_bar:{side:left|top,color,width}。用 panels 编译浮起卡片、公式白底和 KPI 摘要条，rules 只编译细分隔线。"
    "texts 每项含原始 text、x/y/w/h、size，可加 source_shape_id、runs、fill、corner_radius、"
    "stroke、pad_x/pad_y、color、bold、align、valign。每个原始文本框逐字引用一次，包括标点、空白与断行。"
    "使用 runs 时拼接后须等于 text。rules 每项含 x/y/w/h/color。"
    "native_slots 每项含 asset_id/kind/x/y/w/h，每个素材 ID 恰好一次。"
    "表格字号按内容自动适配，完成项首行由引擎加粗标蓝。公式使用 equation 槽位，原样回填。"
    "crops 只用于纯装饰，包含 purpose=decoration 及 x/y/w/h，与任何正文、原生槽位均不重叠。"
    "视觉锚点是测量候选，按参考图核对。成品的图表、表格和图片全部使用原 PPT 本体。"
)
CONCISE = (
    "copy_mode=concise：用简洁、准确、可以独立阅读的上屏要点替代长句。正文 size 至少 24（18 pt），"
    "优先 29（约 22 pt），引用、标题眉和图注保留必要的独立层级。保留原文的每个数字及其上下文、"
    "范围、单位和符号。勿添加原稿没有的数字。用 runs 标蓝 #1D5BFF（JSON 写 1D5BFF）突出指标。"
    "可以将少量原文指标用于顶部 KPI 摘要条。runs 拼接必须等于 text。"
    "完整原文由程序追加到备注，无需在 spec 提供备注。每个原生证据 ID 恰好一次。"
)
GEOMETRY = ("x", "y", "w", "h")
HEX = re.compile(r"[0-9a-fA-F]{6}")


def write_json(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


@contextmanager
def output_directory(path):
    path = Path(path).resolve()
    if path.exists() and (not path.is_dir() or any(path.iterdir())):
        raise ValueError("请使用新的输出目录或空目录")
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".concept-", dir=path.parent) as temp:
        stage = Path(temp) / "result"
        stage.mkdir()
        yield stage
        if path.is_dir():
            path.rmdir()
        stage.rename(path)


def digest(path):
    with Path(path).open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def chart_previews(scene, entry, root):
    assets = [asset for asset in entry["visual_assets"] if asset["kind"] == "chart"]
    nodes = [node for node in scene["nodes"] if node["type"] == "native_chart"]
    by_id = {node["source_shape"].shape_id: node for node in nodes}
    for asset in assets:
        chart = entry["charts"][asset["chart_index"]]
        if chart["shape_id"] in by_id:
            by_id[chart["shape_id"]]["preview"] = root / asset["file"]


def prepare(source, out, pages=None, *, style_references=()):
    source, out = Path(source).resolve(), Path(out).resolve()
    if source.suffix.lower() != ".pptx" or not source.is_file():
        raise ValueError(f"找不到可读的 .pptx 文件：{source}")
    fingerprint = digest(source)
    deck = source_deck(source)
    selection = page_numbers(pages, len(deck.slides))
    scale = min(render.W / deck.slide_width, render.H / deck.slide_height)
    width, height = (round(n * scale) for n in (deck.slide_width, deck.slide_height))
    if min(width, height) < 64:
        raise ValueError("源稿画幅过窄，无法制作构图参考")
    canvas = dict(width=width, height=height)
    with output_directory(out) as stage, tempfile.TemporaryDirectory(prefix="concept-office-") as temp:
        assets_dir = stage / "assets"
        assets_dir.mkdir()
        style = []
        for i, file in enumerate(style_references, 1):
            with Image.open(file) as im:
                ref = assets_dir / f"style_{i:02d}.png"
                im.convert("RGBA").save(ref)
            style.append(ref.relative_to(stage).as_posix())
        before, renderer, failures = redesign.office_images(source, selection, Path(temp) / "source", width=3840)
        entries = []
        for i, number in enumerate(selection):
            slide = deck.slides[number - 1]
            page = read_page(slide, number, deck.slide_width, deck.slide_height, stage)
            visual_inventory(page)
            before_page = before[i] if before else None
            render_references(page, stage, (deck.slide_width, deck.slide_height),
                              office_page=before_page, power_point_page=before_page if renderer == "PowerPoint" else None)
            entry = asdict(page)
            original = f"assets/p{number:02d}_original.png"
            if before_page:
                shutil.copyfile(before_page, stage / original)
            else:
                scene = redesign.original_scene(page, slide, deck.slide_width, deck.slide_height)
                chart_previews(scene, entry, stage)
                render.proof(scene, stage, stage / original)
            references = [asset.get("reference_file", asset["file"]) for asset in page.visual_assets
                          if asset["kind"] != "equation" or "reference_file" in asset]
            entry.update(original_preview=original, reference_images=[*references, *style],
                         concept_input=dict(page=number, canvas=canvas, title=page.title,
                                            text=page.text, notes=page.notes, visual_assets=page.visual_assets,
                                            equations=page.equations,
                                            reference_images=references + style, style_references=style))
            entries.append(entry)
        if digest(source) != fingerprint:
            raise ValueError("源稿在提取过程中发生变化，请重新运行 redesign-prep")
        manifest = dict(version=1, source=str(source), source_sha256=fingerprint, canvas=canvas,
                        source_preview=renderer, source_preview_attempts=failures, pages=entries)
        write_json(stage / "manifest.json", manifest)
    return dict(status="prepared", manifest=str(out / "manifest.json"), pages=selection)


def manifest_data(path):
    path = Path(path).resolve()
    manifest = read_json(path)
    if manifest.get("version") != 1:
        raise ValueError("manifest 版本不受支持，请重新运行 redesign-prep")
    return path.parent, manifest


def validate_plan(result, ids, images):
    tags = result.get("asset_tags")
    layout = result.get("layout_plan")
    placements = layout.get("placements") if isinstance(layout, dict) else None
    if not isinstance(tags, dict) or set(tags) != ids or not all(is_text(tag) for tag in tags.values()):
        raise ValueError("asset_tags 必须为每个素材 ID 提供一个文字标签")
    if not isinstance(placements, dict) or set(placements) != ids or not all(
        is_text(layout.get(key)) for key in ("reading_order", "hierarchy")
    ):
        raise ValueError("layout_plan 须提供阅读顺序、主次层级及每个素材的区域和占比")
    for asset, location in placements.items():
        if not isinstance(location, dict) or not is_text(location.get("region")):
            raise ValueError(f"{asset} 缺少摆放区域")
        numeric(location.get("share"), f"{asset} 占比", .01, 100)
    if not is_text(result.get("image_prompt")):
        raise ValueError("image_prompt 必须提供整页画面提示词")
    if "reference_images" in result and result["reference_images"] != images:
        raise ValueError("reference_images 必须按原顺序包含请求中的全部图片")


def concept_prompt(data, result, images):
    validate_plan(result, {asset["id"] for asset in data["visual_assets"]}, images)
    paragraphs = ["\n".join(p["text"] for p in block["paragraphs"]) for block in data["text"]]
    placements = result["layout_plan"]["placements"]
    evidence, attached = [], 0
    for item in data["visual_assets"]:
        asset = item["id"]
        has_preview = item["kind"] != "equation" or "reference_file" in item
        attached += has_preview
        label = f"附件 {attached}" if has_preview else "公式（由原件回填）"
        evidence.append(f"{label}，{asset}，{result['asset_tags'][asset]}，"
                        f"{placements[asset]['region']}，约占整页 {placements[asset]['share']}%")
    width, height = (data["canvas"][key] for key in ("width", "height"))
    prompt = "\n".join([
        result["image_prompt"].strip(),
        f"输出一张完整的横纵尺寸比例为 {width}:{height} 的幻灯片构图参考。"
        "按附件中的证据保留图表、表格及原图的清晰位置和比例，使用源数据与源文字。",
        "阅读顺序：" + result["layout_plan"]["reading_order"],
        "视觉主次：" + result["layout_plan"]["hierarchy"],
        *evidence,
        *([f"附件 {attached + 1} 至 {len(images)} 为风格样张。"] if len(images) > attached else []),
        "以下为本页原始上屏文案。", *paragraphs,
    ])
    return dict(asset_tags=result["asset_tags"], layout_plan=result["layout_plan"],
                image_prompt=prompt, reference_images=images)


def concept_step(manifest_path, number, reply=None, *, concept_image=None, copy_mode="exact"):
    root, manifest = manifest_data(manifest_path)
    entry = next((entry for entry in manifest["pages"] if entry["number"] == number), None)
    if entry is None:
        raise ValueError(f"manifest 中没有原稿第 {number} 页")
    project = dict(id=f"{manifest['source_sha256']}/{number}", usage=[])
    work = root / f"concept-p{number:02d}"
    work.mkdir(exist_ok=True)
    data = entry["concept_input"]
    images = [str((root / image).resolve()) for image in entry["reference_images"]]
    concept = work / "concept.png"
    with agent_backend.exchange(work, reply):
        prompt = None
        if concept_image is None:
            plan = agent_backend.request(project, "json", "concept_planner", PLAN, data, images)
            prompt = concept_prompt(data, plan, images)
            write_json(work / "concept_prompt.json", prompt)
            result = agent_backend.request(
                project, "image", "image",
                "将 input.prompt 原样与 images 的所有附件一并提交给生图工具，生成一张整页构图图。"
                "提交本机绝对路径 result.image_path。",
                dict(prompt=prompt["image_prompt"], canvas=manifest["canvas"]), images,
            )
            concept_image = Path(result["image_path"])
        validate_concept_image(concept_image, **manifest["canvas"])
        with Image.open(concept_image) as image:
            image.convert("RGB").save(concept)
        anchors = visual_anchors.extract_anchors(concept, **manifest["canvas"])
        write_json(work / "visual_anchors.json", anchors)
        instruction = COMPILER if copy_mode == "exact" else CONCISE + COMPILER.replace(
            "每个原始文本框逐字引用一次，包括标点、空白与断行。", "").replace("原始 text", "上屏 text")
        spec = agent_backend.request(project, "json", "concept_compiler", instruction,
                                     dict(data, visual_anchors=anchors, concept_prompt=prompt,
                                          copy_mode=copy_mode, concept_sha256=digest(concept)), [concept, *images])
        file = work / "replica_spec.json"
        write_json(file, dict(spec, number=number, concept_image=concept.name))
    return dict(status="ready", spec=str(file), concept_image=str(concept))


def is_text(value):
    return isinstance(value, str) and bool(value.strip())


def numeric(value, label, minimum, maximum):
    if (type(value) not in (int, float) or not minimum <= value <= maximum):
        raise ValueError(f"{label} 须在 {minimum:g} 至 {maximum:g} 之间")
    return value


def color(value, label):
    if not isinstance(value, str) or not HEX.fullmatch(value):
        raise ValueError(f"{label} 须为 6 位 HEX 色值")
    return value.upper()


def objects(spec, key):
    items = spec.get(key, [])
    if not isinstance(items, list) or any(not isinstance(item, dict) for item in items):
        raise ValueError(f"{key} 须为 JSON 对象列表")
    return items


def geometry(item, width, height):
    x, y, w, h = (numeric(item.get(key), key, 1 if key in ("w", "h") else 0,
                         width if key in ("x", "w") else height) for key in GEOMETRY)
    if x + w > width or y + h > height:
        raise ValueError("对象位置超出画布")
    return dict(zip(GEOMETRY, (x, y, w, h)))


def text_nodes(page, spec, width, height, copy_mode="exact"):
    remaining = list(page.text)
    nodes = []
    for item in objects(spec, "texts"):
        text = item.get("text")
        source_id = item.get("source_shape_id")
        match = next((i for i, block in enumerate(remaining)
                      if (source_id is None or block["shape_id"] == source_id)
                      and text == "\n".join(p["text"] for p in block["paragraphs"])), None)
        if not is_text(text) or (copy_mode == "exact" and match is None):
            raise ValueError(f"第 {page.number} 页复刻文本与原文不一致或重复：{str(text)[:60]}")
        block = remaining.pop(match) if match is not None else None
        bounds = geometry(item, width, height)
        size = round(numeric(item.get("size"), "size", 1, height))
        if copy_mode == "concise" and block is None and size < 24:
            raise ValueError("精炼文案字号须至少 24 画布像素（18 pt）")
        ink = color(item.get("color", redesign.NAVY), "color")
        align, valign = item.get("align", "left"), item.get("valign", "top")
        if align not in ("left", "center", "right") or valign not in ("top", "middle", "bottom"):
            raise ValueError("align 或 valign 无效")
        bold = item.get("bold", False)
        if type(bold) is not bool:
            raise ValueError("bold 须为布尔值")
        runs = objects(item, "runs") if "runs" in item else [dict(text=text)]
        lines = [[]]
        for run in runs:
            value, weight = run.get("text"), run.get("bold", bold)
            if not isinstance(value, str) or type(weight) is not bool:
                raise ValueError("runs 须提供 text 字符串及有效的 bold")
            minimum = 24 if copy_mode == "concise" and block is None else 1
            style = dict(bold=weight, size=round(numeric(run.get("size", size), "run.size", minimum, height)),
                         color=color(run.get("color", ink), "run.color"))
            for i, segment in enumerate(value.split("\n")):
                if i:
                    lines.append([])
                lines[-1].append(dict(style, text=segment))
        if "\n".join("".join(run["text"] for run in line) for line in lines) != text:
            raise ValueError(f"第 {page.number} 页 runs 拼接后与原文不一致")
        originals = block["paragraphs"] if block else [dict(text=line, level=0) for line in text.split("\n")]
        paragraphs = [dict(p, runs=lines[i], bold=bold) for i, p in enumerate(originals)]
        options = {key: color(item[key], key) for key in ("fill", "stroke") if key in item}
        maximums = dict(corner_radius=min(bounds["w"], bounds["h"]) / 2, stroke_width=20,
                        pad_x=(bounds["w"] - 1) / 2, pad_y=(bounds["h"] - 1) / 2)
        options.update({key: round(numeric(item[key], key, 0, limit))
                        for key, limit in maximums.items() if key in item})
        preview_runs = [dict(run, text=run["text"].replace("\v", "\n")) for line in lines
                        for run in [*line, dict(text="\n")]][:-1]
        nodes.append(redesign.text_box(text.replace("\v", "\n"), **bounds, size=size, color=ink,
                                       bold=bold, name=f"原文 {block['shape_id']}" if block else "上屏摘要", align=align,
                                       valign=valign, runs=preview_runs, replica_paragraphs=paragraphs, **options))
    if remaining and copy_mode == "exact":
        raise ValueError(f"第 {page.number} 页缺少原文文本框：{[b['shape_id'] for b in remaining]}")
    return nodes


def panel_nodes(spec, width, height):
    panels = []
    for i, item in enumerate(objects(spec, "panels"), 1):
        bounds = geometry(item, width, height)
        limit = min(bounds["w"], bounds["h"])
        shadow = item.get("shadow", False)
        if type(shadow) is not bool:
            raise ValueError("panel.shadow 须为布尔值")
        radius = numeric(item.get("corner_radius", min(16, limit / 2)), "panel.corner_radius", 0, limit / 2)
        panel = redesign.panel(f"card {i}", **bounds, fill=color(item.get("fill"), "panel.fill"),
                               stroke=color(item.get("stroke", "E2E8F0"), "panel.stroke"),
                               radius=radius, shadow=shadow)
        panel["stroke_width"] = numeric(item.get("stroke_width", 1), "panel.stroke_width", 0, min(20, limit / 2))
        if "accent_bar" in item:
            bar = item["accent_bar"]
            if not isinstance(bar, dict) or bar.get("side") not in ("left", "top"):
                raise ValueError("accent_bar.side 须为 left 或 top")
            panel["accent_bar"] = dict(side=bar["side"], color=color(bar.get("color"), "accent_bar.color"),
                                       width=numeric(bar.get("width"), "accent_bar.width", .5, limit / 4))
        panels.append(panel)
    return panels


def native_nodes(page, slide, spec, width, height, root, background):
    slots = objects(spec, "native_slots")
    assets = {asset["id"]: asset for asset in page.visual_assets}
    shapes = dict(redesign.source_shapes(slide))
    part = str(slide.part.partname)
    nodes = []
    for slot in slots:
        asset_id = slot.get("asset_id")
        asset = assets.pop(asset_id, None) if isinstance(asset_id, str) else None
        if asset is None or slot.get("kind") != asset["kind"]:
            raise ValueError(f"未知、重复或类型不符的 native_slots 素材：{asset_id}")
        bounds = geometry(slot, width, height)
        kind = asset["kind"]
        if kind in ("image", "logo"):
            image = page.images[asset["image_index"]]
            shape = shapes[image["part"], image["shape_id"]]
            reference = asset.get("reference_file", asset["file"])
            nodes.append(redesign.box("image", **bounds, file=root / reference,
                                      aspect_ratio=asset["aspect_ratio"], source_shape=shape,
                                      name=image["name"], replica_image=True))
        elif kind == "chart":
            chart = page.charts[asset["chart_index"]]
            nodes.append(redesign.box("native_chart", **bounds, source_shape=shapes[part, chart["shape_id"]],
                                      preview=root / asset["file"]))
        elif kind == "equation":
            equation = page.equations[asset["equation_index"]]
            preview = asset.get("reference_file")
            nodes.append(redesign.fit_object(redesign.box(
                "equation", **bounds, bounds=equation["bounds"], source_shape=shapes[part, equation["shape_id"]],
                preview=root / preview if preview else None,
            )))
        else:
            table = page.tables[asset["table_index"]]
            style = slot.get("style", {})
            if not isinstance(style, dict):
                raise ValueError(f"{asset_id}.style 须为对象")
            dark = sum(bytes.fromhex(background)) / 3 < 140
            defaults = dict(header_fill="1E293B" if dark else "EEF4FF", header_color="FFFFFF" if dark else "0F172A",
                            body_fill=background if dark else "FFFFFF", body_color="F8FAFC" if dark else "334155",
                            stripe_fill="1E293B" if dark else "F8FAFC",
                            rule_color="94A3B8" if dark else "0F172A")
            palette = {key: color(style.get(key, value), key) for key, value in defaults.items()}
            size = round(numeric(style.get("size", 18), "table.size", 1, height))
            nodes.append(redesign.box("table", **bounds, cells=table["cells"], merges=table["merges"],
                                      source_shape=shapes[part, table["shape_id"]], size=size,
                                      palette=palette, editorial=True))
    if assets:
        raise ValueError(f"第 {page.number} 页缺少原生槽位：{', '.join(assets)}")
    return nodes


def overlap(a, b):
    return all(max(a[k], b[k]) < min(a[k] + a[d], b[k] + b[d]) for k, d in (("x", "w"), ("y", "h")))


def validate_concept_image(path, width, height):
    if not path.is_file():
        raise ValueError(f"找不到构图参考图：{path}")
    with Image.open(path) as im:
        if abs((im.width / im.height) / (width / height) - 1) > .04:
            raise ValueError("构图参考图与原 PPT 的画幅不一致")
        im.verify()


def replicate_from_concept(source_page, concept_image_path, layout_spec, *,
                           slide, canvas, asset_root, output_root, copy_mode="exact"):
    width, height = canvas["width"], canvas["height"]
    validate_concept_image(concept_image_path, width, height)
    anchors = visual_anchors.extract_anchors(concept_image_path, width, height)
    background = color(layout_spec.get("background", anchors["background"]), "background")
    texts = text_nodes(source_page, layout_spec, width, height, copy_mode)
    panels = panel_nodes(layout_spec, width, height)
    native = native_nodes(source_page, slide, layout_spec, width, height, asset_root, background)
    crops, art = [], []
    for i, crop in enumerate(objects(layout_spec, "crops"), 1):
        bounds = geometry(crop, width, height)
        if crop.get("purpose") != "decoration" or any(overlap(bounds, node) for node in texts + native):
            raise ValueError("crops 只允许独立的纯装饰区域，不能覆盖原文或原生素材槽位")
        file = output_root / f"p{source_page.number:02d}_decoration_{i}.png"
        x, y = math.ceil(bounds["x"]), math.ceil(bounds["y"])
        safe_crop = dict(x=x, y=y, w=int(bounds["x"] + bounds["w"]) - x,
                         h=int(bounds["y"] + bounds["h"]) - y)
        if min(safe_crop["w"], safe_crop["h"]) < 2:
            raise ValueError("装饰裁剪区域至少需要 2×2 像素")
        render.crop_region(concept_image_path, safe_crop, file, width, height)
        name = f"{redesign.DECORATION}concept {i}"
        crops.append(redesign.box("image", **bounds, name=name, file=file, crop_to_fill=True))
        art.append(dict(name=name, sha256=digest(file)))
    rules = [redesign.box("rule", **geometry(rule, width, height), color=color(rule.get("color"), "rule.color"))
             for rule in objects(layout_spec, "rules")]
    scene = dict(width=width, height=height, bg=background, panels=panels, nodes=[*crops, *rules, *texts, *native],
                 notes=redesign.copy_notes(source_page, copy_mode), source_part=slide.part)
    return scene, anchors, art


def exact_text(page):
    return Counter(tuple((p["text"], p["level"]) for p in block["paragraphs"]) for block in page.text)


def apply(manifest_path, spec_path, out, *, copy_mode="exact"):
    if copy_mode not in redesign.COPY_MODES:
        raise ValueError("copy_mode 须为 exact 或 concise")
    root, manifest = manifest_data(manifest_path)
    source = Path(manifest["source"])
    if not source.is_file() or digest(source) != manifest["source_sha256"]:
        raise ValueError("源 PPTX 已移动或变更，请重新运行 redesign-prep")
    items = []
    for path in spec_path if isinstance(spec_path, (list, tuple)) else [spec_path]:
        path = Path(path).resolve()
        spec = read_json(path)
        items.extend((item, path.parent) for item in (objects(spec, "pages") if "pages" in spec else [spec]))
    entries = {entry["number"]: entry for entry in manifest["pages"]}
    selection = [item.get("number") for item, _ in items]
    if (not selection or any(type(number) is not int or number not in entries for number in selection)
            or len(set(selection)) != len(selection)):
        raise ValueError("spec 须包含唯一且在 manifest 中的原稿页码 number")
    deck = source_deck(source)
    scenes, before, concepts, anchors, decorative_images = [], [], [], {}, {}
    pptx_name, comparison_name = "redesigned.pptx", "comparison_3col.png"
    with output_directory(out) as stage, tempfile.TemporaryDirectory(prefix="concept-preview-") as temp:
        temp = Path(temp)
        (stage / "assets").mkdir()
        originals = []
        for item, directory in items:
            number = item["number"]
            if not is_text(item.get("concept_image")):
                raise ValueError(f"第 {number} 页缺少 concept_image")
            concept = directory / item["concept_image"]
            entry = entries[number]
            slide = deck.slides[number - 1]
            page = read_page(slide, number, deck.slide_width, deck.slide_height)
            visual_inventory(page)
            references = {a["id"]: a["reference_file"] for a in entry["visual_assets"] if "reference_file" in a}
            for asset in page.visual_assets:
                if asset["id"] in references:
                    asset["reference_file"] = references[asset["id"]]
            scene, anchors[number], art = replicate_from_concept(
                page, concept, item, slide=slide, canvas=manifest["canvas"], asset_root=root,
                output_root=stage / "assets", copy_mode=copy_mode,
            )
            scenes.append(scene)
            originals.append(page)
            concepts.append(concept)
            before.append(root / entry["original_preview"])
            if art:
                decorative_images[number] = art
        render.decks(scenes, stage, stage, editable_name=pptx_name)
        report = redesign.verify_redesign(source, stage / pptx_name, selection, decorative_images=decorative_images,
                                          copy_mode=copy_mode)
        exported = source_deck(stage / pptx_name)
        for check, original, scene, slide in zip(report["pages"], originals, scenes, exported.slides, strict=True):
            actual = read_page(slide, original.number, exported.slide_width, exported.slide_height, inherited=False)
            if copy_mode == "exact":
                check["checks"]["exact_text"] = exact_text(original) == exact_text(actual)
            else:
                expected = Counter(tuple((p["text"], p["level"]) for p in node["replica_paragraphs"])
                                   for node in scene["nodes"] if "replica_paragraphs" in node)
                check["checks"]["on_screen_copy"] = expected == exact_text(actual)
            check["passed"] = all(check["checks"].values())
        report["passed"] = all(check["passed"] for check in report["pages"])
        if not report["passed"]:
            failed = {p["source_page"]: [k for k, ok in p["checks"].items() if not ok]
                      for p in report["pages"] if not p["passed"]}
            raise ValueError(f"保真校验未通过：{failed}")
        after, renderer, errors = redesign.office_images(stage / pptx_name, list(range(1, len(scenes) + 1)), temp / "after")
        if after is None:
            renderer = "Pillow 原生场景预览（近似）"
            after = [temp / f"replica-{i}.png" for i in selection]
            for scene, path in zip(scenes, after, strict=True):
                render.proof(scene, stage, path)
        redesign.comparison(before, after, selection,
                            ("原页", "AI 生图构图参考", "1:1 复刻 · 原生可编辑成品"),
                            stage / comparison_name, modern=True, concepts=concepts)
        report.update(output=pptx_name, comparison=comparison_name, decorative_images=decorative_images,
                      copy_mode=copy_mode,
                      preview=dict(before=manifest["source_preview"], after=renderer, after_attempts=errors))
        write_json(stage / "visual_anchors.json", anchors)
        write_json(stage / "fidelity_report.json", report)
    return report
