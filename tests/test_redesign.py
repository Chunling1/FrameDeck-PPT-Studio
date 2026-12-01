import hashlib
import io
import json
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from PIL import Image, ImageDraw, ImageChops
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

import agent_backend
import redesign
import render
import studio
from pptx_ingest import ingest_pptx, page_numbers


PAGES = [1, 2, 4, 5, 6, 8, 9, 12, 13, 15]


def replica_fixture(entry, concept):
    number = entry["number"]
    texts = []
    for i, source in enumerate(entry["text"]):
        text = "\n".join(p["text"] for p in source["paragraphs"])
        node = dict(text=text, source_shape_id=source["shape_id"], x=48,
                    y=(30, 139, 350)[i], w=690 if i == 0 else 435, h=52 if i == 0 else 180,
                    size=26 if i == 0 else 18, color="19364A", bold=i == 0)
        if i == 0:
            node.update(fill="E0EFF8", stroke="ABC5D7", corner_radius=8, pad_x=12,
                        pad_y=3, valign="middle", runs=[dict(text=text[:2], bold=False, color="40758F"),
                                                      dict(text=text[2:], size=24)])
        texts.append(node)
    slots = []
    for asset in entry["visual_assets"]:
        kind = asset["kind"]
        x, y, w, h = (1010, 30, 207, 60) if kind == "logo" else (510, 142, 700, 435)
        slots.append(dict(asset_id=asset["id"], kind=kind, x=x, y=y, w=w, h=h))
    return dict(number=number, concept_image=str(concept), background="F5FAFC", texts=texts,
                rules=[dict(x=48, y=100, w=1160, h=2, color="40758F")], native_slots=slots,
                crops=[dict(purpose="decoration", x=55, y=620, w=80, h=70)])


def image_bytes(size, color, label, *, logo=False):
    image = Image.new("RGB", size, color)
    draw = ImageDraw.Draw(image)
    w, h = size
    if logo:
        draw.ellipse((12, 8, 60, 56), fill="#276B60")
        draw.text((72, 17), label, fill="#193734", font=render.font(24, True))
    else:
        draw.rectangle((8, 8, w - 9, h - 9), fill="#FFFFFF")
        draw.line((w * .12, h * .72, w * .12, h * .20), fill="#45625B", width=2)
        draw.line((w * .12, h * .72, w * .90, h * .72), fill="#45625B", width=2)
        for row in range(3):
            y = h * (.28 + row * .15)
            draw.line((w * .12, y, w * .90, y), fill="#DCE5E1")
        values = [((0.61, 0.40), (.48, .53), (.36, .46), (.43, .28), (.29, .31),
                   (.35, .22), (.23, .30), (.28, .19)),
                  ((.67, .56), (.55, .49), (.60, .36), (.47, .40), (.39, .31),
                   (.33, .37), (.40, .24), (.31, .27))]
        for series, ink in zip(values, ("#24796C", "#BA694A")):
            idx = 0 if "1" in label or "3" in label else 1
            points = [(w * (.12 + .78 * j / (len(series) - 1)), h * pair[idx])
                      for j, pair in enumerate(series)]
            draw.line(points, fill=ink, width=4)
            for x, y in points:
                draw.ellipse((x - 4, y - 4, x + 4, y + 4), fill=ink)
        draw.text((w / 2, h * .84), label, fill="#193734", font=render.font(20), anchor="mm")
    stream = io.BytesIO()
    image.save(stream, "PNG")
    return stream.getvalue()


def make_source(path):
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.3333), Inches(7.5)
    blank = deck.slide_layouts[6]
    logo = image_bytes((228, 64), "#FFFFFF", "示例研究组", logo=True)

    def add_text(slide, lines, x, y, w, h, size, color=None):
        shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        frame = shape.text_frame
        for i, line in enumerate(lines):
            p = frame.add_paragraph() if i else frame.paragraphs[0]
            r = p.add_run()
            r.text = line
            r.font.name = "STUDIO Unavailable Source Font"
            r.font.size = Pt(size)
            r.font.bold = i == 0 and color is not None
            if color is not None:
                from pptx.dml.color import RGBColor
                r.font.color.rgb = RGBColor.from_string(color)
            if i and len(lines) > 3:
                p.level = 1
        return shape

    def add_table(slide, header, rows, width):
        table = slide.shapes.add_table(len(rows) + 1, len(header), Inches(.63), Inches(2.15),
                                       Inches(width), Inches(3.2)).table
        for i, row in enumerate([header, *rows]):
            for j, text in enumerate(row):
                table.cell(i, j).text = text
        return table

    def add_chart(slide, n):
        data = CategoryChartData()
        data.categories = ["0", "15", "30", "45", "60", "75"]
        data.add_series("工况 A", (1.2, 2.8, 3.6, None, 4.5, 4.6))
        data.add_series("工况 B", (1.1, 2.4, 3.0, 3.6, 4.0, 4.1))
        chart = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(6.1 if n == 13 else 5.6), Inches(2.03),
                                       Inches(6.25 if n == 13 else 6.7), Inches(3.65), data).chart
        chart.has_legend = True
        chart.chart_title.text_frame.text = f"测次 {n} · COP 随时间变化"

    title = {1: "高海拔低温工况热泵试验", 2: "汇报内容", 4: "第一部分  试验设计",
             5: "测点与采样设置", 6: "阶段考核指标", 8: "原生曲线与对照工况",
             9: "第二部分  四工况对比", 12: "测次复核与记录", 13: "图表与敏感参数",
             15: "阶段结论与后续工作"}
    for n in range(1, 16):
        slide = deck.slides.add_slide(blank)
        if n == 1:
            picture = slide.shapes.add_picture(io.BytesIO(logo), Inches(10.65), Inches(.23), width=Inches(1.95))
            blip = picture._element.blipFill.blip
            rid = blip.get(qn("r:embed"))
            rel = slide.part.rels[rid]
            blip.set(qn("r:embed"), blank.part.relate_to(rel.target_part, rel.reltype))
            blank.shapes._spTree.insert_element_before(picture._element, "p:extLst")
            picture._element.nvPicPr.cNvPr.id = 92
            slide.part.drop_rel(rid)
        add_text(slide, [title.get(n, f"试验记录 {n}")], .60, .32, 9.5, .70, 30, "244A74")
        slide.notes_slide.notes_text_frame.text = f"合成验收测试稿。第 {n} 页。数值仅用于校验。"
        if n == 1:
            add_text(slide, ["多工况实验方法与阶段结果", "示例研究组  /  合成数据", "2026 年 11 月"],
                     1.1, 2.2, 8.9, 3, 25)
            continue
        if n == 2:
            add_text(slide, ["试验设计", "阶段考核指标", "对照工况与曲线", "阶段结论与后续工作"],
                     1.2, 1.3, 9.4, 4.3, 30)
            continue
        if n == 4:
            add_text(slide, ["试验工况、测点与采样设置"], 1.0, 2.6, 11, 1.2, 32)
            continue
        if n in (6, 12, 13):
            rows = [("COP（无量纲）", "≥ 3.00", "3.21"),
                    ("环境温度（°C）", "−12.5 ± 0.5", "−12.3"),
                    ("有效测次", "12", "12"),
                    ("备注", "  口径：稳态时段  ", "12 月复核\n保留原值")]
            tbl = add_table(slide, ("指标", "目标", "复核结果"), rows, 5.25 if n in (12, 13) else 11.8)
            if n == 12:
                tbl.cell(0, 0).merge(tbl.cell(0, 1))
                tbl.cell(0, 0).text = "复核项目\n与记录口径"
        if n in (8, 13):
            add_chart(slide, n)
        if n in (5, 9, 12):
            group = slide.shapes.add_group_shape()
            nested = group.shapes.add_group_shape()
            count = {5: 1, 9: 4, 12: 2}[n]
            for j in range(count):
                raw = image_bytes((440, 260 + 55 * (j % 2)), "#DCE7E3", f"合成曲线 {j + 1}")
                left = 6.1 + j * 3.18 if n == 12 else 5.5 + (j % 2) * 3.5
                top = 2.5 if n == 12 else 2.0 + j // 2 * 2.1
                pic = nested.shapes.add_picture(io.BytesIO(raw), Inches(left), Inches(top), width=Inches(3.0 if n == 12 else 3.2))
                if j == 0:
                    pic.crop_right = .12
        conditions = ["试验工况", "室外温度 −12.5 °C，采样间隔 15 s。", "保留 12 组记录及原始精度。"]
        if n == 5:
            conditions += ["温度测点分设于回风、出风与室外环境。", "稳态窗口 30 min。",
                           "低于 −15.0 °C 的工况单独归档。"]
            add_text(slide, ["图 1　送回风温差与采样记录"], 5.48, 3.99, 4.17, .37, 14)
        add_text(slide, conditions, .75, 1.10, 4.7 if n in (5, 8, 9) else 11.1,
                 2.3 if n == 5 else .91, 15, "244A74")
        if n == 15:
            add_text(slide, ["下一轮工作", "补测 −15.0 °C 与 −20.0 °C 两组边界工况。",
                             "按统一采样间隔对齐 12 组记录。"], .75, 2.7, 11, 2.2, 20)
            add_text(slide, ["结论：本测试稿数值用于软件验收。"], .75, 5.85, 11, .70, 20)
    deck.save(str(path))


class RedesignTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = tempfile.TemporaryDirectory()
        cls.root = Path(cls.temp.name)
        cls.source = cls.root / "source.pptx"
        make_source(cls.source)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def cli(self, *arguments):
        stdout = io.StringIO()
        with patch.object(sys, "argv", ["studio.py", *map(str, arguments)]), redirect_stdout(stdout):
            try:
                studio.main()
            except agent_backend.Pending as pending:
                return pending.request
        return json.loads(stdout.getvalue())

    def test_redesign_filters_master_chrome_and_keeps_eyebrow_in_header(self):
        source = self.root / "master-chrome.pptx"
        deck = Presentation()
        deck.slide_width, deck.slide_height = Inches(13.33), Inches(7.5)
        deck.slides.add_slide(deck.slide_layouts[6])
        slide = deck.slides.add_slide(deck.slide_layouts[5])
        eyebrow = "任务1 极端气象条件对建筑运行环境的影响"
        placeholder = slide.shapes.title
        placeholder.text = eyebrow
        placeholder.left, placeholder.top, placeholder.width = Inches(5.92), Inches(.22), Inches(7.1)
        title = "1.1 构建了高海拔地区空气源热泵制热能力修正模型"
        main = slide.shapes.add_textbox(Inches(.3), Inches(1), Inches(10), Inches(.6))
        run = main.text_frame.paragraphs[0].add_run()
        run.text, run.font.size = title, Pt(28)
        master = slide.slide_layout.slide_master
        for size, name, x, y, width in [((820, 20), "top rule", 0, .6, 13.3),
                                         ((20, 160), "side rule", 0, 4, .09),
                                         ((685, 100), "wide logo", .15, .2, 3.7)]:
            pic = slide.shapes.add_picture(io.BytesIO(image_bytes(size, "#FFFFFF", name)),
                                           Inches(x), Inches(y), width=Inches(width))
            pic.name = name
            blip = pic._element.blipFill.blip
            rid = blip.get(qn("r:embed"))
            rel = slide.part.rels[rid]
            blip.set(qn("r:embed"), master.part.relate_to(rel.target_part, rel.reltype))
            pic._element.nvPicPr.cNvPr.id = 90 + len(master.shapes)
            master.shapes._spTree.insert_element_before(pic._element, "p:extLst")
            slide.part.drop_rel(rid)
        slide.shapes.add_picture(io.BytesIO(image_bytes((820, 20), "#EEF4FF", "measurement")),
                                 Inches(2), Inches(4), width=Inches(6))
        deck.save(str(source))

        page, = ingest_pptx(source, self.root, [2])
        self.assertEqual(page.title, title)
        self.assertEqual(next(b["role"] for b in page.text if b["shape_id"] == placeholder.shape_id),
                         "section_eyebrow")
        self.assertEqual({a["name"]: a["role"] for a in page.images if a["inherited"]},
                         {"top rule": "chrome", "side rule": "chrome", "wide logo": "logo"})
        self.assertEqual([a["kind"] for a in page.visual_assets], ["image", "logo"])
        scene = redesign.academic_scene(page, slide, "学术汇报", theme="modern-tech")
        render.decks([scene], self.root, self.root, editable_name="master-chrome-export.pptx")
        result = self.root / "master-chrome-export.pptx"
        report = redesign.verify_redesign(source, result, [2])
        self.assertTrue(report["passed"], report)
        self.assertEqual(report["pages"][0]["counts"]["images"], [2, 2])
        exported, = Presentation(str(result)).slides
        header = next(s for s in exported.shapes if s.name == "section_eyebrow")
        self.assertEqual(header.text, eyebrow)
        logo = next(s for s in exported.shapes if s.name == "wide logo")
        self.assertLess(logo.top + logo.height, Inches(.75))

    def test_concept_cli_preserves_sources_from_prep_through_native_export(self):
        prep_dir, out = self.root / "concept-prep", self.root / "concept-result"
        style, concept, spec_path = (self.root / name for name in ("style.png", "concept.png", "spec.json"))
        paper = Image.new("RGB", (1280, 720), "#F5FAFC")
        draw = ImageDraw.Draw(paper)
        draw.rectangle((55, 620, 134, 689), fill="#9BBFCB")
        draw.rectangle((48, 100, 1208, 101), fill="#40758F")
        paper.save(concept)
        paper.thumbnail((320, 180))
        paper.save(style)
        with patch.object(redesign, "office_images", return_value=(None, "Pillow 测试", [])):
            prep = self.cli("redesign-prep", self.source, "--pages", "5,8,12", "--style-reference", style,
                            "--out", prep_dir)
            manifest_path = Path(prep["manifest"])
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
            image_page, chart_page, table_page = manifest["pages"]
            self.assertEqual([entry["number"] for entry in manifest["pages"]], [5, 8, 12])
            self.assertIn("送回风温差", image_page["visual_assets"][0]["tag"])
            for entry, kind in ((chart_page, "chart"), (table_page, "table")):
                asset = next(a for a in entry["visual_assets"] if a["kind"] == kind)
                self.assertTrue(asset["tag"] and asset["summary"])
                self.assertGreater(asset["aspect_ratio"], 0)
                self.assertIn(asset["file"], entry["reference_images"])
                self.assertEqual(asset["renderer"], "Pillow")
                with Image.open(prep_dir / asset["file"]) as image:
                    self.assertEqual(image.format, "PNG")
                    self.assertGreaterEqual(min(image.size), 400)
                    self.assertIsNotNone(ImageChops.difference(image, Image.new("RGB", image.size, "white")).getbbox())
            self.assertEqual(chart_page["visual_assets"][-1]["series_names"], ["工况 A", "工况 B"])
            workbook = chart_page["charts"][0]["workbook"]
            self.assertEqual(hashlib.sha256((prep_dir / workbook["file"]).read_bytes()).hexdigest(),
                             workbook["sha256"])

            args = ("redesign-concept", manifest_path, "--page", 8)
            pending = self.cli(*args)
            self.assertEqual((pending["status"], pending["role"]), ("awaiting_agent", "concept_planner"))
            self.assertEqual(pending["images"], [str(prep_dir / ref) for ref in chart_page["reference_images"]])
            self.assertEqual(pending["input"]["text"], chart_page["text"])
            ids = [a["id"] for a in pending["input"]["visual_assets"]]
            reply = self.root / "reply.json"

            def submit(request, result):
                reply.write_text(json.dumps(dict(request_id=request["request_id"], result=result)), encoding="utf-8")
                return self.cli(*args, "--agent-reply", reply)

            drawing = submit(pending, dict(asset_tags={a: f"已核实 {a}" for a in ids},
                                           layout_plan=dict(reading_order="标题到主证据", hierarchy="曲线为主",
                                                            placements={a: dict(region="右侧", share=20) for a in ids}),
                                           image_prompt="浅蓝底，右侧布置原生曲线区域。"))
            self.assertEqual(drawing["kind"], "image")
            self.assertEqual(drawing["images"], pending["images"])
            self.assertIn("室外温度 −12.5 °C", drawing["input"]["prompt"])
            self.assertNotIn(chart_page["notes"], drawing["input"]["prompt"])
            plan = json.loads((prep_dir / "concept-p08" / "concept_prompt.json").read_text(encoding="utf-8"))
            self.assertEqual(plan["reference_images"], drawing["images"])
            compiler = submit(drawing, {"image_path": str(concept)})
            self.assertEqual(compiler["role"], "concept_compiler")
            self.assertEqual(compiler["input"]["visual_anchors"]["background"], "F5FAFC")
            ready = submit(compiler, replica_fixture(chart_page, concept))
            self.assertEqual(ready["status"], "ready")
            self.assertTrue(Path(ready["spec"]).is_file())

            # P12 has two original images and a merged table. Give each an independent slot.
            specs = [replica_fixture(entry, concept) for entry in manifest["pages"]]
            for i, slot in enumerate(specs[2]["native_slots"]):
                if slot["kind"] == "image":
                    slot.update(x=510 + i * 245, y=142, w=220, h=130)
                if slot["kind"] == "table":
                    slot.update(x=510, y=294, w=700, h=280, style=dict(header_fill="CCDDEE"))
            spec_path.write_text(json.dumps(dict(pages=specs)), encoding="utf-8")
            report = self.cli("redesign-apply", manifest_path, "--spec", spec_path, "--out", out)
            self.assertTrue(report["passed"])
            self.assertTrue(all(p["checks"]["exact_text"] for p in report["pages"]))
            with Image.open(out / report["comparison"]) as comparison:
                self.assertEqual(comparison.size, (2724, 1731))
            self.assertTrue(redesign.verify_redesign(self.source, out / report["output"], [5, 8, 12],
                                                    decorative_images=report["decorative_images"])["passed"])
            slides = Presentation(str(out / report["output"])).slides
            title = next(s for s in slides[0].shapes if s.name.startswith("原文 "))
            self.assertEqual(str(title.fill.fore_color.rgb), "E0EFF8")
            self.assertEqual(str(title.text_frame.paragraphs[0].runs[0].font.color.rgb), "40758F")
            self.assertFalse(title.text_frame.paragraphs[0].runs[0].font.bold)
            chart = next(s for s in slides[1].shapes if s.has_chart)
            self.assertEqual((chart.left, chart.top, chart.width, chart.height),
                             tuple(Inches(v / 96) for v in (510, 142, 700, 435)))
            self.assertEqual(chart.chart.part.chart_workbook.xlsx_part.blob, (prep_dir / workbook["file"]).read_bytes())
            table = next(s for s in slides[2].shapes if s.has_table)
            self.assertTrue(table.table.cell(0, 0).is_merge_origin)
            self.assertEqual(table.table.cell(0, 0).text, "复核项目\n与记录口径")
            self.assertEqual(str(table.table.cell(0, 0).fill.fore_color.rgb), "CCDDEE")
            self.assertAlmostEqual(table.height / Inches(1 / 96), 280, places=2)
            pictures = {hashlib.sha256(s.image.blob).hexdigest(): s for s in slides[0].shapes
                        if s.shape_type.name == "PICTURE"}
            for asset in image_page["images"]:
                picture = pictures[asset["sha256"]]
                self.assertAlmostEqual(picture.width / picture.height, asset["aspect_ratio"], places=4)

            for field, change, message in (
                ("texts", lambda items: items[0].update(text="篡改"), "与原文不一致"),
                ("texts", lambda items: items[0]["runs"][0].update(text="修改"), "runs 拼接"),
                ("native_slots", lambda items: items.pop(), "缺少原生槽位"),
                ("crops", lambda items: items[0].update(x=530, y=150), "纯装饰区域"),
            ):
                bad = replica_fixture(chart_page, concept)
                change(bad[field])
                spec_path.write_text(json.dumps(bad), encoding="utf-8")
                failure = self.root / "rejected-concept"
                with self.assertRaisesRegex(ValueError, message):
                    self.cli("redesign-apply", manifest_path, "--spec", spec_path, "--out", failure)
                self.assertFalse(failure.exists())

    def test_ingest_selection_nested_assets_and_chart_cache(self):
        pages = ingest_pptx(self.source, self.root, "9,8,6")
        self.assertEqual([page.number for page in pages], [9, 8, 6])
        self.assertEqual(pages[0].title, "第二部分  四工况对比")
        self.assertEqual([a["role"] for a in pages[0].images].count("figure"), 4)
        self.assertTrue(any(a["inherited"] for a in pages[0].images))
        for asset in pages[0].images:
            self.assertEqual(asset["policy"], "exact")
            self.assertEqual(hashlib.sha256((self.root / asset["file"]).read_bytes()).hexdigest(), asset["sha256"])
        series = pages[1].charts[0]["plots"][0]["series"]
        self.assertEqual(series[0]["val"]["values"], ["1.2", "2.8", "3.6", "4.5", "4.6"])
        self.assertEqual([p["index"] for p in series[0]["val"]["points"]], ["0", "1", "2", "4", "5"])
        self.assertEqual(pages[2].tables[0]["cells"][4][1], "  口径：稳态时段  ")
        for bad in ("2,2", "0", "1,", "16", "foo"):
            with self.assertRaises(ValueError):
                page_numbers(bad, 15)

    def test_native_table_round_trip_and_fitted_preview(self):
        rows = [["合并表头", "", "指标"], ["保留  2.20\n第二行", "−12.5", "12.34567"],
                ["连续曲线", "记录完整", "44.0%"]]
        node = redesign.box("table", 55, 100, 420, 143, cells=rows, merges=[(0, 0, 1, 2)])
        scene = dict(bg="F8F8F4", nodes=[node])
        render.proof(scene, self.root, self.root / "table.png")
        render.decks([scene], self.root, self.root, editable_name="table.pptx")
        table = Presentation(str(self.root / "table.pptx")).slides[0].shapes[0].table
        self.assertTrue(table.cell(0, 0).is_merge_origin)
        self.assertEqual([[c.text for c in row.cells] for row in table.rows], rows)
        self.assertEqual(table.cell(0, 0).text_frame.paragraphs[0].runs[0].font.name, render.FONTNAME)
        self.assertLessEqual(sum(r.height for r in table.rows), Inches(143 / 96))
        with Image.open(self.root / "table.png") as image:
            self.assertEqual(image.getpixel((60, 104)), (24, 60, 57))

    def test_image_grid_preserves_all_aspect_ratios(self):
        images = [dict(type="image", aspect_ratio=r) for r in (.57, 1.2, 2, 10)]
        for count in range(1, 5):
            nodes = redesign.grid(images[:count], 52, 120, 800, 500)
            self.assertEqual(len(nodes), count)
            bounds = []
            for n in nodes:
                a, b, w, h = render.placement(n, None)
                self.assertAlmostEqual(w / h, n["aspect_ratio"], delta=.15)
                self.assertGreaterEqual(a, n["x"] - 1)
                self.assertGreaterEqual(b, n["y"] - 1)
                self.assertLessEqual(a + w, n["x"] + n["w"] + 1)
                self.assertLessEqual(b + h, n["y"] + n["h"] + 1)
                bounds.append((a, b, a + w, b + h))
            for i, a in enumerate(bounds):
                for b in bounds[:i]:
                    self.assertTrue(a[2] <= b[0] or b[2] <= a[0] or a[3] <= b[1] or b[3] <= a[1])

    def test_v2_cover_agenda_and_chapter_have_distinct_native_layouts(self):
        deck = Presentation(str(self.source))
        pages = ingest_pptx(self.source, self.root, [1, 2, 4])
        scenes = [redesign.academic_scene(page, deck.slides[page.number - 1], "学术汇报")
                  for page in pages]
        render.decks(scenes, self.root, self.root, editable_name="layouts.pptx")
        result = self.root / "layouts.pptx"
        cover, agenda, chapter = Presentation(str(result)).slides

        def named(slide, label):
            return [shape for shape in slide.shapes if shape.name == redesign.DECORATION + label]

        split, = named(cover, "cover split")
        self.assertEqual(str(split.fill.fore_color.rgb), "14362D")
        self.assertAlmostEqual(split.width / Inches(1280 / 96), .64, places=2)
        self.assertGreaterEqual(sum(shape.auto_shape_type.name == "OVAL"
                                    for shape in cover.shapes if shape.shape_type.name == "AUTO_SHAPE"), 6)
        self.assertEqual(len(named(agenda, "agenda card")), 4)
        self.assertEqual([shape.text for shape in named(agenda, "agenda number")], ["01", "02", "03", "04"])
        self.assertEqual(str(chapter.background.fill.fore_color.rgb), "14362D")
        self.assertEqual(named(chapter, "chapter number")[0].text, "01")
        self.assertTrue(redesign.verify_redesign(self.source, result, [1, 2, 4])["passed"])

    def test_v2_kpis_do_not_change_source_counts_and_table_highlights_are_native(self):
        selected = [5, 6, 8, 9, 15]
        deck = Presentation(str(self.source))
        pages = ingest_pptx(self.source, self.root, selected)
        scenes = [redesign.academic_scene(page, deck.slides[page.number - 1], "试验设计")
                  for page in pages]
        render.decks(scenes, self.root, self.root, editable_name="research.pptx")
        result = self.root / "research.pptx"
        slides = Presentation(str(result)).slides
        prefix = redesign.DECORATION
        values = [s.text for s in slides[0].shapes if s.name == prefix + "KPI value"]
        self.assertEqual(values, ["−12.5 °C", "15 s", "12 组", "30 min"])
        self.assertEqual(sum(s.name == prefix + "evidence frame" for s in slides[3].shapes), 4)
        self.assertEqual(sum(s.name == prefix + "work number" for s in slides[4].shapes), 2)
        chart = next(s for s in slides[2].shapes if s.has_chart)
        self.assertGreater(chart.width, Inches(11))
        table = next(s.table for s in slides[1].shapes if s.has_table)
        self.assertEqual(str(table.cell(0, 0).fill.fore_color.rgb), "14362D")
        for column in (1, 2):
            run = table.cell(1, column).text_frame.paragraphs[0].runs[0]
            self.assertTrue(run.font.bold)
            self.assertEqual(str(run.font.color.rgb), "C84B31")
        self.assertEqual(table.cell(1, 1)._tc.xpath("./a:tcPr/a:lnL/a:noFill")[0].tag, qn("a:noFill"))
        self.assertTrue(redesign.verify_redesign(self.source, result, selected)["passed"])

    def test_redesign_checks_native_objects_and_detects_changed_table(self):
        out = self.root / "redesign"
        with patch.object(redesign, "office_images", return_value=(None, "解析还原", [])):
            report = redesign.run(self.source, out, "13,12,9")
        self.assertTrue(report["passed"])
        self.assertEqual(report["theme"], "modern-tech")
        self.assertEqual([p["source_page"] for p in report["pages"]], [13, 12, 9])
        self.assertTrue((out / "before_after_3p_modern.png").exists())
        result = out / "redesigned_3p_modern.pptx"
        output = Presentation(str(result))
        heading = next(s.text for s in output.slides[2].shapes if s.name == redesign.DECORATION + "heading")
        self.assertEqual(heading, "第二部分")
        slide = output.slides[0]
        chart = next(s.chart for s in slide.shapes if s.has_chart)
        self.assertEqual(chart.chart_title.text_frame.text, "测次 13 · COP 随时间变化")
        self.assertEqual(list(chart.series[0].values), [1.2, 2.8, 3.6, None, 4.5, 4.6])
        self.assertIsNotNone(chart.part.chart_workbook.xlsx_part)
        picture = next(s for s in output.slides[2].shapes if s.shape_type.name == "PICTURE" and s.width > Inches(2))
        self.assertEqual((picture.crop_left, picture.crop_right, picture.crop_top, picture.crop_bottom), (0, 0, 0, 0))
        w, h = picture.image.size
        self.assertAlmostEqual(picture.width / picture.height, w / h, places=5)
        next(s.table for s in slide.shapes if s.has_table).cell(2, 1).text = "−12.6"
        output.save(str(result))
        fail = redesign.verify_redesign(self.source, result, [13, 12, 9])
        self.assertFalse(fail["passed"])
        self.assertFalse(fail["pages"][0]["checks"]["tables"])
        self.assertFalse(fail["pages"][0]["checks"]["numbers"])

    def test_modern_native_layout_without_art(self):
        selection = [1, 2, 4, 5, 6, 15]
        out = self.root / "modern-geometry"
        with patch.object(redesign, "office_images", return_value=(None, "", [])):
            report = redesign.run(self.source, out, selection)
        result = out / report["output"]
        self.assertTrue(redesign.verify_redesign(self.source, result, selection)["passed"])
        cover, agenda, chapter, evidence, table_page, conclusion = Presentation(str(result)).slides
        self.assertEqual(str(cover.background.fill.fore_color.rgb), "FFFFFF")
        self.assertEqual(str(chapter.background.fill.fore_color.rgb), "0F172A")
        for slide in (cover, chapter):
            self.assertEqual(sum(s.shape_type.name == "PICTURE" for s in slide.shapes), 1)
            self.assertTrue(any(s.shape_type.name == "AUTO_SHAPE" and s.auto_shape_type.name == "OVAL"
                                for s in slide.shapes))
        self.assertEqual([s.text for s in agenda.shapes if s.name == redesign.DECORATION + "agenda number"],
                         ["01", "02", "03", "04"])
        self.assertFalse(any(s.name == redesign.DECORATION + "KPI card" for s in evidence.shapes))
        self.assertEqual(sum(s.name == redesign.DECORATION + "KPI value" for s in evidence.shapes), 4)
        table = next(s.table for s in table_page.shapes if s.has_table)
        self.assertEqual(str(table.cell(0, 0).fill.fore_color.rgb), "EEF4FF")
        self.assertEqual(str(table.cell(1, 2).text_frame.paragraphs[0].runs[0].font.color.rgb), "1D5BFF")
        self.assertEqual(table.cell(0, 0)._tc.xpath("./a:tcPr/a:lnT")[0].get("w"), "19050")
        self.assertEqual(next(str(s.fill.fore_color.rgb) for s in conclusion.shapes
                              if s.name == redesign.DECORATION + "conclusion banner"), "0F172A")

    def test_art_is_native_and_cannot_mask_missing_originals(self):
        cover_art, divider_art = self.root / "cover.png", self.root / "divider.jpg"
        Image.new("RGB", (240, 240), "#EEF4FF").save(cover_art)
        Image.new("RGB", (240, 160), "#0F172A").save(divider_art)
        out = self.root / "modern-art"
        selection = [4, 1, 2]
        with patch.object(redesign, "office_images", return_value=(None, "", [])):
            report = redesign.run(self.source, out, selection, cover_art=cover_art, divider_art=divider_art)
        self.assertTrue(report["passed"])
        self.assertEqual([entry["counts"]["decorative_art"] for entry in report["pages"]], [1, 1, 0])
        result = out / report["output"]
        pptx = Presentation(str(result))
        divider = pptx.slides[0].shapes[0]
        self.assertEqual(divider.name, redesign.DECORATION + "divider art")
        self.assertAlmostEqual(divider.width / divider.height, 16 / 9, places=4)
        self.assertGreater(divider.crop_top, 0)
        cover = pptx.slides[1]
        logo = next(s for s in cover.shapes if s.shape_type.name == "PICTURE"
                    and s.name != redesign.DECORATION + "cover art")
        logo.name = redesign.DECORATION + "cover art"
        pptx.save(str(result))
        saved_report = json.loads((out / "fidelity_report.json").read_text(encoding="utf-8"))
        kwargs = dict(decorative_images=saved_report["decorative_images"])
        self.assertTrue(redesign.verify_redesign(self.source, result, selection, **kwargs)["passed"])
        cover.shapes._spTree.remove(logo._element)
        pptx.save(str(result))
        check = redesign.verify_redesign(self.source, result, selection, **kwargs)
        self.assertFalse(check["pages"][1]["checks"]["images"])
        self.assertTrue(check["pages"][1]["checks"]["decorative_art"])

    def test_legacy_style_alias_and_explicit_warm_theme(self):
        with patch.object(redesign, "office_images", return_value=(None, "", [])):
            for i, options in enumerate((dict(style="academic"), dict(theme="warm-academic"))):
                out = self.root / f"warm-{i}"
                report = redesign.run(self.source, out, [4], **options)
                self.assertEqual(report["theme"], "warm-academic")
                self.assertEqual(report["output"], "redesigned_1p.pptx")
                slide = Presentation(str(out / report["output"])).slides[0]
                self.assertEqual(str(slide.background.fill.fore_color.rgb), "14362D")

    def test_fidelity_detects_missing_picture_and_modified_chart(self):
        source = Presentation(str(self.source))
        selected = ingest_pptx(self.source, self.root, [8])[0]
        slide = source.slides[7]
        result = self.root / "changed.pptx"
        scene = redesign.academic_scene(selected, slide, "试验设计")
        render.decks([scene], self.root, self.root, editable_name=result.name)
        out = Presentation(str(result))
        for shape in out.slides[0].shapes:
            if shape.has_chart:
                shape.chart.chart_title.text_frame.text = "篡改标题"
            if shape.shape_type.name == "PICTURE":
                shape._element.getparent().remove(shape._element)
        out.save(str(result))
        report = redesign.verify_redesign(self.source, result, [8])
        self.assertFalse(report["pages"][0]["checks"]["charts"])
        self.assertFalse(report["pages"][0]["checks"]["images"])

    def test_full_deck_exceeds_generated_plan_limits(self):
        deck = Presentation()
        for i in range(53):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            textbox = slide.shapes.add_textbox(0, 0, Inches(5), Inches(3))
            textbox.text = "\n".join(f"第 {i + 1} 页 · 第 {j + 1} 条" for j in range(8))
        path = self.root / "53.pptx"
        deck.save(str(path))
        pages = ingest_pptx(path)
        self.assertEqual(len(pages), 53)
        self.assertEqual(len(pages[-1].text[0]["paragraphs"]), 8)


if __name__ == "__main__":
    unittest.main()
