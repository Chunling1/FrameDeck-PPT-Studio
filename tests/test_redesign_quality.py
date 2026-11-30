import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches

import concept_redesign
import redesign
import render
from pptx_ingest import A14_MATH, MATH, MC, math_elements, read_page, walk_shapes


class RedesignQualityTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / "source.pptx"
        self.deck = Presentation()
        self.deck.slide_width, self.deck.slide_height = Inches(40 / 3), Inches(7.5)
        self.slide = self.deck.slides.add_slide(self.deck.slide_layouts[6])
        self.concept = self.root / "concept.png"
        Image.new("RGB", (1280, 720), "#EDF3FA").save(self.concept)
        office = patch.object(redesign, "office_images", return_value=(None, "Pillow", []))
        office.start()
        self.addCleanup(office.stop)

    def text_box(self, text):
        shape = self.slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(2))
        shape.text = text
        return shape

    def prepare(self):
        self.deck.save(self.source)
        return Path(concept_redesign.prepare(self.source, self.root / "prep")["manifest"])

    def apply(self, manifest, spec, name, **kwargs):
        path = self.root / f"{name}.json"
        path.write_text(json.dumps(dict(spec, number=1, concept_image=self.concept.name)), encoding="utf-8")
        return concept_redesign.apply(manifest, path, self.root / name, **kwargs)

    def test_concise_keeps_full_notes_numbers_and_native_panel_layers(self):
        source = "  测试已完成 3 组实验。\v记录仍待复核。\n原始文本  "
        self.text_box(source)
        self.slide.notes_slide.notes_text_frame.text = "原有备注\v保留断行"
        manifest = self.prepare()
        spec = dict(panels=[dict(x=35, y=50, w=800, h=220, fill="FFFFFF", corner_radius=18,
                                 shadow=True, accent_bar=dict(side="left", width=6, color="1D5BFF"))],
                    texts=[dict(x=61, y=85, w=650, h=60, size=29, text="完成 3 组实验",
                                runs=[dict(text="完成 "), dict(text="3 组", bold=True, color="1D5BFF"),
                                      dict(text="实验")])])
        with self.assertRaisesRegex(ValueError, "原文不一致"):
            self.apply(manifest, spec, "exact")
        report = self.apply(manifest, spec, "concise", copy_mode="concise")
        self.assertTrue(report["passed"])
        path = self.root / "concise/redesigned.pptx"
        output = Presentation(path)
        slide = output.slides[0]
        panel, accent, text = slide.shapes
        self.assertEqual(panel.auto_shape_type, MSO_SHAPE.ROUNDED_RECTANGLE)
        self.assertAlmostEqual(panel.adjustments[0], 18 / 220, places=4)
        self.assertTrue(panel._element.xpath("./p:spPr/a:effectLst/a:outerShdw/a:srgbClr/a:alpha"))
        self.assertEqual(str(accent.fill.fore_color.rgb), "1D5BFF")
        self.assertEqual(str(text.text_frame.paragraphs[0].runs[1].font.color.rgb), "1D5BFF")
        self.assertEqual(slide.notes_slide.notes_text_frame.text,
                         "原有备注\v保留断行\n\n【本页完整原文】\n" + source)
        panel_spec = spec["panels"][0]
        proof = self.root / "panel.png"
        render.proof(dict(bg="EDF3FA", panels=[panel_spec], nodes=[]), self.root, proof)
        with Image.open(proof) as image:
            self.assertNotEqual(image.getpixel((280, 274)), (237, 243, 250))
        for changed, check in (("完成实验", "numbers"), ("完成 3 次实验", "quantities"),
                               ("完成 4 组实验", "numbers")):
            altered = dict(spec, texts=[dict(spec["texts"][0], text=changed, runs=[dict(text=changed)])])
            with self.assertRaisesRegex(ValueError, check):
                self.apply(manifest, altered, "rejected", copy_mode="concise")
        slide.notes_slide.notes_text_frame.text = source.strip()
        output.save(path)
        self.assertFalse(redesign.verify_redesign(self.source, path, copy_mode="concise")["pages"][0]["checks"]["notes"])

    def test_native_table_styles_first_logical_line_and_preserves_every_cell(self):
        table_shape = self.slide.shapes.add_table(3, 2, Inches(1), Inches(2), Inches(10), Inches(3))
        cells = [["编号", "结果"], ["1", "完成：实验通过\v细节一\n细节二"], ["2", "✓ 达标\n细节"]]
        for i, row in enumerate(cells):
            for j, value in enumerate(row):
                table_shape.table.cell(i, j).text = value
        manifest = self.prepare()
        spec = dict(native_slots=[dict(asset_id="T1", kind="table", x=70, y=130, w=1080, h=420)])
        self.assertTrue(self.apply(manifest, spec, "table")["passed"])
        slide = Presentation(self.root / "table/redesigned.pptx").slides[0]
        table = slide.shapes[0].table
        self.assertEqual([[c.text for c in row.cells] for row in table.rows], cells)
        self.assertEqual(str(table.cell(0, 1).fill.fore_color.rgb), "EEF4FF")
        self.assertEqual(str(table.cell(2, 1).fill.fore_color.rgb), "F8FAFC")
        self.assertEqual(table.cell(0, 1).text_frame.paragraphs[0].runs[0].font.size.pt, 15.75)
        first, second = table.cell(1, 1).text_frame.paragraphs[0].runs
        self.assertEqual(first.font.size.pt, 13.5)
        self.assertTrue(first.font.bold)
        self.assertEqual(str(first.font.color.rgb), "1D5BFF")
        self.assertFalse(second.font.bold)
        self.assertEqual(str(second.font.color.rgb), "334155")
        self.assertEqual(table.cell(2, 1)._tc.xpath("./a:tcPr/a:lnB/a:solidFill/a:srgbClr")[0].get("val"), "0F172A")

    def test_omml_and_legacy_ole_survive_both_redesign_routes(self):
        shape = self.text_box("公式说明")
        paragraph = shape.text_frame.paragraphs[0]
        alternate = etree.Element(MC + "AlternateContent", nsmap={"mc": MC[1:-1]})
        choice = etree.SubElement(alternate, MC + "Choice", nsmap={"a14": A14_MATH[1:-2]})
        choice.set("Requires", "a14")
        math = etree.SubElement(choice, A14_MATH)
        math = etree.SubElement(math, MATH + "oMath")
        etree.SubElement(etree.SubElement(math, MATH + "r"), MATH + "t").text = "x²+y²"
        paragraph._p.append(alternate)
        wrapped = self.text_box("")
        wrapped.text_frame.paragraphs[0]._p.append(etree.fromstring(etree.tostring(math)))
        parent = wrapped._element.getparent()
        wrapper = etree.Element(MC + "AlternateContent", nsmap={"mc": MC[1:-1]})
        wrapped_choice = etree.SubElement(wrapper, MC + "Choice", nsmap={"m": MATH[1:-1]})
        wrapped_choice.set("Requires", "m")
        parent.replace(wrapped._element, wrapper)
        wrapped_choice.append(wrapped._element)
        binary = self.root / "equation.bin"
        binary.write_bytes(b"fixture Equation Native payload")
        self.slide.shapes.add_ole_object(str(binary), "Equation.3", Inches(2), Inches(4),
                                         Inches(2), Inches(1), icon_file=str(self.concept))
        manifest = self.prepare()
        entry = concept_redesign.read_json(manifest)["pages"][0]
        self.assertEqual([a["kind"] for a in entry["visual_assets"]], ["equation"] * 3)
        self.assertTrue(all((manifest.parent / a["file"]).is_file() for a in entry["visual_assets"]))
        spec = dict(texts=[dict(text="公式说明", x=50, y=30, w=500, h=50, size=30)],
                    native_slots=[dict(asset_id=f"E{i}", kind="equation", x=351 * i - 290, y=150, w=300, h=180)
                                  for i in (1, 2, 3)])
        self.assertTrue(self.apply(manifest, spec, "replica")["passed"])
        self.assertTrue(redesign.run(self.source, self.root / "regular")["passed"])
        path = self.root / "replica/redesigned.pptx"
        output = Presentation(path)
        slide = output.slides[0]
        equations = read_page(slide, 1, output.slide_width, output.slide_height).equations
        self.assertCountEqual([e["format"] for e in equations], ["omml", "omml", "ole"])
        original = next(s for s, _ in walk_shapes(slide.shapes) if math_elements(s._element))
        math_node = next(original._element.iter(MATH + "t"))
        math_node.text = "changed"
        output.save(path)
        self.assertFalse(redesign.verify_redesign(self.source, path)["pages"][0]["checks"]["equations"])
