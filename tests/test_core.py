"""Unit and golden-file integration tests for docx_formatter core engine."""

from __future__ import annotations

import io
import json
import py_compile
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from docx_formatter.cli import main as cli_main
from docx_formatter.core import (
    FormatOptions,
    Role,
    TemplateStore,
    build_mapping_plan,
    lint_document,
    profile_template,
    rebuild_document,
)
from docx_formatter.core.xml_utils import R_NS, W_NS, get_text, w_tag

PROJECT_ROOT = Path(__file__).resolve().parent.parent
GOLDEN_TEMPLATE = Path(
    "/root/.t3/userdata/attachments/"
    "7ab9a850-a851-4014-8773-a6ca3a9e4bcd-08e104fa-a7da-451a-8560-9881756b0ecf-docx.docx"
)
GOLDEN_TARGET = Path(
    "/root/.t3/userdata/attachments/"
    "7ab9a850-a851-4014-8773-a6ca3a9e4bcd-7fe59935-d1d3-4c58-b256-b982caf10d9a-docx.docx"
)


def _make_minimal_docx(path: Path, body_xml: str, styles_xml: str, numbering_xml: str) -> None:
    """Create a minimal valid .docx archive for self-contained unit testing."""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>'
        '</Relationships>'
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}">'
        f'<w:body>{body_xml}'
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1152" w:right="1296" w:bottom="1152" w:left="1296"/></w:sectPr>'
        '</w:body></w:document>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/_rels/document.xml.rels", doc_rels)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/numbering.xml", numbering_xml)


_SYNTH_STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w:styles xmlns:w="{W_NS}">'
    '<w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/><w:basedOn w:val="Normal"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:pPr><w:numPr><w:numId w:val="3"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="H2"><w:name w:val="heading 2"/><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr><w:outlineLvl w:val="1"/></w:pPr></w:style>'
    '<w:style w:type="table" w:styleId="Table"><w:name w:val="Table"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style>'
    '<w:style w:type="paragraph" w:styleId="TableCaption"><w:name w:val="Table Caption"/></w:style>'
    '<w:style w:type="paragraph" w:styleId="Bib"><w:name w:val="Bibliography"/></w:style>'
    '</w:styles>'
)

_SYNTH_NUMBERING = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    f'<w:numbering xmlns:w="{W_NS}">'
    '<w:abstractNum w:abstractNumId="4">'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H1"/><w:lvlText w:val="%1"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>'
    '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="H2"/><w:lvlText w:val="%1.%2"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>'
    '</w:abstractNum>'
    '<w:abstractNum w:abstractNumId="2">'
    '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="0" w:firstLine="851"/></w:pPr></w:lvl>'
    '</w:abstractNum>'
    '<w:num w:numId="3"><w:abstractNumId w:val="4"/></w:num>'
    '<w:num w:numId="7"><w:abstractNumId w:val="2"/></w:num>'
    '</w:numbering>'
)


class TestSyntheticPipeline(unittest.TestCase):
    """Self-contained tests verifying profiling, mapping overrides, rebuilding, store, and CLI."""

    def test_synthetic_end_to_end_and_overrides(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            tpl_path = td / "tpl.docx"
            tgt_path = td / "tgt.docx"
            out_path = td / "out.docx"

            tpl_body = (
                '<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>示例标题</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr></w:pPr><w:r><w:t>示例列表</w:t></w:r></w:p>'
            )
            tgt_body = (
                '<w:p><w:pPr><w:pStyle w:val="H1"/><w:rPr><w:sz w:val="28"/></w:rPr></w:pPr><w:r><w:t>1.1 重复编号测试</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>普通正文含</w:t></w:r><w:r><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr><w:t>局部加粗</w:t></w:r><w:r><w:t>内容。</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>（一）第一条建议；</w:t></w:r></w:p>'
                '<w:p><w:r><w:t>（二）第二条建议。</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:jc w:val="center"/><w:keepNext/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="1F4E79"/></w:rPr><w:t>表 1-1 示例表</w:t></w:r></w:p>'
                '<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>列1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>列2</w:t></w:r></w:p></w:tc></w:tr>'
                '<w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r><w:hyperlink w:anchor="ref1"><w:r><w:rPr><w:color w:val="1F4E79"/><w:vertAlign w:val="superscript"/></w:rPr><w:t>1</w:t></w:r></w:hyperlink></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
                '<w:p><w:pPr><w:ind w:left="400" w:hanging="400"/></w:pPr><w:r><w:t>[1] 参考文献条目示例。</w:t></w:r></w:p>'
                '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>附录</w:t></w:r></w:p>'
            )
            _make_minimal_docx(tpl_path, tpl_body, _SYNTH_STYLES, _SYNTH_NUMBERING)
            _make_minimal_docx(tgt_path, tgt_body, _SYNTH_STYLES, _SYNTH_NUMBERING)

            prof = profile_template(str(tpl_path), name="测试模板")
            self.assertEqual(prof.heading_styles.get(1), "H1")
            self.assertEqual(prof.ordered_list_num_id, "7")
            self.assertTrue(prof.list_second_line_flush["ordered"]["second_line_flush"])

            plan = build_mapping_plan(prof, str(tgt_path), FormatOptions())
            # Override first manual list item back to BODY to test single-element override
            plan.set_element_override(2, Role.BODY)

            res = rebuild_document(plan, str(out_path))
            self.assertEqual(res.lint_issues, [])
            self.assertEqual(res.stats["double_numbers_stripped"], 1)
            self.assertEqual(res.stats["lists_formatted"], 1)
            self.assertEqual(res.stats["tables_formatted"], 1)
            self.assertEqual(res.stats["bibliography_formatted"], 1)
            self.assertEqual(res.stats["unnumbered_headings_formatted"], 1)

            # Inspect output XML for inline bold preservation & stripped prefix
            with zipfile.ZipFile(out_path) as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
                body = root.find(w_tag("body"))
                assert body is not None
                paras = body.findall(w_tag("p"))
                self.assertEqual(get_text(paras[0]), "重复编号测试")
                # Verify local bold survived inside body paragraph while all direct colors were unified (template_all)
                bold_runs = [r for r in paras[1].findall(w_tag("r")) if r.find(f"{w_tag('rPr')}/{w_tag('b')}") is not None]
                self.assertEqual(len(bold_runs), 1)
                self.assertEqual(get_text(bold_runs[0]), "局部加粗")
                self.assertEqual(len(body.findall(f".//{w_tag('color')}")), 0)
                self.assertGreaterEqual(res.stats["colors_cleaned"], 4)

            # Also verify template_smart: strips caption & table header colors, preserves local red + superscript color
            smart_out = td / "smart_out.docx"
            smart_plan = build_mapping_plan(prof, str(tgt_path), FormatOptions(font_color_mode="template_smart"))
            smart_res = rebuild_document(smart_plan, str(smart_out))
            self.assertEqual(smart_res.lint_issues, [])
            with zipfile.ZipFile(smart_out) as zf:
                sroot = ET.fromstring(zf.read("word/document.xml"))
                sbody = sroot.find(w_tag("body"))
                assert sbody is not None
                sparas = sbody.findall(w_tag("p"))
                # Table caption (para 4) has NO color; table header has NO color
                self.assertEqual(len(sparas[4].findall(f".//{w_tag('color')}")), 0)
                stbl = sbody.find(w_tag("tbl"))
                assert stbl is not None
                self.assertEqual(len(stbl.findall(w_tag("tr"))[0].findall(f".//{w_tag('color')}")), 0)
                # Local red emphasis in body + blue superscript in table cell survived
                rem_colors = [c.get(w_tag("val")) for c in sbody.findall(f".//{w_tag('color')}")]
                self.assertIn("FF0000", rem_colors)
                self.assertIn("1F4E79", rem_colors)

            # Test TemplateStore persistence
            store = TemplateStore(td / "store")
            saved = store.add_template(tpl_path, name="持久化模板")
            self.assertEqual(len(store.list_templates()), 1)
            self.assertIsNotNone(store.get_template(saved.template_id))
            self.assertTrue(store.delete_template(saved.template_id))
            self.assertEqual(len(store.list_templates()), 0)

            # Test CLI format subcommand
            cli_out = td / "cli_out.docx"
            buf = io.StringIO()
            with redirect_stdout(buf):
                rc = cli_main(["format", str(tpl_path), str(tgt_path), "-o", str(cli_out), "--json"])
            self.assertEqual(rc, 0)
            payload = json.loads(buf.getvalue())
            self.assertEqual(payload["lint_issues"], [])
            self.assertTrue(cli_out.is_file())

    def test_toc_rebuild_and_auto_insert(self) -> None:
        def _fld(kind: str) -> str:
            return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'

        toc_entry = (
            '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs></w:pPr>{pre}'
            '<w:hyperlink w:anchor="_Toc1"><w:r><w:rPr><w:color w:val="0070C0"/></w:rPr><w:t>{text}</w:t></w:r>'
            '<w:r><w:tab/></w:r><w:r><w:t>{page}</w:t></w:r></w:hyperlink></w:p>'
        )
        headings = (
            '<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>第一章</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>正文。</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>第一节</w:t></w:r></w:p>'
            '<w:p><w:r><w:t>正文二。</w:t></w:r></w:p>'
        )
        with_toc = (
            '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>目 录</w:t></w:r></w:p>'
            + "<w:p>" + _fld("begin") + '<w:r><w:instrText>TO</w:instrText></w:r></w:p>'
            + toc_entry.format(
                pre='<w:r><w:instrText xml:space="preserve">C \\o "1-3" \\h \\z \\u </w:instrText></w:r>' + _fld("separate"),
                text="1 第一章",
                page="1",
            )
            + toc_entry.format(pre="", text="1.1 第一节", page="2")
            + toc_entry.format(pre="", text="1.2 第二节", page="3")
            + "<w:p>" + _fld("end") + "</w:p>"
            + headings
        )
        tpl_body = '<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>示例标题</w:t></w:r></w:p>'

        with tempfile.TemporaryDirectory() as tmp:
            td = Path(tmp)
            tpl_path, tgt_path, plain_path = td / "tpl.docx", td / "toc.docx", td / "plain.docx"
            _make_minimal_docx(tpl_path, tpl_body, _SYNTH_STYLES, _SYNTH_NUMBERING)
            _make_minimal_docx(tgt_path, with_toc, _SYNTH_STYLES, _SYNTH_NUMBERING)
            _make_minimal_docx(plain_path, headings, _SYNTH_STYLES, _SYNTH_NUMBERING)
            prof = profile_template(str(tpl_path))

            plan = build_mapping_plan(prof, str(tgt_path), FormatOptions(refresh_toc_with_word=False))
            roles = [plan.resolve_role(e.body_index) for e in plan.elements]
            self.assertEqual(roles[0], Role.TOC_TITLE)
            self.assertEqual(roles[1:6], [Role.TOC_ENTRY] * 5)
            self.assertEqual(roles[6], Role.HEADING_1)
            self.assertNotIn(Role.LIST_ORDERED_1, roles)

            out = td / "out.docx"
            res = rebuild_document(plan, str(out))
            self.assertEqual(res.lint_issues, [])
            self.assertEqual(res.stats["toc_entries"], 2)
            self.assertEqual(res.stats["lists_formatted"], 0)
            with zipfile.ZipFile(out) as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
                styles_root = ET.fromstring(zf.read("word/styles.xml"))
            style_names = {
                (s.find(w_tag("name")).get(w_tag("val")) if s.find(w_tag("name")) is not None else ""): s.get(w_tag("styleId"))
                for s in styles_root.findall(w_tag("style"))
            }
            for name in ("toc 1", "toc 2", "toc 3", "TOC Heading"):
                self.assertIn(name, style_names)

            body = root.find(w_tag("body"))
            assert body is not None
            paras = body.findall(w_tag("p"))
            title = paras[0]
            self.assertEqual(get_text(title), "目 录")
            self.assertEqual(title.find(f"{w_tag('pPr')}/{w_tag('pStyle')}").get(w_tag("val")), style_names["TOC Heading"])
            self.assertEqual(title.find(f"{w_tag('pPr')}/{w_tag('numPr')}/{w_tag('numId')}").get(w_tag("val")), "0")

            entry_texts = [
                get_text(p.find(w_tag("hyperlink"))).split("\t")[0]
                for p in paras
                if (p.find(f"{w_tag('pPr')}/{w_tag('pStyle')}") is not None
                    and p.find(f"{w_tag('pPr')}/{w_tag('pStyle')}").get(w_tag("val")) in (style_names["toc 1"], style_names["toc 2"]))
            ]
            self.assertEqual(entry_texts, ["1 第一章", "1.1 第一节"])

            instrs = [t.text or "" for t in root.iter(w_tag("instrText"))]
            self.assertEqual(sum(1 for s in instrs if s.strip().startswith("TOC")), 1)
            fld_types = [f.get(w_tag("fldCharType")) for f in root.iter(w_tag("fldChar"))]
            self.assertEqual(fld_types.count("begin"), fld_types.count("end"))
            # Every TOC hyperlink anchor points at a bookmark that exists
            bm_names = {b.get(w_tag("name")) for b in root.iter(w_tag("bookmarkStart"))}
            anchors = {h.get(w_tag("anchor")) for h in root.iter(w_tag("hyperlink"))}
            self.assertTrue(anchors and anchors <= bm_names)
            self.assertEqual(len(root.findall(f".//{w_tag('color')}")), 0)

            # Plain document: rebuild mode inserts nothing, auto_insert adds one TOC
            plain_plan = build_mapping_plan(prof, str(plain_path), FormatOptions(refresh_toc_with_word=False))
            res_plain = rebuild_document(plain_plan, str(td / "plain_out.docx"))
            self.assertNotIn("toc_entries", res_plain.stats)
            auto_plan = build_mapping_plan(
                prof, str(plain_path), FormatOptions(toc_mode="auto_insert", refresh_toc_with_word=False)
            )
            auto_out = td / "auto_out.docx"
            res_auto = rebuild_document(auto_plan, str(auto_out))
            self.assertEqual(res_auto.lint_issues, [])
            self.assertEqual(res_auto.stats["toc_entries"], 2)
            with zipfile.ZipFile(auto_out) as zf:
                aroot = ET.fromstring(zf.read("word/document.xml"))
            abody = aroot.find(w_tag("body"))
            assert abody is not None
            self.assertEqual(get_text(abody.findall(w_tag("p"))[0]), "目 录")

    def test_toc_content_control_preserves_position_and_fills_missing_styles(self) -> None:
        template_styles = _SYNTH_STYLES.replace(
            '</w:styles>',
            '<w:style w:type="paragraph" w:styleId="CustomToc1"><w:name w:val="toc 1"/></w:style></w:styles>',
        )
        before_toc = '<w:p><w:r><w:t>正文开头。</w:t></w:r></w:p>'
        source_toc = (
            '<w:sdt><w:sdtContent><w:p><w:r><w:t>Contents</w:t></w:r></w:p>'
            '<w:p><w:fldSimple w:instr="TOC \\o &quot;1-3&quot;">'
            '<w:r><w:t>旧目录内容</w:t></w:r></w:fldSimple></w:p></w:sdtContent></w:sdt>'
        )
        headings = (
            '<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>章</w:t></w:r></w:p>'
            '<w:p><w:pPr><w:pStyle w:val="H2"/></w:pPr><w:r><w:t>节</w:t></w:r></w:p>'
        )
        with tempfile.TemporaryDirectory() as tmp:
            tpl, target, out = (Path(tmp) / name for name in ("tpl.docx", "target.docx", "out.docx"))
            _make_minimal_docx(tpl, headings, template_styles, _SYNTH_NUMBERING)
            _make_minimal_docx(target, before_toc + source_toc + headings, _SYNTH_STYLES, _SYNTH_NUMBERING)
            plan = build_mapping_plan(profile_template(str(tpl)), str(target), FormatOptions())
            with patch("docx_formatter.core.toc_refresh.refresh_toc_page_numbers", return_value=(False, "不可用")):
                result = rebuild_document(plan, str(out))
            self.assertEqual([(issue.severity, issue.code) for issue in result.lint_issues],
                             [("warning", "TOC_UPDATE_REQUIRED")])
            self.assertEqual(result.stats["toc_entries"], 2)
            with zipfile.ZipFile(out) as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
                styles = ET.fromstring(zf.read("word/styles.xml"))

        body = root.find(w_tag("body"))
        paras = body.findall(w_tag("p"))
        self.assertEqual([get_text(p).strip() for p in paras], ["正文开头。", "Contents", "1 章", "1.1 节", "章", "节"])
        toc_styles = {
            style.find(w_tag("name")).get(w_tag("val")): style.get(w_tag("styleId"))
            for style in styles.findall(w_tag("style"))
        }
        self.assertEqual(toc_styles["toc 1"], "CustomToc1")
        self.assertIn("toc 3", toc_styles)
        for para, level in zip(paras[2:4], (1, 2)):
            ppr = para.find(w_tag("pPr"))
            self.assertEqual(ppr.find(w_tag("pStyle")).get(w_tag("val")), toc_styles[f"toc {level}"])
            tab = ppr.find(f"{w_tag('tabs')}/{w_tag('tab')}")
            self.assertEqual((tab.get(w_tag("val")), tab.get(w_tag("leader"))), ("right", "dot"))

    def test_all_python_modules_compile(self) -> None:
        """Ensure all engine + PySide6 UI modules have valid Python syntax."""
        py_files = list((PROJECT_ROOT / "docx_formatter").rglob("*.py")) + [PROJECT_ROOT / "app.py"]
        self.assertGreaterEqual(len(py_files), 12)
        for pyf in py_files:
            py_compile.compile(str(pyf), doraise=True)


@unittest.skipUnless(
    GOLDEN_TEMPLATE.is_file() and GOLDEN_TARGET.is_file(),
    "Golden test documents not present on this machine",
)
class TestGoldenDocuments(unittest.TestCase):
    """End-to-end validation on the user's real template and OT research report."""

    def test_golden_template_and_report(self) -> None:
        prof = profile_template(str(GOLDEN_TEMPLATE), name="昆船标准模板")
        self.assertTrue(prof.has_cover)
        self.assertTrue(prof.cover_has_logo)
        self.assertTrue(prof.heading_numbering["all_flush_left"])
        self.assertTrue(prof.list_second_line_flush["ordered"]["second_line_flush"])
        self.assertTrue(prof.list_second_line_flush["unordered"]["second_line_flush"])
        self.assertEqual(prof.heading_styles, {1: "10", 2: "2", 3: "3", 4: "4", 5: "5", 6: "6"})

        # Original report should trigger multiple lint warnings against template
        before_issues = lint_document(str(GOLDEN_TARGET), prof)
        before_codes = {i.code for i in before_issues}
        self.assertIn("HEADING_NUM_INDENT", before_codes)
        self.assertIn("COVER_TABLE_MISSING", before_codes)
        self.assertIn("DOUBLE_HEADING_NUMBER", before_codes)
        self.assertIn("HEADING_MARK_SZ_OVERRIDE", before_codes)
        self.assertIn("UNSTYLED_TABLES", before_codes)
        self.assertIn("NEGATIVE_FIGURE_INDENT", before_codes)

        plan = build_mapping_plan(prof, str(GOLDEN_TARGET), FormatOptions())
        self.assertEqual(plan.cover_slots.classification, "通用")
        self.assertEqual(plan.cover_slots.organization, "云南昆船设计研究院有限公司")
        self.assertEqual(len(plan.cover_slots.title_lines), 2)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "formatted_report.docx"
            result = rebuild_document(plan, str(out_path))
            self.assertEqual(result.lint_issues, [])
            self.assertEqual(result.stats["headings_formatted"], 53)
            self.assertEqual(result.stats["unnumbered_headings_formatted"], 3)
            self.assertEqual(result.stats["double_numbers_stripped"], 1)
            self.assertEqual(result.stats["lists_formatted"], 6)
            self.assertEqual(result.stats["tables_formatted"], 28)
            self.assertEqual(result.stats["figures_formatted"], 4)
            self.assertEqual(result.stats["bibliography_formatted"], 239)
            self.assertEqual(result.stats["sections_preserved"], 7)
            self.assertEqual(result.stats["media_copied"], 4)
            self.assertEqual(result.stats["hyperlinks_remapped"], 155)

            self.assertGreater(result.stats["colors_cleaned"], 500)
            with zipfile.ZipFile(out_path) as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
                self.assertEqual(len(root.findall(f".//{w_tag('bookmarkStart')}")), 239)
                self.assertEqual(len(root.findall(f".//{w_tag('drawing')}")), 5)
                self.assertEqual(len(root.findall(f".//{w_tag('hyperlink')}")), 607)
                # Under default font_color_mode='template_all', zero direct <w:color> tags remain outside the template cover table
                body_el = root.find(w_tag("body"))
                assert body_el is not None
                non_cover_colors = [c for ch in list(body_el)[1:] for c in ch.findall(f".//{w_tag('color')}")]
                self.assertEqual(non_cover_colors, [])


if __name__ == "__main__":
    unittest.main()
