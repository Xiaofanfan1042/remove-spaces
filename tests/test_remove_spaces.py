from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree


ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "remove_spaces.py"
TEST_TMP_ROOT = ROOT / ".test-tmp"
TEST_TMP_ROOT.mkdir(exist_ok=True)
sys.path.insert(0, str(ROOT / "scripts"))
import remove_spaces as rs  # noqa: E402
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WQ = "{" + W + "}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def run_cli(*args: object) -> tuple[subprocess.CompletedProcess[str], dict | None]:
    command = [
        sys.executable,
        "-X",
        "utf8",
        str(SCRIPT),
        *[str(arg) for arg in args],
    ]
    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    payload = None
    if "--json" in args:
        try:
            payload = json.loads(completed.stdout)
        except json.JSONDecodeError:
            payload = None
    return completed, payload


def apply_json(path: Path, *args: object) -> tuple[subprocess.CompletedProcess[str], dict]:
    completed, payload = run_cli("apply", path, *args, "--json")
    if payload is None:
        raise AssertionError(
            f"CLI did not return JSON\nstdout={completed.stdout!r}\nstderr={completed.stderr!r}"
        )
    return completed, payload


def inspect_json(path: Path) -> dict:
    completed, payload = run_cli("inspect", path, "--json")
    if payload is None:
        raise AssertionError(
            f"inspect did not return JSON\nstdout={completed.stdout!r}\nstderr={completed.stderr!r}"
        )
    return payload


def raw_texts(path: Path) -> list[str]:
    """Visible w:t strings for direct body paragraphs, independent of the helper."""
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    body = root.find(WQ + "body")
    assert body is not None
    result: list[str] = []
    for paragraph in body.findall(WQ + "p"):
        result.append(
            "".join(element.text or "" for element in paragraph.iter(WQ + "t"))
        )
    return result


def all_t_texts(path: Path) -> list[str]:
    with zipfile.ZipFile(path) as archive:
        root = etree.fromstring(archive.read("word/document.xml"))
    return [element.text or "" for element in root.iter(WQ + "t")]


def make_text_doc(path: Path, paragraphs: list[str]) -> None:
    document = Document()
    for text in paragraphs:
        document.add_paragraph(text)
    document.save(path)


def field_run(char_type: str) -> etree._Element:
    run = OxmlElement("w:r")
    field_char = OxmlElement("w:fldChar")
    field_char.set(qn("w:fldCharType"), char_type)
    run.append(field_char)
    return run


def instruction_run(text: str) -> etree._Element:
    run = OxmlElement("w:r")
    instruction = OxmlElement("w:instrText")
    instruction.set(XML_SPACE, "preserve")
    instruction.text = text
    run.append(instruction)
    return run


def raw_text_run(text: str) -> etree._Element:
    run = OxmlElement("w:r")
    text_element = OxmlElement("w:t")
    text_element.text = text
    if text[:1] in {" ", "\t", "\r", "\n"} or text[-1:] in {
        " ",
        "\t",
        "\r",
        "\n",
    }:
        text_element.set(XML_SPACE, "preserve")
    run.append(text_element)
    return run


def set_ja_language(run: object) -> None:
    r_pr = run._r.get_or_add_rPr()  # type: ignore[attr-defined]
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "ja-JP")
    lang.set(qn("w:eastAsia"), "ja-JP")
    r_pr.append(lang)


def add_rpr_language(
    r_pr: object,
    *,
    value: str | None = None,
    east_asia: str | None = None,
) -> None:
    lang = OxmlElement("w:lang")
    if value is not None:
        lang.set(qn("w:val"), value)
    if east_asia is not None:
        lang.set(qn("w:eastAsia"), east_asia)
    r_pr.append(lang)  # type: ignore[attr-defined]


def add_style_language(
    style: object,
    *,
    value: str | None = None,
    east_asia: str | None = None,
) -> None:
    style_element = style.element  # type: ignore[attr-defined]
    r_pr = style_element.find(qn("w:rPr"))
    if r_pr is None:
        r_pr = OxmlElement("w:rPr")
        style_element.append(r_pr)
    add_rpr_language(r_pr, value=value, east_asia=east_asia)


class RuleTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(dir=TEST_TMP_ROOT)
        self.dir = Path(self.temp.name)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def test_han_ascii_boundaries_only_end_to_end(self) -> None:
        path = self.dir / "rules.docx"
        cases = [
            ("用 Python 3 开发 Word 文档，第 3 版。", "用Python 3开发Word文档，第3版。"),
            ("Hello world 你好", "Hello world你好"),
            ("A 股和 B 站", "A股和B站"),
            ("保留 VS Code 与 2025 12 18", "保留VS Code与2025 12 18"),
            ("你好， world", "你好， world"),
            ("第 三 章", "第 三 章"),
            ("全角 Ａ 与全角 １", "全角 Ａ 与全角 １"),
            ("中文   English", "中文English"),
            ("常温\u00a0A 和 中文\u3000B", "常温\u00a0A和 中文\u3000B"),
        ]
        make_text_doc(path, [before for before, _ in cases])
        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), [after for _, after in cases])
        self.assertTrue(report["written"])

    def test_tabs_and_line_breaks_are_barriers(self) -> None:
        path = self.dir / "breaks.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("中文")
        paragraph.add_run().add_tab()
        paragraph.add_run("English")
        document.add_paragraph().add_run("中文").add_break()
        document.paragraphs[-1].add_run("English")
        document.save(path)
        before = all_t_texts(path)
        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0)
        self.assertEqual(report["summary"]["boundaries_removed"], 0)
        self.assertEqual(all_t_texts(path), before)

    def test_cross_run_multiple_spaces_and_formatting(self) -> None:
        path = self.dir / "formatting.docx"
        document = Document()
        paragraph = document.add_paragraph()
        run_a = paragraph.add_run("用")
        run_a.bold = True
        run_space = paragraph.add_run(" ")
        run_space.bold = True
        run_b = paragraph.add_run("Python")
        run_b.italic = True
        run_mid = paragraph.add_run(" 3 ")
        run_mid.underline = True
        run_c = paragraph.add_run("开发")
        run_c.font.name = "Calibri"
        run_tail = paragraph.add_run(" 文档")

        spaced = document.add_paragraph()
        for text in ("中", " ", " ", "A"):
            spaced.add_run(text)
        document.save(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), ["用Python 3开发 文档", "中A"])
        self.assertEqual(report["summary"]["boundaries_removed"], 3)
        self.assertEqual(report["summary"]["spaces_removed"], 4)

        reopened = Document(path)
        first = reopened.paragraphs[0]
        self.assertEqual(first.runs[0].text, "用")
        self.assertEqual(first.runs[1].text, "")
        self.assertEqual(first.runs[2].text, "Python")
        self.assertEqual(first.runs[3].text, " 3")
        self.assertEqual(first.runs[4].text, "开发")
        self.assertEqual(first.runs[5].text, " 文档")
        self.assertTrue(first.runs[0].bold)
        self.assertTrue(first.runs[2].italic)
        self.assertTrue(first.runs[3].underline)
        self.assertEqual(first.runs[4].font.name, "Calibri")
        # A retained leading space needs xml:space="preserve".
        t_mid = first.runs[3]._r.find(qn("w:t"))
        self.assertEqual(t_mid.get(XML_SPACE), "preserve")


class StructureTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(dir=TEST_TMP_ROOT)
        self.dir = Path(self.temp.name)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def test_only_main_body_and_headings_are_processed(self) -> None:
        path = self.dir / "structure.docx"
        document = Document()
        document.core_properties.title = "属性 Python 3 示例"
        document.add_heading("标题 Python 3 示例", level=1)
        document.add_paragraph("正文 Python 3 示例")
        table = document.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "表格 Python 3 示例"
        section = document.sections[0]
        section.header.paragraphs[0].text = "页眉 Python 3 示例"
        section.footer.paragraphs[0].text = "页脚 Python 3 示例"
        document.save(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        reopened = Document(path)
        self.assertEqual(reopened.paragraphs[0].text, "标题Python 3示例")
        self.assertEqual(reopened.paragraphs[1].text, "正文Python 3示例")
        self.assertEqual(reopened.tables[0].cell(0, 0).text, "表格 Python 3 示例")
        self.assertEqual(
            reopened.sections[0].header.paragraphs[0].text, "页眉 Python 3 示例"
        )
        self.assertEqual(
            reopened.sections[0].footer.paragraphs[0].text, "页脚 Python 3 示例"
        )
        self.assertEqual(reopened.core_properties.title, "属性 Python 3 示例")
        self.assertEqual(report["summary"]["selected_paragraphs"], 2)

    def test_hyperlink_wrapper_and_hyperlink_field_are_processed(self) -> None:
        path = self.dir / "links.docx"
        document = Document()
        first = document.add_paragraph()
        first.add_run("参阅 ")
        hyperlink = OxmlElement("w:hyperlink")
        hyperlink.set(qn("w:anchor"), "target")
        hyperlink.append(raw_text_run("Python 指南"))
        first._p.append(hyperlink)
        first.add_run("。")

        second = document.add_paragraph()
        second.add_run("参见 ")
        for element in (
            field_run("begin"),
            instruction_run(' HYPERLINK "https://example.com" '),
            field_run("separate"),
            raw_text_run("Python 文档"),
            field_run("end"),
        ):
            second._p.append(element)
        second.add_run("。")
        document.save(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), ["参阅Python指南。", "参见Python文档。"])
        self.assertEqual(report["summary"]["boundaries_removed"], 4)
        with zipfile.ZipFile(path) as archive:
            root = etree.fromstring(archive.read("word/document.xml"))
        self.assertEqual(
            [element.text for element in root.iter(WQ + "instrText")],
            [' HYPERLINK "https://example.com" '],
        )
        self.assertEqual(len(list(root.iter(WQ + "fldChar"))), 3)
        self.assertEqual(len(list(root.iter(WQ + "hyperlink"))), 1)

    def test_automatic_fields_are_left_untouched(self) -> None:
        path = self.dir / "fields.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("第 ")
        simple = OxmlElement("w:fldSimple")
        simple.set(qn("w:instr"), " PAGE ")
        simple.append(raw_text_run(" 3 "))
        paragraph._p.append(simple)
        paragraph.add_run(" 页，以及 ")
        for element in (
            field_run("begin"),
            instruction_run(" REF figure \\h "),
            field_run("separate"),
            raw_text_run("图 1 说明"),
            field_run("end"),
        ):
            paragraph._p.append(element)
        paragraph.add_run("。")
        document.save(path)
        before = raw_texts(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), before)
        self.assertFalse(report["would_change"])
        self.assertFalse(report["written"])
        self.assertGreaterEqual(len(report["protected_structures"]), 1)

    def test_inline_content_control_is_a_barrier(self) -> None:
        path = self.dir / "control.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("前文 Python 3 ")
        control = OxmlElement("w:sdt")
        content = OxmlElement("w:sdtContent")
        content.append(raw_text_run("控件 Word 文档"))
        control.append(content)
        paragraph._p.append(control)
        paragraph.add_run(" 后文")
        document.save(path)
        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), ["前文Python 3 控件 Word 文档 后文"])
        self.assertGreaterEqual(len(report["protected_structures"]), 1)

    def test_block_level_content_control_is_reported_not_silently_missed(self) -> None:
        path = self.dir / "block-control.docx"
        document = Document()
        document.add_paragraph("正文 Python 3 示例")
        wrapped_paragraph = document.add_paragraph("控件 Python 3 示例")
        body = wrapped_paragraph._p.getparent()
        assert body is not None
        position = list(body).index(wrapped_paragraph._p)
        body.remove(wrapped_paragraph._p)
        control = OxmlElement("w:sdt")
        content = OxmlElement("w:sdtContent")
        content.append(wrapped_paragraph._p)
        control.append(content)
        body.insert(position, control)
        document.save(path)

        inspected = inspect_json(path)
        self.assertEqual(inspected["paragraph_count"], 1)
        self.assertEqual(inspected["excluded_block_paragraphs"], 1)
        self.assertEqual(inspected["excluded_blocks"][0]["kind"], "sdt")

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(
            all_t_texts(path), ["正文Python 3示例", "控件 Python 3 示例"]
        )
        self.assertEqual(report["summary"]["selected_paragraphs"], 1)
        self.assertEqual(report["summary"]["excluded_block_paragraphs"], 1)
        self.assertEqual(report["excluded_blocks"][0]["paragraphs"], 1)
        self.assertTrue(any("块级内容控件" in item for item in report["warnings"]))

    def test_zip_parts_and_zip_metadata_are_preserved(self) -> None:
        path = self.dir / "package.docx"
        document = Document()
        document.add_paragraph("正文 Python 3")
        section = document.sections[0]
        section.header.paragraphs[0].text = "页眉 Python 3"
        section.footer.paragraphs[0].text = "页脚 Python 3"
        document.save(path)
        with zipfile.ZipFile(path, "a") as archive:
            archive.writestr("custom/payload.bin", b"\x00custom-payload\xff")
            archive.comment = b"remove-spaces-test-archive-comment"

        with zipfile.ZipFile(path) as archive:
            before_info = {
                info.filename: (
                    info.compress_type,
                    info.date_time,
                    info.external_attr,
                )
                for info in archive.infolist()
            }
            before_data = {
                info.filename: archive.read(info.filename)
                for info in archive.infolist()
            }
            before_comment = archive.comment

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertTrue(report["written"])
        with zipfile.ZipFile(path) as archive:
            self.assertIsNone(archive.testzip())
            self.assertEqual(archive.namelist(), list(before_info))
            self.assertEqual(archive.comment, before_comment)
            for info in archive.infolist():
                self.assertEqual(
                    (info.compress_type, info.date_time, info.external_attr),
                    before_info[info.filename],
                    info.filename,
                )
                if info.filename != "word/document.xml":
                    self.assertEqual(archive.read(info.filename), before_data[info.filename])
            self.assertNotEqual(
                archive.read("word/document.xml"), before_data["word/document.xml"]
            )
        self.assertEqual(raw_texts(path), ["正文Python 3"])


class ProtectionTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(dir=TEST_TMP_ROOT)
        self.dir = Path(self.temp.name)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def test_protected_literal_keeps_inner_spaces_only(self) -> None:
        path = self.dir / "protect.docx"
        make_text_doc(path, ["参见 第 3 章 Python 编程"])
        completed, report = apply_json(path, "--all", "--protect=第 3 章")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), ["参见 第 3 章Python编程"])
        self.assertEqual(report["summary"]["boundaries_removed"], 2)
        self.assertEqual(report["summary"]["boundaries_skipped"], 2)
        self.assertTrue(
            all("protected_literal" in item["reasons"] for item in report["skipped"])
        )

    def test_protected_paragraph_is_untouched(self) -> None:
        path = self.dir / "protect-paragraph.docx"
        make_text_doc(path, ["Python 编程 第 3 章 Python 指南"])
        before = raw_texts(path)
        completed, report = apply_json(path, "--all", "--protect-paragraph", "1")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), before)
        self.assertFalse(report["would_change"])
        self.assertGreater(report["summary"]["boundaries_skipped"], 0)
        self.assertTrue(
            all("protected_paragraph" in item["reasons"] for item in report["skipped"])
        )

    def test_builtin_literal_protections(self) -> None:
        path = self.dir / "builtin.docx"
        before = [
            "访问 https://example.com/a 页面",
            "联系 user@example.com 或",
            "模板 {{第 3 章}} 文本",
            "执行 `第 3 步` 后",
        ]
        make_text_doc(path, before)
        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(
            raw_texts(path),
            [
                "访问https://example.com/a页面",
                "联系user@example.com或",
                "模板 {{第 3 章}} 文本",
                "执行 `第 3 步` 后",
            ],
        )
        self.assertEqual(report["summary"]["boundaries_skipped"], 4)
        reasons = [reason for item in report["skipped"] for reason in item["reasons"]]
        self.assertEqual(reasons.count("placeholder"), 2)
        self.assertEqual(reasons.count("inline_code_markers"), 2)

    def test_code_character_style_is_protected_but_outside_prose_is_cleaned(self) -> None:
        path = self.dir / "code-style.docx"
        document = Document()
        document.styles.add_style("Code Char", WD_STYLE_TYPE.CHARACTER)
        paragraph = document.add_paragraph()
        paragraph.add_run("执行 ")
        paragraph.add_run("Python 指南 第 3 章", style="Code Char")
        paragraph.add_run(" 后，运行 Python 脚本。")
        document.save(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(
            raw_texts(path), ["执行Python 指南 第 3 章 后，运行Python脚本。"]
        )
        self.assertEqual(report["summary"]["boundaries_skipped"], 3)
        skipped_reasons = {
            reason for item in report["skipped"] for reason in item["reasons"]
        }
        self.assertEqual(skipped_reasons, {"code_style"})

    def test_code_paragraph_style_is_protected(self) -> None:
        path = self.dir / "code-paragraph.docx"
        document = Document()
        document.styles.add_style("Code Block", WD_STYLE_TYPE.PARAGRAPH)
        document.add_paragraph("运行 Python 3 脚本", style="Code Block")
        document.save(path)
        before = raw_texts(path)
        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), before)
        self.assertFalse(report["would_change"])
        self.assertGreater(report["summary"]["boundaries_skipped"], 0)
        self.assertEqual(inspect_json(path)["paragraphs"][0]["state"], "protected_code_style")

    def test_missing_protected_literal_warns(self) -> None:
        path = self.dir / "missing-literal.docx"
        make_text_doc(path, ["中文 Python 3"])
        completed, report = apply_json(path, "--all", "--protect", "不存在的文本")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertTrue(any("未在正文中找到" in item for item in report["warnings"]))


class LanguageAndRevisionTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(dir=TEST_TMP_ROOT)
        self.dir = Path(self.temp.name)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def test_kana_ja_language_tag_and_traditional_chinese(self) -> None:
        path = self.dir / "languages.docx"
        document = Document()
        document.add_paragraph("東京 2020 オリンピック")
        tagged = document.add_paragraph()
        tagged_run = tagged.add_run("東京 2020")
        set_ja_language(tagged_run)
        document.add_paragraph("臺灣 2025 年")
        document.add_paragraph("中文 Python 3 内容")
        explicit_french = document.add_paragraph()
        french_run = explicit_french.add_run("Il dit 中文 2020.")
        french_r_pr = french_run._r.get_or_add_rPr()
        french_lang = OxmlElement("w:lang")
        french_lang.set(qn("w:val"), "fr-FR")
        french_r_pr.append(french_lang)
        explicit_chinese = document.add_paragraph()
        chinese_run = explicit_chinese.add_run("运行 Python 3 脚本")
        chinese_r_pr = chinese_run._r.get_or_add_rPr()
        chinese_lang = OxmlElement("w:lang")
        chinese_lang.set(qn("w:val"), "en-US")
        chinese_lang.set(qn("w:eastAsia"), "zh-CN")
        chinese_r_pr.append(chinese_lang)
        pure_french = document.add_paragraph()
        pure_french_run = pure_french.add_run("Il dit bonjour.")
        add_rpr_language(pure_french_run._r.get_or_add_rPr(), value="fr-FR")
        document.save(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(
            raw_texts(path),
            [
                "東京 2020 オリンピック",
                "東京 2020",
                "臺灣2025年",
                "中文Python 3内容",
                "Il dit 中文 2020.",
                "运行Python 3脚本",
                "Il dit bonjour.",
            ],
        )
        skipped = {item["paragraph"] for item in report["skipped_paragraphs"]}
        self.assertEqual(skipped, {1, 2, 5, 7})
        self.assertTrue(
            all(
                "non_chinese_language" in item["reasons"]
                for item in report["skipped_paragraphs"]
            )
        )
        self.assertEqual(report["skipped_paragraphs"][-1]["language"], "other")

    def test_docdefaults_and_style_language_are_inherited(self) -> None:
        # docDefaults says Japanese; a Han-only paragraph without direct run
        # language must still be recognized as Japanese and left untouched.
        path = self.dir / "docdefaults-ja.docx"
        document = Document()
        styles_element = document.styles.element
        default_r_pr = (
            styles_element.find(qn("w:docDefaults"))
            .find(qn("w:rPrDefault"))
            .find(qn("w:rPr"))
        )
        default_lang = default_r_pr.find(qn("w:lang"))
        default_lang.set(qn("w:eastAsia"), "ja-JP")
        default_lang.set(qn("w:val"), "ja-JP")
        document.add_paragraph("東京 2020 年")
        document.save(path)
        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), ["東京 2020 年"])
        self.assertEqual(report["skipped_paragraphs"][0]["language"], "ja")

        # A paragraph style can carry the language; a direct run language
        # overrides it for that run.
        path2 = self.dir / "style-ja.docx"
        document2 = Document()
        japanese_style = document2.styles.add_style(
            "Japanese Style", WD_STYLE_TYPE.PARAGRAPH
        )
        japanese_style.base_style = document2.styles["Normal"]
        add_style_language(japanese_style, value="ja-JP", east_asia="ja-JP")
        document2.add_paragraph("東京 2020 年", style="Japanese Style")
        chinese_paragraph = document2.add_paragraph(style="Japanese Style")
        chinese_run = chinese_paragraph.add_run("中文 Python 3 示例")
        add_rpr_language(
            chinese_run._r.get_or_add_rPr(), value="zh-CN", east_asia="zh-CN"
        )
        japanese_child = document2.styles.add_style(
            "Japanese Child", WD_STYLE_TYPE.PARAGRAPH
        )
        japanese_child.base_style = japanese_style
        document2.add_paragraph("東京 2021 年", style="Japanese Child")
        japanese_inline = document2.styles.add_style(
            "Japanese Inline", WD_STYLE_TYPE.CHARACTER
        )
        add_style_language(japanese_inline, value="ja-JP", east_asia="ja-JP")
        inline_paragraph = document2.add_paragraph()
        inline_paragraph.add_run("東京 2022 年", style="Japanese Inline")
        document2.save(path2)
        completed2, report2 = apply_json(path2, "--all")
        self.assertEqual(completed2.returncode, 0, completed2.stderr)
        self.assertEqual(
            raw_texts(path2),
            ["東京 2020 年", "中文Python 3示例", "東京 2021 年", "東京 2022 年"],
        )
        self.assertEqual(
            [item["paragraph"] for item in report2["skipped_paragraphs"]],
            [1, 3, 4],
        )

    def test_explicit_foreign_run_inside_chinese_paragraph_is_quarantined(self) -> None:
        path = self.dir / "mixed-language.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("中文说明 ")
        japanese_run = paragraph.add_run("東京 2020")
        set_ja_language(japanese_run)
        paragraph.add_run(" 数据样例 与 Python 3 开发")
        document.save(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(
            raw_texts(path),
            ["中文说明 東京 2020 数据样例 与Python 3开发"],
        )
        self.assertEqual(report["summary"]["paragraphs_skipped"], 0)
        self.assertEqual(report["summary"]["boundaries_removed"], 2)
        structures = report["protected_structures"]
        self.assertEqual(len(structures), 1)
        self.assertEqual(structures[0]["foreign_runs"], 1)
        self.assertEqual(report["skipped"], [])

    def test_tracked_changes_paragraph_is_skipped(self) -> None:
        path = self.dir / "revision.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("普通 Python 3 文本")
        insertion = OxmlElement("w:ins")
        insertion.set(qn("w:id"), "1")
        insertion.set(qn("w:author"), "Tester")
        insertion.set(qn("w:date"), "2026-01-01T00:00:00Z")
        insertion.append(raw_text_run("新增 A 内容"))
        paragraph._p.append(insertion)
        document.save(path)
        before = all_t_texts(path)
        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(all_t_texts(path), before)
        self.assertEqual(
            report["skipped_paragraphs"],
            [{"paragraph": 1, "reasons": ["tracked_changes"]}],
        )
        self.assertGreater(report["summary"]["boundaries_skipped"], 0)

    def test_format_only_revisions_are_skipped(self) -> None:
        path = self.dir / "format-revisions.docx"
        document = Document()
        first = document.add_paragraph("中文 Python 3 文本")
        r_pr = first.runs[0]._r.get_or_add_rPr()
        r_pr_change = OxmlElement("w:rPrChange")
        r_pr_change.set(qn("w:id"), "1")
        r_pr_change.set(qn("w:author"), "Tester")
        r_pr_change.set(qn("w:date"), "2026-01-01T00:00:00Z")
        r_pr_change.append(OxmlElement("w:rPr"))
        r_pr.append(r_pr_change)
        second = document.add_paragraph("中文 Word 文档")
        p_pr = second._p.get_or_add_pPr()
        p_pr_change = OxmlElement("w:pPrChange")
        p_pr_change.set(qn("w:id"), "2")
        p_pr_change.set(qn("w:author"), "Tester")
        p_pr_change.set(qn("w:date"), "2026-01-01T00:00:00Z")
        p_pr_change.append(OxmlElement("w:pPr"))
        p_pr.append(p_pr_change)
        document.save(path)
        before = all_t_texts(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(all_t_texts(path), before)
        self.assertEqual(
            [item["reasons"] for item in report["skipped_paragraphs"]],
            [["tracked_changes"], ["tracked_changes"]],
        )

    def test_multiparagraph_toc_field_stays_protected(self) -> None:
        path = self.dir / "toc.docx"
        document = Document()
        first = document.add_paragraph()
        for element in (
            field_run("begin"),
            instruction_run(' TOC \\o "1-3" '),
            field_run("separate"),
            raw_text_run("目录 第 1 章"),
        ):
            first._p.append(element)
        second = document.add_paragraph()
        second._p.append(raw_text_run("第 2 章 Python 指南"))
        third = document.add_paragraph()
        for element in (raw_text_run("结尾 Python 文本"), field_run("end"), raw_text_run(" 正文 Python 3")):
            third._p.append(element)
        document.save(path)
        before = raw_texts(path)

        completed, report = apply_json(path, "--all")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        after = raw_texts(path)
        self.assertEqual(after[:2], before[:2])
        # The TOC result stays byte-for-byte untouched; prose after the closing
        # field marker is ordinary body text again and is cleaned.
        self.assertEqual(after[2], "结尾 Python 文本 正文Python 3")
        self.assertTrue(report["would_change"])
        self.assertEqual(
            [item["paragraph"] for item in report["protected_structures"]],
            [1, 2, 3],
        )


class ScopeAndSafetyTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(dir=TEST_TMP_ROOT)
        self.dir = Path(self.temp.name)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def test_paragraph_scope_only(self) -> None:
        path = self.dir / "paragraph-scope.docx"
        original = ["第一 Python 3 段", "第二 Python 3 段", "第三 Python 3 段"]
        make_text_doc(path, original)
        completed, report = apply_json(path, "--paragraphs", "2")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), ["第一 Python 3 段", "第二Python 3段", "第三 Python 3 段"])
        self.assertEqual(report["summary"]["paragraphs_changed"], 1)

    def test_character_ranges_only(self) -> None:
        path = self.dir / "range-scope.docx"
        text = "甲 Python 3 乙，丙 Word 文档。"
        make_text_doc(path, [text])
        inspected = inspect_json(path)
        self.assertEqual(inspected["paragraphs"][0]["text"], text)
        start = text.index("Python")
        end = text.index("乙")
        completed, report = apply_json(path, "--ranges", f"1:{start}-{end}")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), ["甲 Python 3乙，丙 Word 文档。"])
        self.assertEqual(report["summary"]["boundaries_removed"], 1)

    def test_partially_selected_space_run_is_skipped(self) -> None:
        path = self.dir / "partial.docx"
        text = "中  A"
        make_text_doc(path, [text])
        completed, report = apply_json(path, "--ranges", "1:1-2")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(raw_texts(path), [text])
        self.assertFalse(report["would_change"])
        self.assertIn("partially_selected", report["skipped"][0]["reasons"])

    def test_dry_run_does_not_write(self) -> None:
        path = self.dir / "dry-run.docx"
        make_text_doc(path, ["中文 Python 3"])
        before = path.read_bytes()
        completed, report = apply_json(path, "--all", "--dry-run")
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertEqual(path.read_bytes(), before)
        self.assertTrue(report["would_change"])
        self.assertFalse(report["written"])
        self.assertEqual(report["mode"], "dry-run")

    def test_output_preserves_source_and_second_run_is_idempotent(self) -> None:
        source = self.dir / "source.docx"
        output = self.dir / "output.docx"
        make_text_doc(source, ["中文 Python 3 文本"])
        before = source.read_bytes()
        completed, report = apply_json(source, "--all", "--output", output)
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertTrue(report["written"])
        self.assertEqual(source.read_bytes(), before)
        self.assertEqual(raw_texts(output), ["中文Python 3文本"])
        completed2, report2 = apply_json(output, "--all")
        self.assertEqual(completed2.returncode, 0, completed2.stderr)
        self.assertFalse(report2["would_change"])
        self.assertFalse(report2["written"])

    def test_same_path_output_with_no_changes_does_not_rewrite(self) -> None:
        path = self.dir / "same-path.docx"
        make_text_doc(path, ["中文English，无候选。"])
        before = path.read_bytes()
        completed, report = apply_json(path, "--all", "--output", path)
        self.assertEqual(completed.returncode, 0, completed.stderr)
        self.assertFalse(report["would_change"])
        self.assertFalse(report["written"])
        self.assertEqual(path.read_bytes(), before)

    def test_source_change_during_processing_refuses_to_write(self) -> None:
        path = self.dir / "changed-source.docx"
        make_text_doc(path, ["中文 Python 3"])
        doc = rs.WordDoc.load(path)
        models = doc.models()
        self.assertTrue(models)
        original = path.read_bytes()
        changed = original + b"external-writer-was-here"
        path.write_bytes(changed)
        with self.assertRaises(rs.DocxError) as context:
            doc.write_package(
                path,
                new_document_bytes=doc.serialize(),
                expected_text_nodes=doc.expected_text_nodes(),
            )
        self.assertIn("源文件", str(context.exception))
        self.assertEqual(path.read_bytes(), changed)

    def test_malformed_field_structure_fails_closed(self) -> None:
        path = self.dir / "unclosed-field.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph._p.append(field_run("begin"))
        paragraph.add_run("中文 Python 3")
        document.save(path)
        before = path.read_bytes()
        completed, payload = run_cli("apply", path, "--all", "--json")
        self.assertEqual(completed.returncode, 2)
        self.assertFalse(payload["ok"])
        self.assertIn("域", payload["error"])
        self.assertEqual(path.read_bytes(), before)

    def test_invalid_inputs_fail_closed(self) -> None:
        wrong_suffix = self.dir / "wrong.doc"
        wrong_suffix.write_bytes(b"not a docx")
        completed, payload = run_cli("apply", wrong_suffix, "--all", "--json")
        self.assertEqual(completed.returncode, 2)
        self.assertFalse(payload["ok"])
        self.assertIn(".docx", payload["error"])

        broken = self.dir / "broken.docx"
        broken.write_bytes(b"not a zip")
        completed, payload = run_cli("inspect", broken, "--json")
        self.assertEqual(completed.returncode, 2)
        self.assertFalse(payload["ok"])

        missing = self.dir / "missing.docx"
        completed, payload = run_cli("apply", missing, "--all", "--json")
        self.assertEqual(completed.returncode, 2)
        self.assertFalse(payload["ok"])

    def test_paragraph_and_range_bounds_are_checked(self) -> None:
        path = self.dir / "bounds.docx"
        make_text_doc(path, ["中文 Python 3"])
        completed, payload = run_cli("apply", path, "--paragraphs", "2", "--json")
        self.assertEqual(completed.returncode, 2)
        self.assertFalse(payload["ok"])
        completed, payload = run_cli("apply", path, "--ranges", "1:0-999", "--json")
        self.assertEqual(completed.returncode, 2)
        self.assertFalse(payload["ok"])
        self.assertEqual(raw_texts(path), ["中文 Python 3"])

    def test_inspect_is_read_only_and_uses_barrier_marker(self) -> None:
        path = self.dir / "inspect.docx"
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("标题 Python 3 ")
        simple = OxmlElement("w:fldSimple")
        simple.set(qn("w:instr"), " PAGE ")
        simple.append(raw_text_run(" 5 "))
        paragraph._p.append(simple)
        document.save(path)
        before = path.read_bytes()
        report = inspect_json(path)
        self.assertEqual(path.read_bytes(), before)
        self.assertEqual(report["paragraph_count"], 1)
        self.assertEqual(report["paragraphs"][0]["text"], "标题 Python 3 \ufffc")
        self.assertEqual(report["paragraphs"][0]["protected_fields"], 1)


def tearDownModule() -> None:
    try:
        TEST_TMP_ROOT.rmdir()
    except OSError:
        pass


if __name__ == "__main__":
    unittest.main(verbosity=2)
