#!/usr/bin/env python3
"""Safely remove prose spaces between Chinese and ASCII letters/digits in .docx.

Only ordinary ASCII spaces (U+0020) in the main Word body are candidates.
Tables, headers/footers, notes, comments, text boxes, fields, inline content
controls, tracked-change paragraphs, and non-HYPERLINK field results are left
untouched.
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import io
import json
import os
import posixpath
import re
import sys
import tempfile
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable, Sequence

from lxml import etree


BARRIER = "\uFFFC"
XML_NS = "http://www.w3.org/XML/1998/namespace"
TRACKED_CHANGE_TAGS = frozenset(
    {"ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange"}
)
INLINE_CONTAINERS = frozenset({"hyperlink", "smartTag", "customXml", "dir", "bdo"})
IGNORED_MARKUP = frozenset(
    {
        "pPr",
        "rPr",
        "bookmarkStart",
        "bookmarkEnd",
        "proofErr",
        "permStart",
        "permEnd",
        "lastRenderedPageBreak",
    }
)
KANA_RE = re.compile(r"[\u3040-\u30ff\u31f0-\u31ff\uff66-\uff9f]")
HANGUL_RE = re.compile(r"[\u1100-\u11ff\u3130-\u318f\uac00-\ud7af]")


class DocxError(Exception):
    """An input or safety error that should be shown to the user."""


def _has_han_character(text: str) -> bool:
    """Return whether text contains a Han ideograph (not Japanese kana)."""
    for char in text:
        codepoint = ord(char)
        if (
            0x3400 <= codepoint <= 0x4DBF
            or 0x4E00 <= codepoint <= 0x9FFF
            or 0xF900 <= codepoint <= 0xFAFF
            or 0x20000 <= codepoint <= 0x2EE5F
            or 0x2F800 <= codepoint <= 0x2FA1F
            or 0x30000 <= codepoint <= 0x323AF
            or 0x323B0 <= codepoint <= 0x3347F
        ):
            return True
    return False


def _is_han(char: str) -> bool:
    return len(char) == 1 and _has_han_character(char)


def _is_ascii_alnum(char: str) -> bool:
    return len(char) == 1 and char.isascii() and char.isalnum()


def _is_boundary(left: str, right: str) -> bool:
    return (_is_han(left) and _is_ascii_alnum(right)) or (
        _is_ascii_alnum(left) and _is_han(right)
    )


def _language_category(code: str) -> str | None:
    lowered = code.strip().lower()
    if not lowered:
        return None
    if lowered.startswith("zh"):
        return "zh"
    if lowered.startswith("ja"):
        return "ja"
    if lowered.startswith("ko"):
        return "ko"
    return "other"


def _is_foreign_language_code(code: str | None) -> bool:
    """Explicit ja/ko/non-English language: do not edit this run's spacing.

    English proofing tags are commonly attached to English terms inside Chinese
    prose, so en-* is deliberately treated as integrated text rather than as a
    foreign-language quarantine.
    """
    if not code:
        return False
    lowered = code.strip().lower()
    return bool(lowered) and not lowered.startswith("zh") and not lowered.startswith("en")


def _han_language_from_pair(
    east_code: str | None, value_code: str | None
) -> str:
    """Resolve the language relevant to Han characters from an rPr lang pair.

    English defaults (en-US etc.) are common placeholders in templates and do
    not prove that Chinese text is foreign; an explicit zh/ja/ko or a
    non-English language does. With no such signal, Han text is treated as
    Chinese per the skill's default.
    """
    for code in (east_code, value_code):
        category = _language_category(code or "")
        if category in {"zh", "ja", "ko"}:
            return category
        if category == "other" and _is_foreign_language_code(code):
            return "other"
    return "untagged"


def _is_hyperlink_instruction(instruction: str) -> bool:
    return re.match(r"(?is)^\s*HYPERLINK(?:\s|$)", instruction) is not None


def _render_context(units: Sequence["Unit"], start: int, end: int) -> str:
    left = max(0, start - 12)
    right = min(len(units), end + 12)
    return _display_text("".join(unit.ch for unit in units[left:right]))


def _display_text(text: str) -> str:
    return (
        text.replace(BARRIER, "⟦…⟧")
        .replace("\t", "⇥")
        .replace("\r", "↵")
        .replace("\n", "↵")
    )


def _preview(text: str, limit: int = 120) -> str:
    if len(text) <= limit:
        return text
    return text[: limit - 1] + "…"


@dataclass
class Unit:
    kind: str
    ch: str
    t: etree._Element | None = None
    t_index: int | None = None
    protected: bool = False
    reasons: list[str] = field(default_factory=list)

    def add_reason(self, reason: str) -> None:
        self.protected = True
        if reason not in self.reasons:
            self.reasons.append(reason)


@dataclass
class FieldFrame:
    kind: str
    instruction: str = ""
    separated: bool = False
    is_hyperlink: bool | None = None


@dataclass
class FieldTracker:
    stack: list[FieldFrame] = field(default_factory=list)

    def editable(self) -> bool:
        return all(frame.is_hyperlink is True for frame in self.stack)


@dataclass
class ParagraphModel:
    index: int
    element: etree._Element
    units: list[Unit]
    language: str
    tracked_changes: bool
    code_style: bool
    protected_fields: int
    inline_controls: int
    other_objects: int
    foreign_runs: int

    @property
    def text(self) -> str:
        return "".join(unit.ch for unit in self.units)

    @property
    def skip_reasons(self) -> list[str]:
        reasons: list[str] = []
        if self.tracked_changes:
            reasons.append("tracked_changes")
        if self.language != "zh":
            reasons.append("non_chinese_language")
        return reasons

    @property
    def state(self) -> str:
        if self.tracked_changes:
            return "tracked_changes"
        if self.language != "zh":
            return "non_chinese_language"
        if self.code_style:
            return "protected_code_style"
        return "eligible"


@dataclass
class StyleDef:
    name: str
    based_on: str | None
    east_lang: str | None
    value_lang: str | None


@dataclass
class Scope:
    kind: str
    paragraphs: set[int] = field(default_factory=set)
    ranges: dict[int, list[tuple[int, int]]] = field(default_factory=dict)

    def includes(self, paragraph: int) -> bool:
        if self.kind == "all":
            return True
        if self.kind == "paragraphs":
            return paragraph in self.paragraphs
        return paragraph in self.ranges


def _style_is_code_name(value: str) -> bool:
    value = unicodedata.normalize("NFKC", value or "")
    if any(token in value for token in ("代码", "源码", "源代码", "程式碼", "原始碼")):
        return True
    # Split names such as HTMLPreformatted, CodeChar and MacroText.
    tokens = re.findall(
        r"[A-Z]+(?=[A-Z][a-z])|[A-Z]?[a-z]+|[0-9]+|[\u3400-\u9fff]+", value
    )
    lowered = {token.lower() for token in tokens}
    return bool(lowered & {"code", "verbatim", "preformatted", "macro"})


def _xml_parser() -> etree.XMLParser:
    return etree.XMLParser(
        resolve_entities=False,
        no_network=True,
        load_dtd=False,
        recover=False,
        remove_comments=False,
        remove_pis=False,
        huge_tree=False,
    )


def _parse_xml(data: bytes, description: str) -> etree._Element:
    try:
        return etree.fromstring(data, _xml_parser())
    except etree.XMLSyntaxError as exc:
        raise DocxError(f"{description}不是有效的 XML：{exc}") from exc


def _clone_zipinfo(info: zipfile.ZipInfo) -> zipfile.ZipInfo:
    cloned = zipfile.ZipInfo(info.filename, date_time=info.date_time)
    cloned.compress_type = info.compress_type
    cloned.comment = info.comment
    cloned.extra = info.extra
    cloned.create_system = info.create_system
    cloned.create_version = info.create_version
    cloned.extract_version = info.extract_version
    cloned.internal_attr = info.internal_attr
    cloned.external_attr = info.external_attr
    return cloned


class WordDoc:
    """A loaded .docx package and the subset of paragraph analysis we need."""

    def __init__(
        self,
        path: Path,
        source_digest: str,
        main_part: str,
        root: etree._Element,
        styles_root: etree._Element | None,
    ) -> None:
        self.path = path
        self.source_digest = source_digest
        self.main_part = main_part
        self.root = root
        self.styles_root = styles_root
        match = re.match(r"^\{([^}]+)\}document$", root.tag)
        if match is None:
            raise DocxError("主文档部件不是 WordprocessingML 文档。")
        self.W = "{" + match.group(1) + "}"
        self.body = self.root.find(self.q("body"))
        if self.body is None:
            raise DocxError("主文档部件缺少 w:body。")
        self.style_defs: dict[str, StyleDef] = {}
        self._code_style_cache: dict[str, bool] = {}
        self.doc_default_east: str | None = None
        self.doc_default_value: str | None = None
        self.default_paragraph_style_id: str | None = None
        self.default_character_style_id: str | None = None
        self._load_style_defs()

    def q(self, local: str) -> str:
        return self.W + local

    def _load_style_defs(self) -> None:
        if self.styles_root is None:
            return
        doc_defaults = self.styles_root.find(self.q("docDefaults"))
        if doc_defaults is not None:
            r_pr_default = doc_defaults.find(self.q("rPrDefault"))
            if r_pr_default is not None:
                r_pr = r_pr_default.find(self.q("rPr"))
                self.doc_default_east, self.doc_default_value = self._lang_pair_from_rpr(
                    r_pr
                )
        for style in self.styles_root.findall(self.q("style")):
            style_id = style.get(self.q("styleId"))
            if not style_id:
                continue
            name = ""
            name_element = style.find(self.q("name"))
            if name_element is not None:
                name = name_element.get(self.q("val"), "")
            based_element = style.find(self.q("basedOn"))
            based = based_element.get(self.q("val")) if based_element is not None else None
            east_lang, value_lang = self._lang_pair_from_rpr(style.find(self.q("rPr")))
            self.style_defs[style_id] = StyleDef(
                name=name,
                based_on=based,
                east_lang=east_lang,
                value_lang=value_lang,
            )
            style_type = style.get(self.q("type"))
            default_flag = (style.get(self.q("default")) or "").strip().lower()
            if default_flag in {"1", "true", "on", "yes"}:
                if style_type == "paragraph" and self.default_paragraph_style_id is None:
                    self.default_paragraph_style_id = style_id
                elif style_type == "character" and self.default_character_style_id is None:
                    self.default_character_style_id = style_id

    def _lang_pair_from_rpr(
        self, r_pr: etree._Element | None
    ) -> tuple[str | None, str | None]:
        if r_pr is None:
            return None, None
        lang = r_pr.find(self.q("lang"))
        if lang is None:
            return None, None
        east = (lang.get(self.q("eastAsia")) or "").strip() or None
        value = (lang.get(self.q("val")) or "").strip() or None
        return east, value

    def _apply_lang_pair(
        self,
        pair: tuple[str | None, str | None],
        east: str | None,
        value: str | None,
    ) -> tuple[str | None, str | None]:
        return (east if east is not None else pair[0], value if value is not None else pair[1])

    def _style_lang(
        self,
        style_id: str | None,
        base: tuple[str | None, str | None],
    ) -> tuple[str | None, str | None]:
        """Apply a style and its basedOn ancestors, root-most first."""
        if not style_id:
            return base
        chain: list[StyleDef] = []
        seen: set[str] = set()
        current = style_id
        while current and current not in seen and current in self.style_defs:
            seen.add(current)
            style = self.style_defs[current]
            chain.append(style)
            current = style.based_on or ""
        result = base
        for style in reversed(chain):
            result = self._apply_lang_pair(result, style.east_lang, style.value_lang)
        return result

    def _paragraph_style_id(self, paragraph: etree._Element) -> str | None:
        p_pr = paragraph.find(self.q("pPr"))
        if p_pr is not None:
            p_style = p_pr.find(self.q("pStyle"))
            if p_style is not None:
                return p_style.get(self.q("val"))
        return self.default_paragraph_style_id

    def _paragraph_style_lang(
        self, paragraph: etree._Element
    ) -> tuple[str | None, str | None]:
        base = (self.doc_default_east, self.doc_default_value)
        return self._style_lang(self._paragraph_style_id(paragraph), base)

    def _run_lang_pair(
        self,
        run: etree._Element,
        paragraph_base: tuple[str | None, str | None],
    ) -> tuple[str | None, str | None]:
        r_pr = run.find(self.q("rPr"))
        result = paragraph_base
        style_id: str | None = None
        if r_pr is not None:
            style = r_pr.find(self.q("rStyle"))
            if style is not None:
                style_id = style.get(self.q("val"))
        if style_id is None:
            style_id = self.default_character_style_id
        result = self._style_lang(style_id, result)
        if r_pr is not None:
            east, value = self._lang_pair_from_rpr(r_pr)
            result = self._apply_lang_pair(result, east, value)
        return result

    def style_is_code(self, style_id: str | None) -> bool:
        if not style_id:
            return False
        if style_id in self._code_style_cache:
            return self._code_style_cache[style_id]
        original_id = style_id
        seen: set[str] = set()
        result = False
        current = style_id
        while current and current not in seen:
            seen.add(current)
            if current in self.style_defs:
                style = self.style_defs[current]
                name, based = style.name, style.based_on
            else:
                name, based = "", None
            if _style_is_code_name(name) or _style_is_code_name(current):
                result = True
                break
            current = based or ""
        self._code_style_cache[original_id] = result
        return result

    @classmethod
    def load(cls, path: Path) -> "WordDoc":
        path = Path(path)
        if not path.is_file():
            raise DocxError(f"找不到文件：{path}")
        if path.suffix.lower() != ".docx":
            suffix = path.suffix or "（无扩展名）"
            raise DocxError(f"只支持 .docx 文件，收到：{suffix}")
        try:
            source = path.read_bytes()
        except OSError as exc:
            raise DocxError(f"无法读取文件：{path}（{exc}）") from exc
        digest = hashlib.sha256(source).hexdigest()
        try:
            archive = zipfile.ZipFile(io.BytesIO(source))
        except (zipfile.BadZipFile, OSError) as exc:
            raise DocxError("文件不是可读取的 .docx（ZIP）包。") from exc
        with archive:
            names = archive.namelist()
            if len(names) != len(set(names)):
                raise DocxError("包内有重复条目，拒绝处理。")
            lower_names = {name.lower() for name in names}
            if any(name.endswith("vbaproject.bin") for name in lower_names):
                raise DocxError("这是带宏的 Word 包，不在支持范围内（仅支持普通 .docx）。")
            if any(name.startswith("_xmlsignatures/") for name in lower_names):
                raise DocxError("文档带数字签名；修改会让签名失效，已拒绝处理。")
            main_part = cls._find_main_part(archive)
            try:
                document_data = archive.read(main_part)
                styles_part = cls._find_styles_part(archive, main_part)
                styles_data = archive.read(styles_part) if styles_part else None
            except (KeyError, zipfile.BadZipFile, RuntimeError) as exc:
                raise DocxError(f"无法读取 Word 包内文件：{exc}") from exc
        root = _parse_xml(document_data, "主文档部件")
        styles_root = _parse_xml(styles_data, "样式部件") if styles_data is not None else None
        return cls(path, digest, main_part, root, styles_root)

    @staticmethod
    def _find_main_part(archive: zipfile.ZipFile) -> str:
        names = set(archive.namelist())
        if "_rels/.rels" in names:
            rels = _parse_xml(archive.read("_rels/.rels"), "包关系部件")
            for relationship in rels:
                if not str(relationship.tag).endswith("}Relationship") and etree.QName(
                    relationship
                ).localname != "Relationship":
                    continue
                if str(relationship.get("Type", "")).endswith("/officeDocument"):
                    target = posixpath.normpath(str(relationship.get("Target", "")).lstrip("/"))
                    if target in names:
                        return target
        if "word/document.xml" in names:
            return "word/document.xml"
        raise DocxError("包内没有找到 Word 主文档部件。")

    @staticmethod
    def _resolve_part_target(main_part: str, target: str) -> str:
        if target.startswith("/"):
            return posixpath.normpath(target.lstrip("/"))
        base = posixpath.dirname(main_part)
        return posixpath.normpath(posixpath.join(base, target))

    @classmethod
    def _find_styles_part(cls, archive: zipfile.ZipFile, main_part: str) -> str | None:
        names = set(archive.namelist())
        main_dir = posixpath.dirname(main_part)
        rels_part = posixpath.join(
            main_dir, "_rels", posixpath.basename(main_part) + ".rels"
        )
        if rels_part in names:
            rels = _parse_xml(archive.read(rels_part), "主文档关系部件")
            for relationship in rels:
                if str(relationship.get("Type", "")).endswith("/styles"):
                    target = cls._resolve_part_target(
                        main_part, str(relationship.get("Target", ""))
                    )
                    if target in names:
                        return target
        if "word/styles.xml" in names:
            return "word/styles.xml"
        return None

    def _has_tracked_changes(self, paragraph: etree._Element) -> bool:
        tags = {self.q(name) for name in TRACKED_CHANGE_TAGS}
        return any(element.tag in tags for element in paragraph.iter())

    def _paragraph_code_style(self, paragraph: etree._Element) -> bool:
        p_pr = paragraph.find(self.q("pPr"))
        style_id: str | None = None
        if p_pr is not None:
            style = p_pr.find(self.q("pStyle"))
            if style is not None:
                style_id = style.get(self.q("val"))
        if style_id is None:
            style_id = self.default_paragraph_style_id
        return self.style_is_code(style_id)

    def excluded_body_blocks(self) -> list[dict[str, Any]]:
        """Report block-level body containers whose paragraphs are not indexed."""
        result: list[dict[str, Any]] = []
        for child in self.body:
            tag = child.tag
            if not isinstance(tag, str):
                continue
            if tag in {self.q("p"), self.q("tbl"), self.q("sectPr")}:
                continue
            count = sum(1 for _ in child.iter(self.q("p")))
            if not count:
                continue
            result.append(
                {"kind": etree.QName(tag).localname, "paragraphs": count}
            )
        return result

    def models(self) -> list[ParagraphModel]:
        """Build paragraph models for direct main-body paragraphs only."""
        tracker = FieldTracker()
        models: list[ParagraphModel] = []
        number = 0
        for child in self.body:
            if child.tag != self.q("p"):
                continue
            number += 1
            builder = _ParagraphBuilder(self, child, number, tracker)
            models.append(builder.build())
        if tracker.stack:
            raise DocxError("文档域结构不完整（有字段未闭合），已拒绝处理；未改动文件。")
        return models

    def apply_removals(
        self,
        models: Sequence[ParagraphModel],
        removals_by_paragraph: dict[int, set[int]],
    ) -> None:
        """Mutate w:t nodes in memory. Nothing is written by this method."""
        by_element: dict[int, tuple[etree._Element, set[int]]] = {}
        for model in models:
            removed = removals_by_paragraph.get(model.index)
            if not removed:
                continue
            for index in removed:
                unit = model.units[index]
                if unit.kind != "char" or unit.t is None or unit.t_index is None:
                    raise DocxError("内部安全校验失败：准备删除的不是可编辑文本。")
                key = id(unit.t)
                if key not in by_element:
                    by_element[key] = (unit.t, set())
                by_element[key][1].add(unit.t_index)
        for element, indices in by_element.values():
            old = element.text or ""
            new = "".join(char for index, char in enumerate(old) if index not in indices)
            element.text = new
            if new[:1] in {" ", "\t", "\r", "\n"} or new[-1:] in {
                " ",
                "\t",
                "\r",
                "\n",
            }:
                element.set(f"{{{XML_NS}}}space", "preserve")

    def serialize(self) -> bytes:
        return etree.tostring(
            self.root,
            xml_declaration=True,
            encoding="UTF-8",
            standalone=True,
        )

    def expected_text_nodes(self) -> list[str]:
        return [element.text or "" for element in self.root.iter(self.q("t"))]

    def write_package(
        self,
        target: Path,
        *,
        new_document_bytes: bytes | None,
        expected_text_nodes: Sequence[str] | None = None,
    ) -> None:
        """Atomically write a package, preserving all other ZIP entries."""
        source = self.path
        try:
            current_bytes = source.read_bytes()
        except OSError as exc:
            raise DocxError(f"无法再次读取源文件：{exc}") from exc
        if hashlib.sha256(current_bytes).hexdigest() != self.source_digest:
            raise DocxError("源文件在处理期间被其它程序修改，已中止写入。请重新运行。")
        try:
            # Build from the same verified snapshot used for the digest check,
            # so every part comes from one consistent version of the package.
            archive = zipfile.ZipFile(io.BytesIO(current_bytes))
        except (zipfile.BadZipFile, OSError) as exc:
            raise DocxError(f"无法读取源文件：{exc}") from exc
        with archive:
            infos = archive.infolist()
            original_data = {info.filename: archive.read(info.filename) for info in infos}
            archive_comment = archive.comment

        target = Path(target)
        parent = target.parent if str(target.parent) else Path(".")
        if not parent.exists():
            raise DocxError(f"输出目录不存在：{parent}")
        if target.exists() and target.is_dir():
            raise DocxError(f"输出路径是一个目录：{target}")
        temp_name: str | None = None
        try:
            handle, temp_name = tempfile.mkstemp(
                prefix=f".{target.stem}.remove-spaces-", suffix=".tmp", dir=str(parent)
            )
            os.close(handle)
            with zipfile.ZipFile(temp_name, "w") as output_archive:
                output_archive.comment = archive_comment
                for info in infos:
                    data = original_data[info.filename]
                    if info.filename == self.main_part and new_document_bytes is not None:
                        data = new_document_bytes
                    output_archive.writestr(_clone_zipinfo(info), data)
            self._verify_written_package(
                Path(temp_name), original_data, new_document_bytes, expected_text_nodes
            )
            try:
                digest_before_replace = hashlib.sha256(source.read_bytes()).hexdigest()
            except OSError as exc:
                raise DocxError(f"替换前无法再次读取源文件：{exc}") from exc
            if digest_before_replace != self.source_digest:
                raise DocxError(
                    "源文件在写入前被其它程序修改，已中止替换；原文件未被覆盖。"
                )
            try:
                os.replace(temp_name, target)
                temp_name = None
            except PermissionError as exc:
                raise DocxError(
                    f"无法替换目标文件（可能正在 Word 中打开）：{target}"
                ) from exc
        finally:
            if temp_name is not None:
                try:
                    os.unlink(temp_name)
                except OSError:
                    pass

    def _verify_written_package(
        self,
        candidate: Path,
        original_data: dict[str, bytes],
        new_document_bytes: bytes | None,
        expected_text_nodes: Sequence[str] | None,
    ) -> None:
        try:
            with zipfile.ZipFile(candidate) as archive:
                if archive.testzip() is not None:
                    raise DocxError("写入后的 ZIP 完整性校验失败。")
                names = archive.namelist()
                if names != list(original_data.keys()):
                    raise DocxError("写入后的包条目顺序异常。")
                for name in names:
                    if name == self.main_part and new_document_bytes is not None:
                        if archive.read(name) != new_document_bytes:
                            raise DocxError("写入后的主文档与预期字节不一致。")
                    elif archive.read(name) != original_data[name]:
                        raise DocxError(f"写入后的非目标部件被意外改动：{name}")
                if new_document_bytes is not None:
                    parsed = _parse_xml(archive.read(self.main_part), "写入后的主文档")
                    actual = [
                        element.text or "" for element in parsed.iter(self.q("t"))
                    ]
                    if expected_text_nodes is not None and actual != list(expected_text_nodes):
                        raise DocxError("写入后的文本节点与预期不一致。")
        except (zipfile.BadZipFile, etree.XMLSyntaxError, KeyError) as exc:
            raise DocxError(f"写入后的包校验失败：{exc}") from exc


class _ParagraphBuilder:
    """Flatten one paragraph into visible text units plus safety barriers."""

    def __init__(
        self,
        doc: WordDoc,
        paragraph: etree._Element,
        index: int,
        tracker: FieldTracker,
    ) -> None:
        self.doc = doc
        self.W = doc.W
        self.paragraph = paragraph
        self.index = index
        self.tracker = tracker
        self.units: list[Unit] = []
        self.han_counts = {"zh": 0, "ja": 0, "ko": 0, "other": 0, "untagged": 0}
        self.has_kana = False
        self.has_hangul = False
        self.current_lang = "untagged"
        self.current_foreign_run = False
        self.current_foreign_category = "other"
        self._foreign_emitted = False
        self.foreign_runs = 0
        self.foreign_language_counts = {"ja": 0, "ko": 0, "other": 0}
        self.protected_fields = 0
        self._protected_field_counted = False
        self.inline_controls = 0
        self.other_objects = 0
        self.para_code = doc._paragraph_code_style(paragraph)
        self.tracked = doc._has_tracked_changes(paragraph)
        self.paragraph_lang_pair = doc._paragraph_style_lang(paragraph)

    def q(self, local: str) -> str:
        return self.W + local

    def add_barrier(self) -> None:
        if not self.units or self.units[-1].kind != "barrier":
            self.units.append(Unit("barrier", BARRIER))

    def _language(self) -> str:
        if self.has_kana:
            return "ja"
        if self.has_hangul:
            return "ko"
        non_zh = (
            self.han_counts["ja"]
            + self.han_counts["ko"]
            + self.han_counts["other"]
        )
        zh_count = self.han_counts["zh"] + self.han_counts["untagged"]
        # Any Han character in Chinese context keeps the paragraph Chinese;
        # explicitly foreign runs inside it are quarantined separately.
        if zh_count > 0:
            return "zh"
        if non_zh > 0:
            counts = {
                "ja": self.han_counts["ja"],
                "ko": self.han_counts["ko"],
                "other": self.han_counts["other"],
            }
            return max(counts, key=counts.get)
        if self.foreign_runs:
            counts = self.foreign_language_counts
            dominant = max(counts, key=counts.get)
            return dominant if counts[dominant] else "other"
        return "zh"

    def _run_style_is_code(self, run: etree._Element) -> bool:
        if self.para_code:
            return True
        r_pr = run.find(self.q("rPr"))
        if r_pr is None:
            return False
        style = r_pr.find(self.q("rStyle"))
        if style is None:
            return False
        return self.doc.style_is_code(style.get(self.q("val")))

    def _emit_text(self, text: str, element: etree._Element, code_style: bool) -> None:
        if KANA_RE.search(text):
            self.has_kana = True
        if HANGUL_RE.search(text):
            self.has_hangul = True
        for char in text:
            if _is_han(char):
                self.han_counts[self.current_lang] += 1
        if self.current_foreign_run:
            if text:
                self._foreign_emitted = True
                self.add_barrier()
            return
        if not self.tracker.editable():
            self._note_protected_field()
            self.add_barrier()
            return
        for char_index, char in enumerate(text):
            unit = Unit("char", char, element, char_index)
            if code_style:
                unit.add_reason("code_style")
            self.units.append(unit)

    def _note_protected_field(self) -> None:
        if not self._protected_field_counted:
            self.protected_fields = 1
            self._protected_field_counted = True

    def _append_instruction(self, text: str) -> None:
        if not self.tracker.stack or self.tracker.stack[-1].kind != "complex":
            raise DocxError(f"第 {self.index} 段含无法识别的域指令，已拒绝处理。")
        frame = self.tracker.stack[-1]
        if not frame.separated:
            frame.instruction += text

    def _field_char(self, element: etree._Element) -> None:
        char_type = element.get(self.q("fldCharType"))
        if char_type == "begin":
            self.tracker.stack.append(FieldFrame("complex"))
            return
        if not self.tracker.stack or self.tracker.stack[-1].kind != "complex":
            raise DocxError(f"第 {self.index} 段含不配对的域标记，已拒绝处理。")
        frame = self.tracker.stack[-1]
        if char_type == "separate":
            if frame.separated:
                return
            frame.separated = True
            frame.is_hyperlink = _is_hyperlink_instruction(frame.instruction)
            if not frame.is_hyperlink:
                self._note_protected_field()
                self.add_barrier()
            return
        if char_type == "end":
            self.tracker.stack.pop()
            return
        raise DocxError(f"第 {self.index} 段含未知的域标记类型，已拒绝处理。")

    def _simple_field(self, element: etree._Element) -> None:
        instruction = element.get(self.q("instr"), "")
        frame = FieldFrame(
            kind="simple",
            instruction=instruction,
            separated=True,
            is_hyperlink=_is_hyperlink_instruction(instruction),
        )
        self.tracker.stack.append(frame)
        if not frame.is_hyperlink:
            self._note_protected_field()
            self.add_barrier()
        self._walk_children(element, run_code=self.para_code)
        if not self.tracker.stack or self.tracker.stack[-1] is not frame:
            raise DocxError(f"第 {self.index} 段含不完整的内联域，已拒绝处理。")
        self.tracker.stack.pop()

    def _run(self, run: etree._Element) -> None:
        lang_pair = self.doc._run_lang_pair(run, self.paragraph_lang_pair)
        east_code, value_code = lang_pair
        self.current_lang = _han_language_from_pair(east_code, value_code)
        foreign_codes = [
            code
            for code in (east_code, value_code)
            if _is_foreign_language_code(code)
        ]
        if foreign_codes:
            categories = {_language_category(code) for code in foreign_codes}
            if "ja" in categories:
                self.current_foreign_category = "ja"
            elif "ko" in categories:
                self.current_foreign_category = "ko"
            else:
                self.current_foreign_category = "other"
            self.current_foreign_run = True
        else:
            self.current_foreign_run = False
        self._foreign_emitted = False
        run_code = self._run_style_is_code(run)
        for child in run:
            tag = child.tag
            local = etree.QName(tag).localname if isinstance(tag, str) else ""
            if tag in {self.q(name) for name in IGNORED_MARKUP}:
                continue
            if tag == self.q("t"):
                self._emit_text(child.text or "", child, run_code)
            elif tag == self.q("instrText"):
                self._append_instruction(child.text or "")
            elif tag == self.q("fldChar"):
                self._field_char(child)
            elif tag == self.q("tab"):
                self.add_barrier()
            elif local in {
                "br",
                "cr",
                "sym",
                "noBreakHyphen",
                "softHyphen",
                "footnoteReference",
                "endnoteReference",
                "commentReference",
                "pgNum",
                "ptab",
                "ruby",
                "drawing",
                "pict",
                "object",
                "AlternateContent",
            }:
                if local in {"drawing", "pict", "object", "AlternateContent"}:
                    self.other_objects += 1
                self.add_barrier()
            else:
                self.add_barrier()
        if self.current_foreign_run and self._foreign_emitted:
            self.foreign_runs += 1
            self.foreign_language_counts[self.current_foreign_category] += 1
            self.add_barrier()
        self.current_foreign_run = False

    def _walk_children(self, parent: etree._Element, run_code: bool) -> None:
        for child in parent:
            tag = child.tag
            if tag in {self.q(name) for name in IGNORED_MARKUP}:
                continue
            if tag == self.q("r"):
                self._run(child)
            elif tag == self.q("hyperlink") or tag in {
                self.q(name) for name in ("smartTag", "customXml", "dir", "bdo")
            }:
                self._walk_children(child, run_code=self.para_code)
            elif tag == self.q("fldSimple"):
                self._simple_field(child)
            elif tag == self.q("sdt"):
                self.inline_controls += 1
                self.add_barrier()
            elif tag in {self.q(name) for name in TRACKED_CHANGE_TAGS}:
                self.add_barrier()
            else:
                self.add_barrier()

    def build(self) -> ParagraphModel:
        self._walk_children(self.paragraph, run_code=self.para_code)
        return ParagraphModel(
            index=self.index,
            element=self.paragraph,
            units=self.units,
            language=self._language(),
            tracked_changes=self.tracked,
            code_style=self.para_code,
            protected_fields=self.protected_fields,
            inline_controls=self.inline_controls,
            other_objects=self.other_objects,
            foreign_runs=self.foreign_runs,
        )


def _protect_range(
    units: Sequence[Unit], start: int, end: int, reason: str
) -> None:
    for unit in units[start:end]:
        if unit.kind == "char":
            unit.add_reason(reason)


def _protect_text(
    models: Sequence[ParagraphModel],
    protect_literals: Sequence[str],
    protect_paragraphs: set[int],
) -> dict[str, int]:
    """Apply explicit and heuristic protections; return absolute literal counts."""
    found = {literal: 0 for literal in protect_literals}
    patterns = _auto_protectors()
    for model in models:
        surface = model.text
        units = model.units
        if model.index in protect_paragraphs:
            for unit in units:
                if unit.kind == "char":
                    unit.add_reason("protected_paragraph")
        for reason, pattern in patterns:
            for match in pattern.finditer(surface):
                if match.end() > match.start():
                    _protect_range(units, match.start(), match.end(), reason)
        for literal in protect_literals:
            start = 0
            while True:
                position = surface.find(literal, start)
                if position < 0:
                    break
                _protect_range(
                    units, position, position + len(literal), "protected_literal"
                )
                found[literal] += 1
                start = position + 1
    return found


_AUTO_PROTECTORS_CACHE: list[tuple[str, re.Pattern[str]]] | None = None


def _auto_protectors() -> list[tuple[str, re.Pattern[str]]]:
    global _AUTO_PROTECTORS_CACHE
    if _AUTO_PROTECTORS_CACHE is not None:
        return _AUTO_PROTECTORS_CACHE
    trailing = "，。；！？、）》】」』"
    url_class = rf"[^\s{BARRIER}<>\"'“”{trailing}]+"
    _AUTO_PROTECTORS_CACHE = [
        (
            "url",
            re.compile(rf"(?:https?|ftp)://{url_class}|www\.{url_class}", re.IGNORECASE),
        ),
        (
            "email",
            re.compile(
                r"(?<![A-Za-z0-9._%+\-])[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}"
            ),
        ),
        (
            "windows_path",
            re.compile(
                rf"(?<![A-Za-z0-9_])(?:[A-Za-z]:\\|\\\\){url_class}"
            ),
        ),
        (
            "placeholder",
            re.compile(
                rf"\{{\{{[^{{}}{BARRIER}]*\}}\}}|\$\{{[^{{}}{BARRIER}]*\}}|<%[^{BARRIER}]*?%>"
            ),
        ),
        ("inline_code_markers", re.compile(rf"`[^`{BARRIER}]+`")),
    ]
    return _AUTO_PROTECTORS_CACHE


def _candidate_runs(
    units: Sequence[Unit],
) -> Iterable[tuple[int, int, str, str]]:
    i = 0
    count = len(units)
    while i < count:
        unit = units[i]
        if unit.kind == "char" and unit.ch == " ":
            end = i + 1
            while (
                end < count
                and units[end].kind == "char"
                and units[end].ch == " "
            ):
                end += 1
            if i > 0 and end < count:
                left = units[i - 1]
                right = units[end]
                if (
                    left.kind == "char"
                    and right.kind == "char"
                    and _is_boundary(left.ch, right.ch)
                ):
                    yield i, end, left.ch, right.ch
            i = end
        else:
            i += 1


def parse_paragraph_spec(spec: str) -> set[int]:
    result: set[int] = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            raise DocxError("段落编号列表中有空项。")
        match = re.fullmatch(r"(\d+)(?:-(\d+))?", part)
        if match is None:
            raise DocxError(f"无法解析段落编号：{part!r}；示例：1,3-5。")
        start = int(match.group(1))
        end = int(match.group(2) or start)
        if start < 1 or end < start:
            raise DocxError(f"段落编号必须从 1 开始且范围递增：{part!r}。")
        result.update(range(start, end + 1))
    return result


def parse_ranges_spec(spec: str) -> dict[int, list[tuple[int, int]]]:
    result: dict[int, list[tuple[int, int]]] = {}
    for part in spec.split(","):
        part = part.strip()
        if not part:
            raise DocxError("--ranges 中有空项。")
        match = re.fullmatch(r"(\d+):(\d+)-(\d+)", part)
        if match is None:
            raise DocxError(
                f"无法解析范围：{part!r}；格式为 段落编号:起始-结束（结束不含）。"
            )
        paragraph, start, end = (int(value) for value in match.groups())
        if paragraph < 1 or start < 0 or end <= start:
            raise DocxError(f"范围无效：{part!r}。")
        result.setdefault(paragraph, []).append((start, end))
    return result


def _validate_and_parse_scope(
    args: argparse.Namespace, models: Sequence[ParagraphModel]
) -> Scope:
    count = len(models)
    if args.all:
        return Scope("all")
    if args.paragraphs is not None:
        selected = parse_paragraph_spec(args.paragraphs)
        invalid = sorted(index for index in selected if index < 1 or index > count)
        if invalid:
            raise DocxError(f"段落编号超出正文范围（共 {count} 段）：{invalid}")
        return Scope("paragraphs", paragraphs=selected)
    ranged = parse_ranges_spec(args.ranges)
    for paragraph, ranges in ranged.items():
        if paragraph < 1 or paragraph > count:
            raise DocxError(f"范围中的段落编号超出正文范围（共 {count} 段）：{paragraph}")
        length = len(models[paragraph - 1].text)
        for start, end in ranges:
            if end > length:
                raise DocxError(
                    f"范围 {paragraph}:{start}-{end} 超出该段可见文本长度 {length}。"
                )
    return Scope("ranges", ranges=ranged)


def _validate_protect_args(
    args: argparse.Namespace, models: Sequence[ParagraphModel]
) -> tuple[list[str], set[int]]:
    literals: list[str] = []
    for literal in args.protect or []:
        if not literal:
            raise DocxError("--protect 不能为空。")
        if BARRIER in literal:
            raise DocxError("--protect 不能包含 U+FFFC 占位符。")
        if literal not in literals:
            literals.append(literal)
    protected_paragraphs: set[int] = set()
    for spec in args.protect_paragraph or []:
        protected_paragraphs.update(parse_paragraph_spec(spec))
    invalid = sorted(
        index for index in protected_paragraphs if index < 1 or index > len(models)
    )
    if invalid:
        raise DocxError(f"--protect-paragraph 超出正文范围：{invalid}")
    return literals, protected_paragraphs


def inspect_file(path: str) -> dict[str, Any]:
    doc = WordDoc.load(Path(path))
    models = doc.models()
    excluded_blocks = doc.excluded_body_blocks()
    paragraphs = [
        {
            "index": model.index,
            "state": model.state,
            "language": model.language,
            "tracked_changes": model.tracked_changes,
            "code_style": model.code_style,
            "protected_fields": model.protected_fields,
            "inline_controls": model.inline_controls,
            "other_objects": model.other_objects,
            "foreign_runs": model.foreign_runs,
            "text": model.text,
        }
        for model in models
    ]
    return {
        "ok": True,
        "mode": "inspect",
        "file": str(doc.path.resolve()),
        "paragraph_count": len(models),
        "excluded_block_paragraphs": sum(
            item["paragraphs"] for item in excluded_blocks
        ),
        "excluded_blocks": excluded_blocks,
        "text_marker": (
            "text uses Python Unicode code-point offsets; U+FFFC is one-character "
            "placeholder for non-editable protected inline content"
        ),
        "paragraphs": paragraphs,
    }


def apply_file(
    path: str,
    *,
    all_paragraphs: bool,
    paragraphs: str | None,
    ranges: str | None,
    protect: Sequence[str],
    protect_paragraph: Sequence[str],
    dry_run: bool,
    output: str | None,
) -> dict[str, Any]:
    source = Path(path)
    target: Path | None = Path(output) if output else None
    if dry_run and target is not None:
        raise DocxError("--dry-run 不能与 --output 一起使用。")
    if target is not None and target.suffix.lower() != ".docx":
        raise DocxError("--output 也必须是 .docx 文件。")
    doc = WordDoc.load(source)
    models = doc.models()
    excluded_blocks = doc.excluded_body_blocks()
    args = argparse.Namespace(
        all=all_paragraphs, paragraphs=paragraphs, ranges=ranges
    )
    scope = _validate_and_parse_scope(args, models)
    literals, protected_paragraphs = _validate_protect_args(
        argparse.Namespace(protect=protect, protect_paragraph=protect_paragraph),
        models,
    )
    found_literals = _protect_text(models, literals, protected_paragraphs)

    removals_by_paragraph: dict[int, set[int]] = {}
    removed_boundaries: dict[int, int] = {}
    changes: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    skipped_paragraphs: list[dict[str, Any]] = []
    protected_structures: list[dict[str, Any]] = []
    selected_paragraphs = 0

    for model in models:
        if not scope.includes(model.index):
            continue
        selected_paragraphs += 1
        paragraph_skip_reasons = model.skip_reasons
        if paragraph_skip_reasons:
            item: dict[str, Any] = {
                "paragraph": model.index,
                "reasons": paragraph_skip_reasons,
            }
            if model.language != "zh":
                item["language"] = model.language
            skipped_paragraphs.append(item)
        if (
            model.protected_fields
            or model.inline_controls
            or model.other_objects
            or model.foreign_runs
        ):
            protected_structures.append(
                {
                    "paragraph": model.index,
                    "protected_fields": model.protected_fields,
                    "inline_controls": model.inline_controls,
                    "other_objects": model.other_objects,
                    "foreign_runs": model.foreign_runs,
                }
            )
        paragraph_removed: set[int] = set()
        boundaries = 0
        for start, end, left, right in _candidate_runs(model.units):
            fully_selected = True
            if scope.kind == "ranges":
                ranges_for_paragraph = scope.ranges.get(model.index, [])
                covered = [
                    any(range_start <= position < range_end for range_start, range_end in ranges_for_paragraph)
                    for position in range(start, end)
                ]
                if not any(covered):
                    continue
                fully_selected = all(covered)
            reasons: list[str] = list(paragraph_skip_reasons)
            if not fully_selected:
                reasons.append("partially_selected")
            for unit in model.units[start:end]:
                if unit.protected:
                    reasons.extend(unit.reasons)
            reasons = sorted(set(reasons))
            if reasons:
                skipped.append(
                    {
                        "paragraph": model.index,
                        "start": start,
                        "end": end,
                        "context": _render_context(model.units, start, end),
                        "reasons": reasons,
                    }
                )
                continue
            paragraph_removed.update(range(start, end))
            boundaries += 1
        if paragraph_removed:
            removals_by_paragraph[model.index] = paragraph_removed
            removed_boundaries[model.index] = boundaries
            after = "".join(
                unit.ch
                for index, unit in enumerate(model.units)
                if index not in paragraph_removed
            )
            changes.append(
                {
                    "paragraph": model.index,
                    "before": model.text,
                    "after": after,
                    "boundaries": boundaries,
                    "spaces": len(paragraph_removed),
                }
            )

    warnings: list[str] = []
    for literal, count in found_literals.items():
        if count == 0:
            warnings.append(f"--protect 指定的字面值未在正文中找到（未生效）：{literal!r}")
    if excluded_blocks:
        excluded_count = sum(item["paragraphs"] for item in excluded_blocks)
        warnings.append(
            f"另有 {excluded_count} 个段落位于块级内容控件或其它非直接正文结构中，"
            "本脚本未纳入处理。"
        )

    would_change = bool(changes)
    written = False
    destination = target if target is not None else source
    same_as_source = os.path.normcase(os.path.abspath(destination)) == os.path.normcase(
        os.path.abspath(source)
    )
    should_write = would_change or (target is not None and not same_as_source)
    if not dry_run and should_write:
        if would_change:
            doc.apply_removals(models, removals_by_paragraph)
            new_document_bytes = doc.serialize()
            expected_texts = doc.expected_text_nodes()
        else:
            new_document_bytes = None
            expected_texts = None
        doc.write_package(
            destination,
            new_document_bytes=new_document_bytes,
            expected_text_nodes=expected_texts,
        )
        written = True

    summary = {
        "selected_paragraphs": selected_paragraphs,
        "paragraphs_changed": len(changes),
        "boundaries_removed": sum(item["boundaries"] for item in changes),
        "spaces_removed": sum(item["spaces"] for item in changes),
        "boundaries_skipped": len(skipped),
        "paragraphs_skipped": len(skipped_paragraphs),
        "protected_structure_paragraphs": len(protected_structures),
        "excluded_block_paragraphs": sum(
            item["paragraphs"] for item in excluded_blocks
        ),
    }
    return {
        "ok": True,
        "mode": "dry-run" if dry_run else "apply",
        "file": str(source.resolve()),
        "excluded_blocks": excluded_blocks,
        "written": written,
        "would_change": would_change,
        "summary": summary,
        "changes": changes,
        "skipped": skipped,
        "skipped_paragraphs": skipped_paragraphs,
        "protected_structures": protected_structures,
        "warnings": warnings,
    }


def _print_json(payload: dict[str, Any]) -> None:
    print(json.dumps(payload, ensure_ascii=False, indent=2))


def _print_inspect(report: dict[str, Any]) -> None:
    print(f"文件：{report['file']}")
    print(f"正文段落：{report['paragraph_count']}（仅直接属于主正文的段落）")
    for paragraph in report["paragraphs"]:
        state = paragraph["state"]
        if state == "eligible":
            label = "可处理"
        elif state == "tracked_changes":
            label = "跳过：含修订"
        elif state == "non_chinese_language":
            label = f"跳过：非中文（{paragraph['language']}）"
        else:
            label = "跳过：代码样式"
        text = _preview(_display_text(paragraph["text"]))
        print(f"{paragraph['index']:>3} [{label}] {text}")
    if report["excluded_blocks"]:
        total = report["excluded_block_paragraphs"]
        kinds = "、".join(
            sorted({item["kind"] for item in report["excluded_blocks"]})
        )
        print(f"另有 {total} 个段落位于块级结构（{kinds}）中，未纳入处理。")
    print("提示：--ranges 的偏移按 --json 输出的 text 计；每个 ⟦…⟧ 对应一个 U+FFFC 占位符。")


def _print_apply(report: dict[str, Any]) -> None:
    prefix = "预览（未写入）" if report["mode"] == "dry-run" else "处理完成"
    print(f"{prefix}：{report['file']}")
    summary = report["summary"]
    if not report["would_change"]:
        print("没有发现需要删除的普通空格。")
    else:
        print(
            f"删除 {summary['boundaries_removed']} 处边界空格"
            f"（共 {summary['spaces_removed']} 个 U+0020），"
            f"涉及 {summary['paragraphs_changed']} 个正文段落。"
        )
    if report["mode"] == "apply":
        print("已写入文件。" if report["written"] else "文件无需改动，未重写。")
    else:
        print("以上为预览；未改动文件。")
    if report["skipped"]:
        print(f"跳过 {len(report['skipped'])} 处候选空格：")
        for item in report["skipped"]:
            reasons = ", ".join(item["reasons"])
            print(f"  第 {item['paragraph']} 段：{reasons}；…{item['context']}…")
    if report["skipped_paragraphs"]:
        items = ", ".join(
            f"第 {item['paragraph']} 段（{', '.join(item['reasons'])}）"
            for item in report["skipped_paragraphs"]
        )
        print(f"整段跳过：{items}")
    if report["protected_structures"]:
        print(
            "有 "
            f"{summary['protected_structure_paragraphs']} 个段落含受保护域/控件/对象/外语片段，内部文字未处理。"
        )
    if report["excluded_blocks"]:
        print(
            f"另有 {summary['excluded_block_paragraphs']} 个段落位于块级内容控件或其它非直接结构中，未纳入处理。"
        )
    for warning in report["warnings"]:
        print(f"警告：{warning}")


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "只处理 Word .docx 主正文中的普通空格：删除汉字与 ASCII 英文字母/数字"
            "直接相邻处的一个或多个 U+0020，保留格式与受保护内容。"
        )
    )
    subparsers = parser.add_subparsers(dest="command", required=True)
    inspect_parser = subparsers.add_parser(
        "inspect", help="列出正文段落编号、文本和跳过状态；不修改文件"
    )
    inspect_parser.add_argument("file", help="要检查的 .docx")
    inspect_parser.add_argument("--json", action="store_true", help="输出 JSON")
    apply_parser = subparsers.add_parser(
        "apply", help="仅对明确指定的正文范围执行清理"
    )
    apply_parser.add_argument("file", help="要处理的 .docx")
    scope = apply_parser.add_mutually_exclusive_group(required=True)
    scope.add_argument(
        "--all", action="store_true", help="全文正文（只用于新生成的文档或明确要求整篇清理）"
    )
    scope.add_argument(
        "--paragraphs", help="只处理这些整段正文：如 2,5-7（1 起编号）"
    )
    scope.add_argument(
        "--ranges",
        help="只处理这些文本范围：如 2:10-24,2:40-45（段号从 1 起，字符偏移从 0 起、结束不含）",
    )
    apply_parser.add_argument(
        "--protect",
        action="append",
        default=[],
        metavar="LITERAL",
        help="要保护的字面文本；可重复或写 --protect=LITERAL",
    )
    apply_parser.add_argument(
        "--protect-paragraph",
        action="append",
        default=[],
        metavar="SPEC",
        help="整段保护，如 4 或 7-9；可重复",
    )
    apply_parser.add_argument(
        "--dry-run", action="store_true", help="仅预览候选改动，不写文件"
    )
    apply_parser.add_argument(
        "--output", metavar="PATH", help="写到新的 .docx，保留输入文件不变"
    )
    apply_parser.add_argument("--json", action="store_true", help="输出 JSON")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    parser = _build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "inspect":
            report = inspect_file(args.file)
            if args.json:
                _print_json(report)
            else:
                _print_inspect(report)
            return 0
        report = apply_file(
            args.file,
            all_paragraphs=args.all,
            paragraphs=args.paragraphs,
            ranges=args.ranges,
            protect=args.protect,
            protect_paragraph=args.protect_paragraph,
            dry_run=args.dry_run,
            output=args.output,
        )
        if args.json:
            _print_json(report)
        else:
            _print_apply(report)
        return 0
    except (DocxError, ValueError, OSError, zipfile.BadZipFile) as exc:
        if getattr(args, "json", False):
            _print_json({"ok": False, "error": str(exc)})
        else:
            print(f"错误：{exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
