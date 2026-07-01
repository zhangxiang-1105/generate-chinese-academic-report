#!/usr/bin/env python3
"""Perform deterministic structural checks on a Chinese academic report DOCX."""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

REQUIRED_SECTIONS = (
    "论文基本信息与总体概述",
    "核心问题与研究动机",
    "背景知识与核心术语",
    "逐章内容总结",
    "方法总体流程",
    "神经网络模块与机制详解",
    "损失函数与优化目标",
    "实验设置",
    "实验结果与分析",
    "主要创新点",
    "批判性评价",
    "两个潜在研究延伸方向",
    "总结",
    "核心术语表",
    "参考文献",
)


def xml_root(zf: zipfile.ZipFile, name: str) -> ET.Element | None:
    try:
        return ET.fromstring(zf.read(name))
    except KeyError:
        return None


def attr(element: ET.Element, name: str) -> str | None:
    return element.get(W + name)


def paragraph_text(p: ET.Element) -> str:
    return "".join(node.text or "" for node in p.iter(W + "t")).strip()


def inspect(path: Path) -> dict[str, object]:
    errors: list[str] = []
    warnings: list[str] = []
    facts: dict[str, object] = {}

    if not path.is_file():
        return {"ok": False, "errors": [f"文件不存在：{path}"], "warnings": [], "facts": {}}

    try:
        zf = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as exc:
        return {"ok": False, "errors": [f"不是有效 DOCX/ZIP：{exc}"], "warnings": [], "facts": {}}

    with zf:
        names = set(zf.namelist())
        for required in ("[Content_Types].xml", "word/document.xml", "word/styles.xml"):
            if required not in names:
                errors.append(f"缺少 DOCX 核心部件：{required}")

        document = xml_root(zf, "word/document.xml")
        if document is None:
            errors.append("无法读取 word/document.xml")
            return {"ok": False, "errors": errors, "warnings": warnings, "facts": facts}

        paragraphs = list(document.iter(W + "p"))
        texts = [paragraph_text(p) for p in paragraphs]
        full_text = "\n".join(texts)
        cjk_count = len(re.findall(r"[\u3400-\u4dbf\u4e00-\u9fff]", full_text))
        facts["cjk_characters_total"] = cjk_count
        facts["paragraphs"] = len(paragraphs)
        if cjk_count < 8000:
            warnings.append(f"文档总中文字符约 {cjk_count}，低于正文 8000 字要求；请按排除项重新核算")
        if cjk_count > 17000:
            warnings.append(f"文档总中文字符约 {cjk_count}，可能超过正文 15000 字要求；请按排除项重新核算")

        missing_sections = [title for title in REQUIRED_SECTIONS if title not in full_text]
        facts["missing_required_sections"] = missing_sections
        if missing_sections:
            errors.append("缺少固定章节：" + "、".join(missing_sections))

        heading_counts = {"1": 0, "2": 0, "3": 0}
        for p in paragraphs:
            pstyle = p.find(f"{W}pPr/{W}pStyle")
            if pstyle is None:
                continue
            value = attr(pstyle, "val") or ""
            normalized = value.lower().replace(" ", "")
            for level in heading_counts:
                if normalized in {f"heading{level}", level} or normalized.endswith(f"heading{level}"):
                    heading_counts[level] += 1
        facts["heading_style_counts"] = heading_counts
        if heading_counts["1"] == 0 or heading_counts["2"] == 0:
            errors.append("未检测到 Heading 1/Heading 2 内置标题样式")
        if heading_counts["3"] == 0:
            warnings.append("未检测到 Heading 3；请确认目录确实需要且已包含三级标题")

        field_text = " ".join(node.text or "" for node in document.iter(W + "instrText"))
        for node in document.iter(W + "fldSimple"):
            field_text += " " + (attr(node, "instr") or "")
        compact_fields = re.sub(r"\s+", " ", field_text).upper()
        facts["has_toc_field"] = "TOC " in compact_fields or compact_fields.startswith("TOC")
        if not facts["has_toc_field"]:
            errors.append("未检测到 Word 自动目录域")
        elif not re.search(r"TOC\s+.*(?:\\O|\\T).*1-3", compact_fields):
            warnings.append("检测到目录域，但无法确认其覆盖 1–3 级标题")

        sections = list(document.iter(W + "sectPr"))
        facts["section_count"] = len(sections)
        if not sections:
            errors.append("未检测到页面节设置")
        else:
            for index, section in enumerate(sections, 1):
                size = section.find(W + "pgSz")
                margin = section.find(W + "pgMar")
                if size is None:
                    errors.append(f"第 {index} 节缺少纸张尺寸")
                else:
                    width = int(attr(size, "w") or 0)
                    height = int(attr(size, "h") or 0)
                    if abs(width - 11906) > 120 or abs(height - 16838) > 120:
                        errors.append(f"第 {index} 节不是 A4 纵向：{width}×{height} twips")
                if margin is None:
                    errors.append(f"第 {index} 节缺少页边距")
                else:
                    expected = {"top": 1417, "bottom": 1417, "left": 1701, "right": 1417}
                    for side, wanted in expected.items():
                        actual = int(attr(margin, side) or 0)
                        if abs(actual - wanted) > 90:
                            errors.append(f"第 {index} 节 {side} 页边距为 {actual} twips，期望约 {wanted}")
            if len(sections) < 2 and sections[0].find(W + "titlePg") is None:
                warnings.append("未检测到分节或首页不同设置；请确认封面不显示页眉页码")

        settings = xml_root(zf, "word/settings.xml")
        update_fields = settings.find(W + "updateFields") if settings is not None else None
        if update_fields is None or (attr(update_fields, "val") or "true").lower() in {"false", "0", "off"}:
            warnings.append("未确认 Word 打开文档时自动更新目录和域")

        header_parts = [name for name in names if re.fullmatch(r"word/header\d+\.xml", name)]
        footer_parts = [name for name in names if re.fullmatch(r"word/footer\d+\.xml", name)]
        facts["header_parts"] = len(header_parts)
        facts["footer_parts"] = len(footer_parts)
        if not header_parts:
            errors.append("未检测到正文页眉部件")
        if not footer_parts:
            errors.append("未检测到页脚部件")
        else:
            footer_fields = ""
            for part in footer_parts:
                root = xml_root(zf, part)
                if root is not None:
                    footer_fields += " ".join(n.text or "" for n in root.iter(W + "instrText"))
                    footer_fields += " ".join(attr(n, "instr") or "" for n in root.iter(W + "fldSimple"))
            if "PAGE" not in footer_fields.upper():
                errors.append("页脚中未检测到自动 PAGE 页码域")

        rels = xml_root(zf, "word/_rels/document.xml.rels")
        external_images: list[str] = []
        if rels is not None:
            for rel in rels.findall(f"{{{REL_NS}}}Relationship"):
                rel_type = rel.get("Type", "")
                if rel_type.endswith("/image") and rel.get("TargetMode") == "External":
                    external_images.append(rel.get("Target", ""))
        facts["embedded_media_parts"] = len([name for name in names if name.startswith("word/media/")])
        if external_images:
            errors.append("存在未嵌入的外链图片：" + "、".join(external_images))

    return {"ok": not errors, "errors": errors, "warnings": warnings, "facts": facts}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path, help="报告 DOCX 路径")
    parser.add_argument("--json", action="store_true", help="仅输出 JSON")
    args = parser.parse_args()
    result = inspect(args.docx)

    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print("PASS" if result["ok"] else "FAIL")
        for message in result["errors"]:
            print(f"ERROR: {message}")
        for message in result["warnings"]:
            print(f"WARNING: {message}")
        print("FACTS: " + json.dumps(result["facts"], ensure_ascii=False))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
