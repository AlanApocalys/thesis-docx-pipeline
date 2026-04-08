#!/usr/bin/env python3
from __future__ import annotations

import argparse
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from docx import Document


NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
W_ID = "{%s}id" % NS["w"]


def collect_anchor_text(document_root: ET.Element) -> dict[str, str]:
    anchors: dict[str, list[str]] = defaultdict(list)
    active_ids: list[str] = []

    for elem in document_root.iter():
        tag = elem.tag.split("}")[-1]
        if tag == "commentRangeStart":
            cid = elem.attrib.get(W_ID)
            if cid:
                active_ids.append(cid)
        elif tag == "commentRangeEnd":
            cid = elem.attrib.get(W_ID)
            if cid and cid in active_ids:
                active_ids.remove(cid)
        elif tag == "t" and active_ids:
            text = elem.text or ""
            for cid in active_ids:
                anchors[cid].append(text)

    return {cid: "".join(parts).strip() for cid, parts in anchors.items()}


def extract_comments(template_path: Path) -> list[dict[str, str]]:
    with ZipFile(template_path) as zf:
        comments_xml = ET.fromstring(zf.read("word/comments.xml"))
        document_xml = ET.fromstring(zf.read("word/document.xml"))

    anchors = collect_anchor_text(document_xml)
    results: list[dict[str, str]] = []

    for comment in comments_xml.findall("w:comment", NS):
        cid = comment.attrib.get(W_ID, "")
        text = "".join(t.text or "" for t in comment.findall(".//w:t", NS)).strip()
        author = comment.attrib.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}author", "")
        date = comment.attrib.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}date", "")
        results.append(
            {
                "id": cid,
                "anchor": anchors.get(cid, ""),
                "text": text,
                "author": author,
                "date": date,
            }
        )

    return results


def extract_heading_numbering_examples(template_path: Path, comments: list[dict[str, str]]) -> list[dict[str, str]]:
    doc = Document(str(template_path))
    examples: list[dict[str, str]] = []
    seen_levels: set[int] = set()

    patterns: list[tuple[int, re.Pattern[str], str]] = [
        (1, re.compile(r"^第\s*\d+\s*章\s{1,}\S+"), "第X章  标题"),
        (2, re.compile(r"^\d+\.\d+\s{1,}\S+"), "X.X  标题"),
        (3, re.compile(r"^\d+\.\d+\.\d+\s{1,}\S+"), "X.X.X  标题"),
        (4, re.compile(r"^[（(]\d+[）)]\s+\S+"), "(X) 标题"),
        (6, re.compile(r"^\d+\)\s+\S+"), "X) 标题"),
    ]

    comment_priority = [
        (1, "一级标题", "第X章  标题"),
        (2, "二级标题", "X.X  标题"),
        (3, "三级标题", "X.X.X  标题"),
        (4, "四级标题", "(X) 标题"),
        (5, "五级标题", "X) 标题"),
        (6, "六级标题", "① 标题"),
    ]

    # 优先使用各级标题批注自身锚定的示例文本，这是最可靠的来源。
    for level, keyword, normalized in comment_priority:
        for comment in comments:
            anchor = comment["anchor"].strip()
            if keyword in comment["text"] and anchor:
                examples.append(
                    {
                        "level": str(level),
                        "example": anchor,
                        "normalized": normalized,
                        "source": "comment-anchor",
                    }
                )
                seen_levels.add(level)
                break

    for para in doc.paragraphs:
        text = para.text.strip()
        style_name = para.style.name if para.style else ""
        if not text:
            continue
        if "\t" in text or style_name.lower().startswith("toc"):
            continue
        for level, pattern, normalized in patterns:
            if level in seen_levels:
                continue
            if pattern.match(text):
                examples.append(
                    {
                        "level": str(level),
                        "example": text,
                        "normalized": normalized,
                        "source": "document-fallback",
                    }
                )
                seen_levels.add(level)
                break

    return examples


def render_markdown(template_path: Path, comments: list[dict[str, str]], heading_examples: list[dict[str, str]]) -> str:
    lines: list[str] = []
    lines.append("# 格式要求说明\n\n")
    lines.append(f"> 从 {template_path.name} 的批注中逐条提取，要求一条不落全部保留\n\n")
    lines.append("> 同时从模板正文示例中提取各级标题编号样式，避免只靠批注遗漏编号规则\n\n")
    lines.append(f"> 提取时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")

    if heading_examples:
        lines.append("## 各级标题编号样式示例\n\n")
        lines.append("> 以下内容直接从模板正文示例中识别，用于补充批注里未明确写出的编号形式。\n\n")
        for item in heading_examples:
            source_note = "批注锚点" if item.get("source") == "comment-anchor" else "正文回退识别"
            lines.append(
                f"- {item['level']}级标题编号：示例 `{item['example']}`；建议归纳为 `{item['normalized']}`；来源：{source_note}\n"
            )
        lines.append("\n")

    lines.append(f"## 批注总数\n\n{len(comments)}\n\n")
    lines.append("## 批注明细\n\n")

    for idx, comment in enumerate(comments, start=1):
        lines.append(f"### 批注 {idx}\n\n")
        if comment["anchor"]:
            lines.append(f"- 定位文本：{comment['anchor']}\n")
        if comment["author"]:
            lines.append(f"- 批注人：{comment['author']}\n")
        if comment["date"]:
            lines.append(f"- 批注时间：{comment['date']}\n")
        lines.append(f"- 要求：{comment['text']}\n\n")

    return "".join(lines)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Extract all formatting requirements from Word comments.")
    parser.add_argument("--template", "-t", required=True, help="Path to the format template .docx")
    parser.add_argument("--output", "-o", required=True, help="Output markdown file path")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    template_path = Path(args.template).resolve()
    output_path = Path(args.output).resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    comments = extract_comments(template_path)
    heading_examples = extract_heading_numbering_examples(template_path, comments)
    output_path.write_text(render_markdown(template_path, comments, heading_examples), encoding="utf-8")
    print(output_path)
    print(f"comments={len(comments)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
