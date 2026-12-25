#!/usr/bin/env python3
"""Extract Word/WPS comments with surrounding paragraph context (stdlib only)."""

from __future__ import annotations

import argparse
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def _extract_text(elem: ET.Element) -> str:
    return "".join(t.text or "" for t in elem.findall(f".//{W}t")).strip()


def extract_comments(docx_path: Path) -> list[dict[str, str]]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/comments.xml" not in zf.namelist():
            return []
        comments_root = ET.fromstring(zf.read("word/comments.xml"))
        doc_root = ET.fromstring(zf.read("word/document.xml")) if "word/document.xml" in zf.namelist() else None

    context_map: dict[str, str] = {}
    if doc_root is not None:
        for p in doc_root.findall(f".//{W}p"):
            text = _extract_text(p)
            if not text:
                continue
            for ref in p.findall(f".//{W}commentReference"):
                cid = ref.attrib.get(f"{W}id")
                if cid is not None and cid not in context_map:
                    context_map[cid] = text[:100] + ("..." if len(text) > 100 else "")

    items: list[dict[str, str]] = []
    for c in comments_root.findall(f"{W}comment"):
        cid = c.attrib.get(f"{W}id", "")
        items.append(
            {
                "id": cid,
                "author": c.attrib.get(f"{W}author", "Unknown"),
                "date": c.attrib.get(f"{W}date", ""),
                "text": _extract_text(c),
                "context": context_map.get(cid, ""),
            }
        )
    return items


def format_markdown(docx_name: str, items: list[dict[str, str]]) -> str:
    lines = [f"## 批注清单：`{docx_name}`（共 {len(items)} 条）", ""]
    if not items:
        lines.append("- 未检测到批注。")
        return "\n".join(lines)
    for item in items:
        meta = f"#{item['id']} | {item['author']}"
        if item["date"]:
            meta += f" | {item['date']}"
        lines.append(f"### {meta}")
        lines.append(f"- **批注**：{item['text']}")
        if item["context"]:
            lines.append(f"- **上下文**：{item['context']}")
        lines.append("")
    return "\n".join(lines).rstrip()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="从 .docx 提取批注及上下文（零流量）")
    parser.add_argument("docx", help="目标 .docx 文件路径")
    parser.add_argument("--out", help="可选：写入 Markdown 文件路径")
    args = parser.parse_args(argv)

    docx_path = Path(args.docx)
    if not docx_path.exists():
        raise SystemExit(f"找不到文件：{docx_path}")

    items = extract_comments(docx_path)
    output = format_markdown(docx_path.name, items)
    if args.out:
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(output, encoding="utf-8")
        print(f"批注清单已写入：{out_path}")
    else:
        print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
