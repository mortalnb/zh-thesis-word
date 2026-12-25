#!/usr/bin/env python3
"""Zero-traffic local .docx auditor for Chinese degree theses (stdlib only).

Parses OOXML directly via zipfile + xml.etree so users can inspect structure,
comments, long Chinese sentences, defensive phrasing, caption/reference counts,
and embedded OLE formula objects without uploading the whole .docx to a model.
"""

from __future__ import annotations

import argparse
import json
import re
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET


NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "o": "urn:schemas-microsoft-com:office:office",
    "v": "urn:schemas-microsoft-com:vml",
}

W_TAG = f"{{{NS['w']}}}"
O_TAG = f"{{{NS['o']}}}"
V_TAG = f"{{{NS['v']}}}"

DEFENSIVE_PATTERNS = [
    ("可能无法", "过度防御/犹豫表述，建议改为客观陈述条件或移至待核清单"),
    ("就可能", "过度防御/犹豫表述，建议核实是否确有必要"),
    ("在满足", "检查是否存在“在满足……的前提下假定……”式绕口免责句"),
    ("精准分离", "偏浮夸修饰词，建议改为“分类展开”或“准确区分”"),
    ("严格核验", "偏浮夸修饰词，建议改为“核验”或“验证”"),
    ("保持充足裕度", "偏浮夸修饰词，建议用具体指标或“处于允许范围内”"),
    ("完美解决", "偏自夸表述，建议改为“有效改善”或定量结论"),
]

MECHANICAL_TRANSITIONS = [
    "由式",
    "进一步地",
    "值得注意的是",
    "此外",
    "综上所述",
]

CAPTION_FIG_RE = re.compile(r"^\s*图\s*\d+(?:\.\d+)*")
CAPTION_TAB_RE = re.compile(r"^\s*表\s*\d+(?:\.\d+)*")
REF_FIG_RE = re.compile(r"图\s*\d+(?:\.\d+)*")
REF_TAB_RE = re.compile(r"表\s*\d+(?:\.\d+)*")
REF_EQ_RE = re.compile(r"式\s*[(（]\s*\d+(?:\.\d+)*\s*[)）]")
SENTENCE_SPLIT_RE = re.compile(r"[。！？；;]+")
STYLE_PT_RE = re.compile(r"(width|height)\s*:\s*([0-9.]+)\s*(pt|in|cm)", re.I)


def _to_pt(value: str, unit: str) -> float:
    num = float(value)
    unit_low = unit.lower()
    if unit_low == "pt":
        return num
    if unit_low == "in":
        return num * 72.0
    if unit_low == "cm":
        return num * 28.3464567
    return num


def _paragraph_text(p_elem: ET.Element) -> str:
    return "".join(t.text or "" for t in p_elem.findall(f".//{W_TAG}t")).strip()


def _parse_style_dims(style_str: str) -> tuple[float | None, float | None]:
    width_pt: float | None = None
    height_pt: float | None = None
    for match in STYLE_PT_RE.finditer(style_str):
        prop, val, unit = match.groups()
        pt = _to_pt(val, unit)
        if prop.lower() == "width":
            width_pt = pt
        elif prop.lower() == "height":
            height_pt = pt
    return width_pt, height_pt


def _count_comments(zf: zipfile.ZipFile) -> int:
    if "word/comments.xml" not in zf.namelist():
        return 0
    root = ET.fromstring(zf.read("word/comments.xml"))
    return len(root.findall(f"{W_TAG}comment"))


def _inspect_ole_objects(root: ET.Element) -> dict[str, Any]:
    prog_counts: Counter[str] = Counter()
    oversized: list[dict[str, Any]] = []
    total = 0

    for obj in root.findall(f".//{W_TAG}object"):
        ole = obj.find(f"{O_TAG}OLEObject")
        if ole is None:
            continue
        total += 1
        prog_id = ole.attrib.get("ProgID", "Unknown")
        prog_counts[prog_id] += 1

        shape = obj.find(f"{V_TAG}shape")
        if shape is not None:
            w_pt, h_pt = _parse_style_dims(shape.attrib.get("style", ""))
            if (h_pt is not None and h_pt > 65.0) or (w_pt is not None and w_pt > 400.0):
                oversized.append(
                    {
                        "prog_id": prog_id,
                        "width_pt": round(w_pt, 1) if w_pt is not None else None,
                        "height_pt": round(h_pt, 1) if h_pt is not None else None,
                    }
                )

    return {
        "total": total,
        "by_prog_id": dict(prog_counts),
        "oversized_count": len(oversized),
        "oversized_samples": oversized[:10],
    }


def _count_omml(root: ET.Element) -> int:
    omml_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    return len(root.findall(f".//{{{omml_ns}}}oMath"))


def audit_docx(docx_path: Path, max_sentence_len: int = 95, max_hits: int = 12) -> dict[str, Any]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/document.xml" not in zf.namelist():
            raise ValueError("不是有效的 .docx 文件（缺少 word/document.xml）")
        doc_root = ET.fromstring(zf.read("word/document.xml"))
        comment_count = _count_comments(zf)

    paragraphs: list[str] = []
    for p in doc_root.findall(f".//{W_TAG}p"):
        text = _paragraph_text(p)
        if text:
            paragraphs.append(text)

    fig_captions: list[str] = []
    tab_captions: list[str] = []
    fig_refs: set[str] = set()
    tab_refs: set[str] = set()
    eq_refs: set[str] = set()
    long_sentences: list[dict[str, Any]] = []
    defensive_hits: list[dict[str, Any]] = []
    transition_counts: Counter[str] = Counter()

    for idx, text in enumerate(paragraphs, start=1):
        if CAPTION_FIG_RE.match(text):
            fig_captions.append(text[:40])
        elif CAPTION_TAB_RE.match(text):
            tab_captions.append(text[:40])
        else:
            fig_refs.update(re.sub(r"\s+", "", m) for m in REF_FIG_RE.findall(text))
            tab_refs.update(re.sub(r"\s+", "", m) for m in REF_TAB_RE.findall(text))
            eq_refs.update(re.sub(r"\s+", "", m) for m in REF_EQ_RE.findall(text))

        for sent in SENTENCE_SPLIT_RE.split(text):
            s = sent.strip()
            cjk_len = len(re.findall(r"[\u4e00-\u9fff]", s))
            if cjk_len > max_sentence_len and len(long_sentences) < max_hits:
                long_sentences.append(
                    {
                        "paragraph": idx,
                        "cjk_chars": cjk_len,
                        "snippet": s[:60] + ("..." if len(s) > 60 else ""),
                    }
                )

        for phrase, reason in DEFENSIVE_PATTERNS:
            if phrase in text and len(defensive_hits) < max_hits:
                defensive_hits.append(
                    {
                        "paragraph": idx,
                        "phrase": phrase,
                        "reason": reason,
                        "snippet": text[:60] + ("..." if len(text) > 60 else ""),
                    }
                )

        for word in MECHANICAL_TRANSITIONS:
            count = text.count(word)
            if count:
                transition_counts[word] += count

    total_cjk = sum(len(re.findall(r"[\u4e00-\u9fff]", p)) for p in paragraphs)
    ole_summary = _inspect_ole_objects(doc_root)
    omml_count = _count_omml(doc_root)

    return {
        "file": docx_path.name,
        "paragraphs": len(paragraphs),
        "cjk_chars": total_cjk,
        "comments": comment_count,
        "captions": {"figures": len(fig_captions), "tables": len(tab_captions)},
        "references": {
            "unique_figures": len(fig_refs),
            "unique_tables": len(tab_refs),
            "unique_equations": len(eq_refs),
        },
        "equations": {
            "omml_count": omml_count,
            "ole": ole_summary,
        },
        "style": {
            "long_sentence_threshold": max_sentence_len,
            "long_sentences": long_sentences,
            "defensive_hits": defensive_hits,
            "transition_counts": dict(transition_counts),
        },
    }


def format_markdown(report: dict[str, Any]) -> str:
    ole = report["equations"]["ole"]
    lines = [
        f"## 本地体检报告：`{report['file']}`",
        "",
        f"- 有效段落：{report['paragraphs']} | 中文字符：约 {report['cjk_chars']}",
        f"- 遗留批注：**{report['comments']}** 条",
        f"- 题注统计：图 {report['captions']['figures']} / 表 {report['captions']['tables']}",
        f"- 正文去重引用：图 {report['references']['unique_figures']} / 表 {report['references']['unique_tables']} / 式 {report['references']['unique_equations']}",
        f"- 公式对象：OMML {report['equations']['omml_count']} | OLE {ole['total']}（疑似超尺寸 {ole['oversized_count']}）",
    ]
    if ole["by_prog_id"]:
        prog_str = ", ".join(f"{k}: {v}" for k, v in ole["by_prog_id"].items())
        lines.append(f"  - OLE 类型分布：{prog_str}")

    long_s = report["style"]["long_sentences"]
    lines.append("")
    lines.append(f"### 超长中文句（> {report['style']['long_sentence_threshold']} 字，展示前 {len(long_s)} 条）")
    if long_s:
        for item in long_s:
            lines.append(f"- 第 {item['paragraph']} 段（{item['cjk_chars']} 字）：{item['snippet']}")
    else:
        lines.append("- 无")

    hits = report["style"]["defensive_hits"]
    lines.append("")
    lines.append(f"### 防御腔 / 浮夸词命中（展示前 {len(hits)} 条）")
    if hits:
        for item in hits:
            lines.append(f"- 第 {item['paragraph']} 段 `{item['phrase']}`：{item['reason']}（{item['snippet']}）")
    else:
        lines.append("- 无")

    trans = report["style"]["transition_counts"]
    if trans:
        trans_str = "，".join(f"`{k}`×{v}" for k, v in trans.items())
        lines.append("")
        lines.append(f"### 常见连接词频次\n- {trans_str}")

    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="零流量本地 .docx 论文体检脚本")
    parser.add_argument("docx", help="目标 .docx 文件路径")
    parser.add_argument("--format", choices=("md", "json"), default="md", help="输出格式")
    parser.add_argument("--max-sentence-len", type=int, default=95, help="超长中文句阈值（默认 95）")
    parser.add_argument("--out", help="可选：将结果写入指定文件")
    args = parser.parse_args(argv)

    docx_path = Path(args.docx)
    if not docx_path.exists():
        raise SystemExit(f"找不到文件：{docx_path}")

    report = audit_docx(docx_path, max_sentence_len=args.max_sentence_len)
    output = json.dumps(report, ensure_ascii=False, indent=2) if args.format == "json" else format_markdown(report)

    if args.out:
        out_path = Path(args.out)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(output, encoding="utf-8")
        print(f"报告已写入：{out_path}")
    else:
        print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
