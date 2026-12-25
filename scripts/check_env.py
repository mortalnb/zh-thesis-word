#!/usr/bin/env python3
"""Local environment probe for zh-thesis-word (stdlib only, read-only).

Detects Python version, optional packages, Microsoft Word / WPS Office,
formula plugins (AxMath / MathType), and Zotero, then caches a compact JSON
profile under .work/env_profile.json.
"""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import platform
import shutil
import sys
from pathlib import Path
from typing import Any


OPTIONAL_PACKAGES = [
    ("docx", "python-docx"),
    ("lxml", "lxml"),
    ("win32com", "pywin32"),
    ("fitz", "pymupdf"),
]


def has_module(module_name: str) -> bool:
    return importlib.util.find_spec(module_name) is not None


def _win_reg_has_progid(progid: str) -> bool:
    if platform.system() != "Windows":
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid):
            return True
    except OSError:
        return False


def _win_reg_search_display_name(keywords: tuple[str, ...]) -> list[str]:
    if platform.system() != "Windows":
        return []
    try:
        import winreg
    except ImportError:
        return []

    found: set[str] = set()
    roots = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
    ]
    lowered = tuple(k.lower() for k in keywords)
    for hive, subkey in roots:
        try:
            with winreg.OpenKey(hive, subkey) as key:
                count = winreg.QueryInfoKey(key)[0]
                for idx in range(count):
                    try:
                        child_name = winreg.EnumKey(key, idx)
                        with winreg.OpenKey(key, child_name) as child:
                            display, _ = winreg.QueryValueEx(child, "DisplayName")
                    except OSError:
                        continue
                    if isinstance(display, str):
                        disp_low = display.lower()
                        if any(k in disp_low for k in lowered):
                            found.add(display.strip())
        except OSError:
            continue
    return sorted(found)


def _find_app_paths(candidates: list[str]) -> bool:
    return any(Path(p).exists() for p in candidates)


def detect_editors() -> dict[str, Any]:
    system = platform.system()
    word_com = _win_reg_has_progid("Word.Application")
    wps_com = _win_reg_has_progid("KWPS.Application") or _win_reg_has_progid("wps.Application")

    word_app = False
    wps_app = False
    if system == "Windows":
        word_hits = _win_reg_search_display_name(("microsoft word", "microsoft 365", "microsoft office"))
        wps_hits = _win_reg_search_display_name(("wps office",))
        word_app = word_com or bool(word_hits) or bool(shutil.which("WINWORD.EXE"))
        wps_app = wps_com or bool(wps_hits) or bool(shutil.which("wps.exe"))
    elif system == "Darwin":
        word_app = _find_app_paths(["/Applications/Microsoft Word.app"])
        wps_app = _find_app_paths(["/Applications/wpsoffice.app"])
    else:
        wps_app = bool(shutil.which("wps"))

    libreoffice = bool(shutil.which("soffice") or shutil.which("libreoffice"))
    return {
        "ms_word": {"installed": word_app, "com_available": word_com},
        "wps": {"installed": wps_app, "com_available": wps_com},
        "libreoffice": {"installed": libreoffice},
    }


def detect_plugins() -> dict[str, Any]:
    system = platform.system()
    axmath = False
    mathtype = False
    zotero = False

    if system == "Windows":
        local_app = os.environ.get("LOCALAPPDATA", "")
        prog_files = os.environ.get("ProgramFiles", r"C:\Program Files")
        prog_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")

        axmath = (
            bool(_win_reg_search_display_name(("axmath",)))
            or _win_reg_has_progid("Equation.AxMath")
            or _find_app_paths([
                os.path.join(prog_x86, "AxMath", "AxMath.exe"),
                os.path.join(prog_files, "AxMath", "AxMath.exe"),
            ])
        )
        mathtype = (
            bool(_win_reg_search_display_name(("mathtype",)))
            or _win_reg_has_progid("Equation.DSMT4")
            or _find_app_paths([
                os.path.join(prog_x86, "MathType", "MathType.exe"),
                os.path.join(prog_files, "MathType", "MathType.exe"),
            ])
        )
        zotero = (
            bool(_win_reg_search_display_name(("zotero",)))
            or bool(shutil.which("zotero"))
            or _find_app_paths([
                os.path.join(prog_files, "Zotero", "zotero.exe"),
                os.path.join(prog_x86, "Zotero", "zotero.exe"),
                os.path.join(local_app, "Programs", "Zotero", "zotero.exe"),
            ])
        )
    elif system == "Darwin":
        mathtype = _find_app_paths(["/Applications/MathType 7/MathType.app", "/Applications/MathType.app"])
        zotero = _find_app_paths(["/Applications/Zotero.app"])
    else:
        zotero = bool(shutil.which("zotero"))

    return {
        "axmath": axmath,
        "mathtype": mathtype,
        "zotero": zotero,
    }


def detect_docx_candidates(search_dir: Path) -> list[str]:
    if not search_dir.exists():
        return []
    hits: list[str] = []
    for path in sorted(search_dir.glob("*.docx")):
        if path.name.startswith("~$"):
            continue
        hits.append(path.name)
    return hits[:10]


def recommend_mode(profile: dict[str, Any]) -> tuple[str, list[str]]:
    editors = profile["editors"]
    plugins = profile["plugins"]
    packages = profile["packages"]
    notes: list[str] = []

    if editors["ms_word"]["installed"] and editors["ms_word"]["com_available"]:
        if plugins["axmath"] or plugins["mathtype"] or plugins["zotero"]:
            mode = "full"
        else:
            mode = "word-basic"
    elif editors["wps"]["installed"]:
        mode = "wps-compat"
        notes.append("检测到 WPS Office：建议全程仅使用 WPS，不要与 Microsoft Word 交叉保存。")
        notes.append("复杂域（目录、交叉引用）及终版 PDF 导出建议手动打开 WPS 复核一次。")
    else:
        mode = "text-only"
        notes.append("未检测到 Microsoft Word / WPS：仍可零流量运行本地体检与批注导出脚本。")

    if not packages["python-docx"]:
        notes.append("可选增强：如需脚本直接修改样式/段落，可安装 python-docx（基础体检无需安装）。")
    if editors["ms_word"]["installed"] and not packages["pywin32"] and platform.system() == "Windows":
        notes.append("可选增强：如需 COM 自动刷新目录/导出 PDF，可安装 pywin32。")
    if not packages["pymupdf"]:
        notes.append("可选增强：如需按页截取少量预览图排查留白，可安装 pymupdf。")

    if plugins["axmath"] and plugins["mathtype"]:
        notes.append("同时检测到 AxMath 与 MathType：同一篇论文建议仅固定使用一种公式插件，避免混排。")
    elif plugins["axmath"]:
        notes.append("公式模式建议：AxMath（若团队协作对象未安装，定稿前请确认 PDF 渲染正常）。")
    elif plugins["mathtype"]:
        notes.append("公式模式建议：MathType（不同版本宏兼容性差异较大，请先在副本上测试）。")
    else:
        notes.append("未检测到 AxMath/MathType：默认可使用 Word/WPS 原生 OMML 公式。")

    if not plugins["zotero"]:
        notes.append("未检测到 Zotero：如使用 EndNote / NoteExpress 或手动题录，仍可正常进行正文润色与本地审计。")

    return mode, notes


def build_profile(search_dir: Path) -> dict[str, Any]:
    packages = {label: has_module(mod) for mod, label in OPTIONAL_PACKAGES}
    profile: dict[str, Any] = {
        "os": f"{platform.system()} {platform.release()}".strip(),
        "python": platform.python_version(),
        "packages": packages,
        "editors": detect_editors(),
        "plugins": detect_plugins(),
        "docx_candidates": detect_docx_candidates(search_dir),
    }
    mode, notes = recommend_mode(profile)
    profile["recommended_mode"] = mode
    profile["notes"] = notes
    return profile


def format_markdown(profile: dict[str, Any], cached: bool) -> str:
    def mark(flag: bool) -> str:
        return "已就绪" if flag else "未检测到"

    editors = profile["editors"]
    plugins = profile["plugins"]
    pkgs = profile["packages"]
    source = "（来自缓存，加 --refresh 可重新检测）" if cached else "（新检测）"

    lines = [
        f"## 本地环境探测结果 {source}",
        "",
        f"- 系统：`{profile['os']}`",
        f"- Python：`{profile['python']}`",
        f"- 推荐模式：`{profile['recommended_mode']}`",
        "",
        "| 组件 | 状态 | 备注 |",
        "| --- | --- | --- |",
        f"| Microsoft Word | {mark(editors['ms_word']['installed'])} | COM: {'可用' if editors['ms_word']['com_available'] else '无'} |",
        f"| WPS Office | {mark(editors['wps']['installed'])} | COM: {'可用' if editors['wps']['com_available'] else '无'} |",
        f"| AxMath | {mark(plugins['axmath'])} | 可选公式插件 |",
        f"| MathType | {mark(plugins['mathtype'])} | 可选公式插件 |",
        f"| Zotero | {mark(plugins['zotero'])} | 可选引文工具 |",
        f"| python-docx | {mark(pkgs['python-docx'])} | 可选进阶读写库 |",
        f"| lxml | {mark(pkgs['lxml'])} | 可选 XML 解析库 |",
        f"| pywin32 | {mark(pkgs['pywin32'])} | 可选 Windows COM 库 |",
        f"| pymupdf | {mark(pkgs['pymupdf'])} | 可选局部 PDF 预览 |",
        "",
        "### 建议",
    ]
    for note in profile["notes"]:
        lines.append(f"- {note}")
    if profile["docx_candidates"]:
        joined = ", ".join(f"`{name}`" for name in profile["docx_candidates"])
        lines.append(f"- 当前目录检测到的 `.docx`：{joined}")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="探测本地 Word/WPS 论文写作环境并缓存结果")
    parser.add_argument("--dir", default=".", help="扫描 .docx 候选文件的目录（默认当前目录）")
    parser.add_argument("--cache", default=".work/env_profile.json", help="缓存文件路径")
    parser.add_argument("--refresh", action="store_true", help="忽略缓存并重新探测")
    parser.add_argument("--format", choices=("md", "json"), default="md", help="输出格式")
    args = parser.parse_args(argv)

    cache_path = Path(args.cache)
    cached = False
    if cache_path.exists() and not args.refresh:
        try:
            profile = json.loads(cache_path.read_text(encoding="utf-8"))
            cached = True
        except (OSError, json.JSONDecodeError):
            profile = build_profile(Path(args.dir))
    else:
        profile = build_profile(Path(args.dir))
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        cache_path.write_text(json.dumps(profile, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.format == "json":
        print(json.dumps(profile, ensure_ascii=False, indent=2))
    else:
        print(format_markdown(profile, cached=cached))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
