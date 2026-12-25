---
name: zh-thesis-word
description: >-
  面向中文理工科学位论文（Word / WPS）的写作、润色、批注处理与本地低流量体检技能。
  支持首次运行自动探测本地环境（Python、Word/WPS、AxMath/MathType、Zotero），
  先在本地脚本完成结构/风格/公式/批注检查，再仅将问题片段交给模型精修。
---

# 中文学位论文 Word / WPS 写作与审校

面向使用 Microsoft Word 或 WPS 撰写中文硕士/博士学位论文的通用工作流。
核心目标是：**产出逻辑连贯、语言自然平实的学位论文正文，同时通过“本地脚本先体检、模型只改局部”显著降低检查耗时与上传流量。**

## 声明的依赖与运行模式

### 必选（零流量基础层）
- **Python 3.9+**（本技能的 `check_env.py`、`audit_docx.py`、`export_comments.py` 仅使用标准库，开箱即可运行）

### 可选（按需启用进阶层）
- **文档处理器**：Microsoft Word（推荐，COM 为 `Word.Application`）或 WPS Office（兼容模式，COM 为 `KWPS.Application` / `wps.Application`）
- **Python 增强库**：`python-docx`、`lxml`、`pywin32`（Windows COM 刷新域/目录/导出 PDF）、`pymupdf`（按需局部转预览图查留白）
- **公式插件**：`OMML`（Word/WPS 原生公式，无外部依赖）/ `AxMath` / `MathType`
- **引文工具**：`Zotero`（Word / WPS 加载项）

## 首次运行：本地环境探测

第一次启用本技能、或用户更换电脑时，先运行纯本地探测脚本并缓存结果（仅读取，不修改系统环境）：

```bash
python scripts/check_env.py
```

脚本会检测 Python 版本、可选依赖、Word/WPS、AxMath/MathType、Zotero 与当前目录 `.docx` 状态，将结果缓存至 `.work/env_profile.json`，并输出推荐运行模式（如 `full`、`word-basic`、`wps-compat`、`text-only`）。后续会话直接复用缓存，如需重新检测可加 `--refresh`。

> 详细兼容说明见 [Word 与 WPS 协作规范](references/02_word_and_wps.md) 与 [公式与引文分层指南](references/03_equations_and_citations.md)。

## 推荐低流量工作流

1. **先本地体检（0 流量、秒级）**：
   ```bash
   python scripts/audit_docx.py path/to/活跃工作稿.docx --format md
   ```
   获取批注统计、超长中文句、防御腔/套话命中、图表公式编号概况及嵌入式公式对象尺寸异常。
2. **如有批注，先导出精简清单**：
   ```bash
   python scripts/export_comments.py path/to/活跃工作稿.docx
   ```
   逐条判定属于“局部修改”还是“全文共性规则”（共性问题主动通查全章）。
3. **只将问题段落摘录交给模型润色**：按整章推进节奏修订，不要每次上传整份 `.docx` 或全篇 PDF 截图。
4. **单章迭代轻量化**：平时仅核验当前修改章的结构与局部留白；全篇收口前再统一更新域、目录并导出终版 PDF 逐页复核。

## 写作与润色核心原则

详见 [中文学术写作与润色规范](references/01_writing_style.md)：

1. **三处概括严格分工**：摘要（独立名片）、绪论研究内容/结构安排（路线图导读，不剧透定量指标）、总结与展望（定量验收单），避免互相抄写。
2. **自然克制的中文表达**：先交代问题与设计动机，再自然引出公式、方法与结论；避免“AI 防御腔”、机械连接词堆砌、浮夸自夸词与超过 95 字的超长中文单句。
3. **英文 Abstract 规范**：与中文摘要逐句 1:1 对应，统一使用无生命物主语或被动语态，避免主观代词（如 `we` / `it` / `they`）。
4. **正文与待核备忘分离**：未决的技术细节、参数差异或证明疑点统一放在正文外的待核清单中，不把免责补丁写进正文或定理题面。
5. **不擅自引入未建模标签**：本章未建模或未涉及的细分概念不要顺手套用；收到纠偏批注后主动通查同类表述。

## 版本与修订安全红线

- **唯一活跃工作稿 + 串行写盘**：工作目录中只维护一份活跃工作稿（例如 `硕士学位论文_工作稿.docx`），同一时间只允许一个窗口/工具写入。
- **批注先归档再修订**：收到批注稿后先复制到归档目录，再**以用户最新批注稿为输入底稿**，100% 保留作者直接改过的文字、公式与引文；处理完毕后从新工作稿中清空已处理的旧批注标记。
- **单一编辑器原则**：不要在 Microsoft Word 与 WPS 之间交叉来回保存含复杂公式对象（AxMath / MathType）或 Zotero 域的文档。
