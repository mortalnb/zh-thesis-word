# zh-thesis-word

面向中文理工科学位论文（Microsoft Word / WPS）的写作、润色、批注处理与本地低流量体检 Skill。

## 为什么做这个 Skill

用 Word 写大论文时，常见痛点有两个：

1. **写完后检查非常耗时**：格式、编号、引用、超长句、公式尺寸、残留批注往往要反复通读排查。
2. **直接把整篇 `.docx` 或大量截图交给 AI，上传流量开销大、速度慢**。

本 Skill 的核心思路是：**能用本地 Python 脚本秒级检查的，绝不丢给大模型；先在本地生成精简体检报告，再只把有问题的段落摘录交给 AI 润色。**

## 特性

- **零第三方依赖的基础体检**：`check_env.py`、`audit_docx.py`、`export_comments.py` 仅使用 Python 标准库即可运行。
- **首次运行环境探测**：自动识别 Python、可选依赖、Microsoft Word / WPS、AxMath / MathType、Zotero，并缓存到 `.work/env_profile.json`，给出推荐运行模式与降级建议。
- **Word 与 WPS 双兼容说明**：明确区分文件层（完全通用）与 COM / 公式插件层（按环境分支与注意事项）。
- **沉淀通用中文学术写作规则**：包含摘要/绪论/总结三处分工、去“AI 防御腔”清单、英文 Abstract 规范、图表排版与版本安全红线。

## 快速开始

### 1. 检测本地环境

```bash
python scripts/check_env.py
```

如需重新检测（例如新安装了 AxMath / Zotero 或换了电脑）：

```bash
python scripts/check_env.py --refresh
```

### 2. 对活跃工作稿运行本地体检（0 流量）

```bash
python scripts/audit_docx.py path/to/论文工作稿.docx --format md
```

也可以输出精简 JSON 方便脚本或 Agent 消费：

```bash
python scripts/audit_docx.py path/to/论文工作稿.docx --format json --out .work/audit.json
```

### 3. 导出批注清单

```bash
python scripts/export_comments.py path/to/论文工作稿.docx --out .work/comments.md
```

### 4. 运行自带测试

```bash
python -m unittest discover -s scripts -p "test_*.py" -v
```

## 目录结构

```text
zh-thesis-word/
├── SKILL.md                             # Skill 主定义与工作流
├── README.md                            # 使用说明
├── references/
│   ├── 01_writing_style.md              # 中文学术写作、去防御腔与英文摘要规范
│   ├── 02_word_and_wps.md               # Word/WPS 兼容性、低流量排查与版本安全
│   └── 03_equations_and_citations.md    # OMML / AxMath / MathType 与 Zotero 分层指南
└── scripts/
    ├── check_env.py                     # 首次运行环境探测（缓存至 .work/）
    ├── audit_docx.py                    # 本地 .docx 低流量体检脚本
    ├── export_comments.py               # 批注与上下文导出脚本
    └── test_scripts.py                  # 基于合成 .docx 的单元测试
```

## 依赖分级

| 级别 | 组件 | 用途 |
| --- | --- | --- |
| 必选 | Python 3.9+ | 运行本地探测、审计、批注导出脚本 |
| 可选 | Microsoft Word / WPS | 打开编辑、更新域/目录、导出终版 PDF |
| 可选 | `python-docx` / `lxml` / `pywin32` / `pymupdf` | 进阶自动化编辑、COM 刷新与局部预览图 |
| 可选 | AxMath / MathType | 嵌入式公式对象编辑与排版 |
| 可选 | Zotero | 参考文献管理与实时引文刷新 |

## 许可

[MIT License](LICENSE)
