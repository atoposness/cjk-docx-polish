# cjk-docx-polish

一个**主要适用于 Google Antigravity** 的 Agent Skill，专注于**中文 / 中英混排技术类 Word（`.docx`）文档**（毕业论文、实验报告、课程设计、`python-docx` 生成文档）的排版诊断、OOXML 原生修复与 PDF 坐标级验收。

> **适用环境说明**：本 Skill 主要针对 **Antigravity** 全局技能机制（`~/.gemini/config/skills/` 自动发现与 `/cjk-docx-polish` 斜杠调用，并联动 Antigravity `docx` 技能的 XSD 校验器）编写；同时也兼容其他支持标准 `SKILL.md` 规范的 Agent 工具，`scripts/` 中的脚本亦可脱离 Agent 独立在命令行使用。

## 解决哪些高频痛点？

| 痛点现象 | 真实根因 | 本 Skill 的原生解法 |
| :--- | :--- | :--- |
| **行尾莫名一大截空白**，退格直删前字，或两端对齐下被长变量拉出**巨型空格** | Word 默认禁止西文词内换行 + 中英文间手工 ASCII 空格被两端对齐拉伸 | 清理中英文边界手工空格，写入原生 `两端对齐 + kinsoku + overflowPunct + autoSpaceDE/DN`（代码报告叠加 `w:wordWrap="0"`），**绝不插入零宽/不间断隐藏字符** |
| **页底莫名大留白**（尤其图片、表格、代码块或小标题之前） | `docGrid` 把表后空段撑大成 `~20 pt`、表格过度捆绑行、长段尾接代码块 `keepNext`、配图自带 100–350 px 上下白边 | 逐页坐标扫描定位诱因；压缩表后隔离段至 `snapToGrid=0` 精确 `6 pt`；仅表头行与短引导句绑定 `keepNext`；批量裁除配图冗余白边 |
| **参考文献中英混排参差不齐**、序号回行错位、长 URL 拉宽词距 | 中文两端对齐与英文左对齐分裂、用普通空格分隔 `[N]`、旧模板 `compressPunctuation` 踢行与无连字符 URL 片段无法折行 | 统一 `[N]\t正文` 悬挂制表符 + 中英文两端对齐 + `snapToGrid=0`；`doNotCompress` 解锁连字符折行；标准文献按 `GB/T 7714—2025` 采用永久 DOI |
| 外框大表格内的**嵌套表跨页丢表头** / 三线表窄列字距拉伸 | Word 忽略嵌套表 `<w:tblHeader/>`；窄单元格混排长英文术语时两端对齐拉散汉字 | 坐标审计核查跨页状态并引导整表落页；三线表说明列统一左对齐 |
| 单字母孤儿断行、数字/图表编号跨行撕裂、目录溢页、封面下划线不齐 | 肉眼难通览几十页逐行坐标；文档网格把五号目录撑大 | `pdfplumber` 坐标级自动扫描每处断词、封面 `x1`、页底留白与参考文献全行指标；关闭目录样式网格对齐收敛单页 |
| 旧 `.doc` 转 `.docx` 或 Word COM 保存后 **OOXML XSD 校验失败** | `pPr`/`tcPr`/`tblBorders`/`styles.xml` 子节点乱序、缺 `<w:shd w:val>`、回写 `uiCompat97To2003` 或 ZIP 空目录项 | 按 ECMA-376 / ISO-29500 严格顺序表终态净化，并要求 Word COM 刷新目录后再做二次后处理 + 只读导出 PDF |

## 目录结构

```text
cjk-docx-polish/
├── SKILL.md                      # 主技能指令（5 步标准化诊断、修复与验收流程）
├── README.md                     # 项目说明与安装使用指南
├── LICENSE                       # MIT 开源协议
├── .gitignore                    # 忽略 Python 缓存与 Word 临时文件
├── scripts/
│   ├── audit_docx_layout.py      # DOCX XML + Word COM 导 PDF + pdfplumber 全维度坐标体检（含页底留白与参考文献专项）
│   ├── fix_docx_cjk.py           # 通用一键 OOXML 排版、URL 折行、参考文献悬挂对齐与表后空段修复脚本
│   └── trim_figure_margins.py    # 批量裁除 Matplotlib/流程图 PNG 冗余白边至统一边距
└── references/
    └── ooxml_pitfalls.md         # 中文技术类 Word 底层原理与 13 大避坑速查手册
```

## 快速安装

### 安装为 Antigravity 全局 Skill（推荐）

**Windows (PowerShell)：**
```powershell
git clone https://github.com/atoposness/cjk-docx-polish.git "$HOME\.gemini\config\skills\cjk-docx-polish"
```

**macOS / Linux：**
```bash
git clone https://github.com/atoposness/cjk-docx-polish.git ~/.gemini/config/skills/cjk-docx-polish
```

安装完成后重启或新建对话即可自动生效：
- **显式调用**：在聊天框输入 `/cjk-docx-polish 帮我检查并修复这份 Word 论文/报告排版`
- **自动触发**：在任意会话中提及中文 Word 论文/报告中英混排大空格、假空白、页底留白、表格跨页断头或参考文献不对齐时自动加载。

## 命令行独立使用

### 依赖安装
```bash
pip install python-docx lxml pdfplumber Pillow
```
> 注：`audit_docx_layout.py --export-pdf` 在 Windows 下调用本机 Microsoft Word COM 只读导出临时 PDF；非 Windows 平台或无 Word 环境时可先手工导出 PDF，再通过 `--pdf <file.pdf>` 传入审计。

### 1. 全面体检（DOCX XML + 页底留白 + 参考文献对齐 + PDF 坐标审计）
```powershell
# 自动通过 Word COM 导出临时 PDF 并启用逐页留白与参考文献检查
python scripts/audit_docx_layout.py --docx thesis.docx --export-pdf --body-start-page 6 --report-gaps --max-bottom-gap 36

# 使用已有 PDF 直接检查
python scripts/audit_docx_layout.py --docx thesis.docx --pdf thesis.pdf --body-start-page 6 --max-bottom-gap 36
```

### 2. 一键修复中英混排、参考文献、表后空段与 OOXML 规范
```powershell
# 正式学位论文模式（保留短缩写词完整，同步统一参考文献悬挂制表符、URL 折行与表后紧凑空段）
python scripts/fix_docx_cjk.py --input thesis.docx --output thesis_fixed.docx --no-wordwrap0 --fix-url-wrap --fix-refs --fix-table-spacers --skip-top-paras 20

# 密集长代码变量实验报告模式（默认启用 wordWrap=0）
python scripts/fix_docx_cjk.py --input report.docx --output report_fixed.docx --fix-url-wrap --fix-table-spacers
```

### 3. 批量裁除技术配图冗余白边
```powershell
python scripts/trim_figure_margins.py --input diagrams/ --pad 24
```

## License

本项目采用标准 [MIT License](./LICENSE) 开源协议。
