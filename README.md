# cjk-docx-polish

一个**主要适用于 Google Antigravity** 的 Agent Skill，专注于**中文 / 中英混排技术类 Word（`.docx`）文档**（实验报告、课程设计、毕业论文、`python-docx` 生成文档）的排版诊断、OOXML 原生修复与 PDF 坐标级验收。

> **适用环境说明**：本 Skill 主要针对 **Antigravity** 全局技能机制（`~/.gemini/config/skills/` 自动发现与 `/cjk-docx-polish` 斜杠调用，并联动 Antigravity `docx` 技能的 XSD 校验器）编写；同时也兼容其他支持标准 `SKILL.md` 规范的 Agent 工具，`scripts/` 中的脚本亦可脱离 Agent 独立在命令行使用。

## 解决哪些高频痛点？

| 痛点现象 | 真实根因 | 本 Skill 的原生解法 |
| :--- | :--- | :--- |
| **行尾莫名一大截空白**，但删掉后面字后按退格直接删到前面汉字 | 左对齐 + Word 默认禁止西文长词（如 `MARIO_STATE=0`）词内断行 | 写入原生 `两端对齐 + w:wordWrap="0" + kinsoku + overflowPunct + autoSpaceDE/DN`，**绝不插入零宽/不间断隐藏字符** |
| 两端对齐下长英文/代码变量把整行拉出**巨型空格** | 未允许西文词内换行 + 中英文间存在手工 ASCII 空格 | 清理中英文边界手工空格，改由 Word 原生 `autoSpaceDE`/`autoSpaceDN` 渲染固定均匀微距 |
| 外框大表格内的**嵌套表格跨页丢失表头** | Word 会忽略嵌套表格的 `<w:tblHeader/>` | 通过 PDF 坐标审计识别跨页嵌套表并引导整表落页 |
| 单字母孤儿断行、数字/符号/图表编号跨行撕裂 | 仅凭肉眼很难通览几十页逐行断词 | `pdfplumber` 坐标级自动扫描，精准定位每一处 `P页 R行` 断行与封面下划线偏差 |
| 旧 `.doc` 转 `.docx` 模板 **OOXML XSD 校验失败** | `pPr`/`tcPr`/`tblBorders`/`styles.xml` 子节点乱序或含废弃 `uiCompat97To2003` | 按 ECMA-376 / ISO-29500 严格顺序表自动重排并清理 ZIP 空目录项 |

## 目录结构

```text
cjk-docx-polish/
├── SKILL.md                      # 主技能指令（5 步标准化排查、修复与验收流程）
├── README.md                     # 项目说明与安装使用指南
├── LICENSE                       # MIT 开源协议
├── .gitignore                    # 忽略 Python 缓存与 Word 临时文件
├── scripts/
│   ├── fix_docx_cjk.py           # 通用一键 OOXML 排版与 Schema 修复脚本
│   └── audit_docx_layout.py      # DOCX XML + Word COM 导 PDF + pdfplumber 坐标体检脚本
└── references/
    └── ooxml_pitfalls.md         # 中文技术类 Word 底层原理与 7 大避坑速查手册
```

## 快速安装

### 安装为 Antigravity 全局 Skill（推荐）

**Windows (PowerShell)：**
```powershell
git clone https://github.com/<your-username>/cjk-docx-polish.git "$HOME\.gemini\config\skills\cjk-docx-polish"
```

**macOS / Linux：**
```bash
git clone https://github.com/<your-username>/cjk-docx-polish.git ~/.gemini/config/skills/cjk-docx-polish
```

安装完成后重启或新建对话即可自动生效：
- **显式调用**：在聊天框输入 `/cjk-docx-polish 帮我检查并修复这份 Word 报告排版`
- **自动触发**：在任意会话中提及中文 Word 报告中英混排大空格、假空白、表格跨页断头或精修排版时自动加载。

## 命令行独立使用

### 依赖安装
```bash
pip install python-docx lxml pdfplumber
```
> 注：`audit_docx_layout.py --export-pdf` 在 Windows 下调用本机 Microsoft Word COM 自动导出临时 PDF；非 Windows 平台或无 Word 环境时可先手工导出 PDF，再通过 `--pdf <file.pdf>` 传入审计。

### 1. 全面体检（DOCX XML + PDF 坐标审计）
```powershell
# 自动通过 Word COM 导出临时 PDF 并检查
python scripts/audit_docx_layout.py --docx report.docx --export-pdf --min-pages 15 --max-pages 20

# 使用已有 PDF 直接检查
python scripts/audit_docx_layout.py --docx report.docx --pdf report.pdf
```

### 2. 一键修复中英混排假空白与 OOXML 规范
```powershell
# 输出到新文件（--skip-top-paras 20 可跳过前 20 段封面段落避免改动封面版式）
python scripts/fix_docx_cjk.py --input report.docx --output report_fixed.docx --skip-top-paras 20
```

## License

本项目采用标准 [MIT License](./LICENSE) 开源协议。
