---
name: cjk-docx-polish
description: >-
  Diagnose, fix, and audit Chinese/English mixed-text Word (.docx) layout and typography issues
  such as phantom right-edge blank gaps (where Backspace jumps straight to the preceding character),
  giant stretched spaces around long English/code identifiers under justification, nested tables
  splitting across pages without repeating headers, awkward single-letter/number/caption wraps,
  excessive page whitespace, misaligned cover underlines, and OOXML XSD validation failures inherited
  from legacy .doc templates. Use whenever polishing Chinese technical reports, course lab reports,
  theses, or python-docx generated .docx files—even if the user only describes "weird spaces around
  English words", "too many pages / half-empty pages", or "table split across pages".
---

# CJK-DOCX Polish（中文技术文档 Word 排版精修与验收）

一套面向中文/中英混排技术 Word 文档（实验报告、课程设计、毕业论文、`python-docx` 生成文档）的端到端排版排查、OOXML 根因修复与 PDF 坐标级验收流程。

> **核心原则**：所有版式问题都用 Word 原生 OOXML 属性解决，**严禁插入零宽空格（ZWSP `\u200b`）、软连字符（SHY `\u00ad`）或不间断空格（NBSP `\u00a0`）**，确保用户在 Word/WPS 中编辑、选中、退格删字时 1:1 自然流畅。

---

## 何时使用本技能

- 正文或表格出现**“行尾一大截空白，但按退格直接删到前面汉字”**（左对齐 + Word 禁止西文词内换行导致的假空格）；
- 两端对齐下遇到长英文/代码标识符（如 `MARIO_STATE=0`、`self.LUCKY_IS_DISPLAY`）时**行内被拉出夸张大空隙**；
- 论文/报告页数超标、大量半页留白或页底出现孤立小标题、跨页 1 行寡行；
- 外边框大表格内的**嵌套表格跨页后丢失表头**（Word 会忽略嵌套表的 `<w:tblHeader/>`）；
- 从旧版 `.doc` 转换来的模板存在封面下划线不齐、OOXML XSD 校验失败等问题。

---

## 标准五步工作流

### 第 1 步：体检基线（XML + 渲染 PDF 双重审计）

先不要凭肉眼猜问题，直接运行内置审计脚本拿到精确坐标数据：

```powershell
# 对已有 .docx 自动通过 Word COM 导出临时 PDF 并做全量坐标体检
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<target.docx>" --export-pdf

# 若已有导出的 PDF，直接指定 --pdf 更快
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<target.docx>" --pdf "<target.pdf>"
```

脚本会自动核查：
1. **DOCX XML 与规范**：ZIP 目录项污染、红字提示/占位符残留、隐藏零宽字符、`w:wordWrap="0"` 覆盖率、图/表编号连续性，并自动联动本机 `docx` 技能的 `validate.py`（如已安装）执行严格 XSD 校验；
2. **PDF 坐标级排版**：总页数、封面下划线右端 `x1` 对齐度、嵌套表格跨页截断、行尾假空白（`rgap > 12pt`）、行内巨缝（`> 6.5pt`）、数字/符号/图表编号断行、单字母孤儿断行。

---

### 第 2 步：施加 OOXML 根因修复（消灭假空格与大缝）

对现成 `.docx` 文件直接运行内置修复脚本，或在 `python-docx` 生成器中复用其核心函数：

```powershell
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\fix_docx_cjk.py" --input "<in.docx>" --output "<out.docx>"
```

该脚本自动执行四项无损底层修复（详见 [ooxml_pitfalls.md](./references/ooxml_pitfalls.md)）：
1. **原生中文混排属性**：给长正文段落及表格长说明单元格按 **ECMA-376 `CT_PPr` 严格子元素顺序**写入：
   - `<w:jc w:val="both"/>`（两端对齐，消除行尾假空白）；
   - `<w:wordWrap w:val="0"/>`（允许西文在单词中间换行，杜绝整块踢到下行拉出大河）；
   - `<w:kinsoku w:val="1"/>`（中文避头尾标点）与 `<w:overflowPunct w:val="1"/>`（标点溢出压缩）；
   - `<w:autoSpaceDE w:val="1"/>` 与 `<w:autoSpaceDN w:val="1"/>`（Word 原生中西文/中数字均匀微距）。
2. **清理手工中英多余空格**：自动清除中文与英文/数字/中文标点边界的手工 ASCII 空格（保留编号 `1. `、图注 `图1-1 ` 及英文短语内部正常空格）。
3. **修复旧 `.doc` 模板遗留 XSD 违规**：按 `CT_Style` 规范排序 `word/styles.xml` 中 `<w:style>` 子节点（修复 `uiPriority` 错位），移除 `word/settings.xml` 中已废弃的 `<w:uiCompat97To2003/>`（保留 `<w:compat>`）。
4. **打包纯净 ZIP**：清除 `*/` 目录条目，兼容 Word、WPS、云端预览与严格 XSD 校验器。

---

### 第 3 步：消除结构级排版硬伤

结合第 1 步审计报告，处理脚本无法自动判断语义的 4 类结构问题：

1. **嵌套表格严禁跨页拆分**：若正文整体放在学校模板的外黑框大表格（`Table 0`）里，Microsoft Word **会忽略嵌套表的 `<w:tblHeader/>`**。解决方法：调整表前行距/图宽，或用外框表跨列合并新行（行首段设 `page_break_before=True`）让整张嵌套表完整落在单页内。
2. **表格内分页与去半页留白**：
   - 切忌在单个表格行单元格内用 `page_break_before` 或 `<w:br w:type="page"/>`（Word 会忽略它们）；必须分页时新增一条同宽无内横线的跨列合并行 `w:tr`，在新行首段设 `page_break_before=True`。
   - 控制页数与消除半页空白：将同类截图（如封面+暂停、成功+失败）用 Pillow 合成双栏并排对比图；把两个短代码亮点合并同页；避免机械地给每个小节都强行换页。
3. **消除丑陋断行（润色微调）**：启用 `wordWrap="0"` 后，用审计脚本定位所有剩余的**单字母孤儿**（如 `Fals / e`）、**数字/符号断开**（如 `+ / 30`、`10 / 0`）、**图表号断开**（如 `如图 / 2-4`）和**尴尬拆词**（如 `GAME_P / ASS`），通过微调 1–2 个汉字措辞或微调表格列宽（±0.3 cm）彻底根除。
4. **封面下划线与自绘图表复检**：
   - 用 `pdfplumber` 测封面所有横线右端 `x1`（差异控制在 ≤ 2 pt 内），不要盲目估空格数；
   - 若含 Matplotlib 绘制的流程图，高分辨率检查所有箭头方向与框边距（防止 `FancyBboxPatch` 的 `pad` 吃掉框间距导致箭头 180° 反向）。

---

### 第 4 步：事实一致性核验

在终稿定型前，对照项目真实源码/数据核对报告中的：
- 参数常量、方法名、文件路径、按键条件守卫（例如按某键是否受暂停/结束状态限制）；
- 文件行数、方法数、素材数是否与提交压缩包完全一致；
- 所有图表编号（`图1-1`、`表2-1`…）和正文引用是否 100% 对应无跳号。

---

### 第 5 步：终稿双重验收（自动化 + 逐页看图）

1. 重跑 `audit_docx_layout.py --docx <final.docx> --export-pdf`，确认所有核心指标为 `0`（0 行尾假空白、0 行内巨缝、0 嵌套表跨页、0 数字/单字母断行、0 隐藏字符、XSD 校验 exit code `0`）。
2. 将导出的 PDF 通过 `read_file`（`ContentLayers=["page_image"]`）**逐页视觉通览**，重点高分辨率检查封面、双面打印空白页、所有表格页、关键混排页与末页。
3. 若交付给可能使用 WPS Writer 打开的读者，保留约 1 页页数余量（例如要求 15–20 页时稳控在 18–19 页），防止跨套件微小行高差异溢出。

---

## 随附资源索引

- **一键 OOXML 修复脚本**：[scripts/fix_docx_cjk.py](./scripts/fix_docx_cjk.py)
- **DOCX + PDF 坐标体检脚本**：[scripts/audit_docx_layout.py](./scripts/audit_docx_layout.py)
- **底层原理与避坑手册**：[references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)（排查疑难杂症或手写 `python-docx` 生成器时按需查阅）
