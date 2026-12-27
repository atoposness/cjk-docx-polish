---
name: cjk-docx-polish
description: >-
  Diagnose, fix, and audit Chinese/English mixed-text Word (.docx) layout and typography issues
  including phantom right-edge blank gaps (where Backspace jumps straight to the preceding character),
  giant stretched spaces around long English/code identifiers under justification, abnormal page-bottom
  whitespace before figures/tables/code blocks, docGrid-bloated ~20pt table spacers, nested or three-line
  tables splitting across pages, ragged or misaligned GB/T 7714 References (参考文献) with URL wrapping rivers,
  single-page TOC overflow, awkward single-letter/number/caption wraps, misaligned cover underlines,
  excess Matplotlib diagram padding, and OOXML XSD validation failures inherited from legacy .doc templates.
  Use whenever polishing Chinese graduation theses, course lab reports, technical specs, or python-docx
  generated .docx files—even if the user only mentions "weird spaces around English words", "big bottom gaps
  before tables/images", "ugly/uneven references alignment", "too many pages", or "table split across pages".
---

# CJK-DOCX Polish（中文技术文档与学位论文 Word 排版精修与验收）

一套面向中文/中英混排技术 Word 文档（毕业论文、实验报告、课程设计、`python-docx` 生成文档）的端到端排版诊断、OOXML 原生根因修复与 PDF 坐标级验收流程。

> **核心原则**：所有版式问题均用 Word 原生 OOXML 属性解决，**严禁插入零宽空格（ZWSP `\u200b`）、软连字符（SHY `\u00ad`）或不间断空格（NBSP `\u00a0`）**，确保用户在 Word/WPS 中编辑、选中、退格删字时 1:1 自然流畅。

---

## 适用场景速查

- **假空格与拉伸大河**：行尾一大截空白但退格直删前字，或两端对齐下被长英文/代码变量拉出夸张空隙；
- **页底异常留白**：正文某页下方比前几页空出一大块，尤其出现在图片、三线表、代码块或小标题之前；
- **表后/占位框间距莫名拉大**：旧模板 `docGrid` 把表后空段撑大成 `~20 pt` 整行空白，或配图自带多余上下白边；
- **表格跨页拆分或窄列拉伸**：嵌套表跨页丢表头、三线表尾部孤行跨页、窄说明列混排英文被两端对齐拉散；
- **参考文献排版参差**：中英文对齐不统一、行尾留空、`[1]`–`[9]` 与 `[10]`–`[N]` 及回行左端错位、长 URL 折行拉宽词距；
- **目录与旧模板合规**：目录溢页、封面下划线不齐、Word COM 刷新后回写 `uiCompat97To2003` 或导致 XSD 校验失败。

---

## 标准五步工作流

### 第 1 步：体检基线（XML + PDF 坐标全维度审计）

先不要凭肉眼猜测，直接运行体检脚本获取精确到 `0.1 pt` 的诊断报告：

```powershell
# 自动通过 Word COM 只读导出临时 PDF 并做全量体检（含逐页页底留白与参考文献专项核查）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<target.docx>" --export-pdf --body-start-page 6 --report-gaps --max-bottom-gap 36

# 若已有导出的 PDF，直接指定 --pdf 更快
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<target.docx>" --pdf "<target.pdf>" --body-start-page 6 --report-gaps --max-bottom-gap 36
```

脚本自动输出 5 类坐标与 XML 体检指标：
1. **DOCX XML 与规范**：ZIP 目录项、红字/占位符、隐藏零宽字符、`docGrid` 行网格、`compressPunctuation` 预警、表后被网格撑大的空段数、图/表编号连续性，并自动联动 `docx` 技能的 `validate.py` 执行严格 OOXML XSD 校验；
2. **封面与全局对齐**：总页数、封面下划线右端 `x1` 偏差（`spread`）、嵌套表跨页状态；
3. **混排断词与假空白**：正文/表格行尾假空白（`rgap > 12pt`）、行内巨缝（`> 6.5pt`）、数字/符号/图表编号撕裂、单字母孤儿断行；
4. **逐页页底留白**：扫描每页内容底缘 `max_y` 至底边距的净留白 `gap`，并标出下一页起始的诱因元素（`[IMG]` / `[TBL]` / 标题 / 代码块）；
5. **参考文献专项审计**：自动定位“参考文献”页，检查悬挂左对齐 `tx0_spread`、非末行右端 `ref_rgaps` 与挂起行内词距 `ref_widegaps`。

---

### 第 2 步：施加 OOXML 根因修复（原生脚本 + 构建规范）

对现成 `.docx` 直接运行修复脚本（或在 `python-docx` 构建器中复用其核心函数，底层顺序表详见 [references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)）：

```powershell
# 场景 A：密集长代码变量的实验报告（启用 wordWrap=0）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\fix_docx_cjk.py" --input "<in.docx>" --output "<out.docx>" --fix-url-wrap --fix-table-spacers

# 场景 B：正式学位论文（不全局强拆短缩写，同步统一参考文献悬挂制表符与两端对齐）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\fix_docx_cjk.py" --input "<in.docx>" --output "<out.docx>" --no-wordwrap0 --fix-url-wrap --fix-refs --fix-table-spacers
```

核心原生修复项：
1. **原生中文混排属性**：按 ECMA-376 `CT_PPr` 严格顺序写入 `jc="both"`、`kinsoku="1"`、`overflowPunct="1"`、`autoSpaceDE="1"`、`autoSpaceDN="1"`，并清理中英/中数字边界冗余手工空格；正式论文用 `--no-wordwrap0` 保护 `SSH/IP/表5-1` 等短词；
2. **修复 `compressPunctuation` 踢行**：`--fix-url-wrap` 将 `word/settings.xml` 的 `characterSpacingControl` 设为 `doNotCompress`，根治连字符 URL 整条掉行（同步检查封面第 1 列宽度防全角冒号折行）；
3. **修复 `docGrid` 撑大的表后空段**：`--fix-table-spacers` 将表后空段设为 `snapToGrid="0"` + `EXACTLY 6 pt`，把 `~20 pt` 假白条压缩为利落的 `6 pt` 间距（虚线占位框与图注间不插空段，改用 `vAlign=center` + 对称内边距直接衔接图注）；
4. **参考文献统一规范**：`--fix-refs` 统一采用 `[N]\t正文` 悬挂制表符（`21 pt` / `420 dxa`）+ 中英文一致两端对齐 + `snapToGrid="0"` + 精确行距/段后距（如 `17.2 pt` / `6.8 pt`）；
5. **Schema 净化与纯净打包**：按 ECMA-376 重排 `document.xml` 与 `styles.xml`（含 `style` 内 `pPr`），补齐 `<w:shd w:val="clear"/>`，移除 `<w:uiCompat97To2003/>`，清除 ZIP 空目录项并内置 Windows 瞬时文件锁重试。

---

### 第 3 步：消除结构级留白、表拆与图文/参考文献硬伤

结合第 1 步坐标报告，按类别解决脚本无法自动替你做语义决策的结构问题（每类细则见 [references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)）：

1. **配图白边裁切与大图衔接**：
   - 先对自绘 PNG 配图批量裁除多余上下白边：
     ```powershell
     python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\trim_figure_margins.py" --input "<diagrams_dir>" --pad 24
     ```
   - 若大型架构图/时序图插在短引语后造成 `100–185 pt` 页底空洞，将紧随其后的机制阐述段调至图前（“先文字阐述、句尾引出如图 X-Y 所示、再接图示”），并微调图宽使全页自然饱满。
2. **表格不拆与防过度捆绑**：
   - **可拆多行表**：仅对表头行 `r_idx == 0` 设 `keep_with_next=True`（绝不对 `r_idx == 1` 捆绑，避免 `150 pt` 不可拆块留下页底大洞）；适度调整垂直单元格边距（`44–92 dxa`）尽量让整张学术三线表完整落在单页内；
   - **窄列说明列左对齐**：混排英文术语的三线表说明列统一左对齐，根除窄列拉伸字距；
   - **外框大表嵌套子表**：Word 会忽略嵌套表 `<w:tblHeader/>`，必须通过外框表跨列合并新行分页或图宽微调保证整张嵌套表落在单页内。
3. **代码块与引导句防留白**：
   - 仅对短引导句（`<= 45` 字）设代码块前 `keep_with_next=True`，长段不设；
   - 视觉行数超过 5 行的代码块（含 4 行超长折行命令）拆为逐行 `cantSplit` 无内横线表（单倍行距 `1.00`，仅锁定首尾 1–2 行），防止整块被踢走。
4. **参考文献长 URL 拉伸治理与独立起页**：
   - `参考文献`、`致谢` 宜独立另起新页留白（正文各章自然连续衔接）；
   - 若英文两端对齐下某些 RFC/标准条目因长无连字符 URL 片段（如 `editor.org/rfc/rfc6241.`）无法在 `/` 处折行而产生 `> 6.8 pt` 词距大河，优先按 `GB/T 7714—2025` 将具备官方永久 DOI 的标准著录为 `[S]` + `DOI: 10.17487/RFCxxxx.`，在线网页 `[EB/OL]` 保留完整无折断 URL。
5. **单页目录与 Word COM 刷新终态顺序**：
   - 用语言无关内置常量（`wdStyleTOC1=-20, -21, -22`）关闭 `DisableLineHeightGrid` + 精确行距收敛单页目录；
   - 严格遵循：**首次 OOXML 写入 `doNotCompress` → Word COM 刷新目录保存 → 二次 OOXML 终态净化 → Word COM 只读导出 PDF**。

---

### 第 4 步：事实一致性与交叉引用核验

定稿前对照项目源码/实测数据逐项复核：
- 参数常量、方法名、脚本路径与系统当前真实实现是否一致，绝不夸大未实现功能；
- 所有图表编号（`图1-1`、`表2-1`…）和正文引用是否 100% 对应无跳号；
- 参考文献 `[1]`–`[N]` 与正文上标引用按首次出现顺序严格一致，无遗漏模板红字或提示语。

---

### 第 5 步：终稿双重验收（坐标零告警 + 逐页看图）

1. 重跑 `audit_docx_layout.py --docx <final.docx> --pdf <final.pdf> --body-start-page <N> --max-bottom-gap 36`，确认核心指标全部归零：
   - `validate.py` XSD `PASSED`、`zip_dirs=0`、`snapped_tbl_spacers=0`；
   - `body_rgaps=0`、`tbl_rgaps=0`、`widegaps=0`、`num_splits=0`、`fig_splits=0`、`single_letter_splits=0`；
   - `pages_over_36pt=0`、`ref_tx0_spread <= 2.0pt`、`ref_rgaps=0`、`ref_widegaps=0`。
2. 用 `read_file`（`ContentLayers=["page_image"]`）**逐页视觉通览**导出 PDF，高分辨率复核封面、单页目录、所有三线表页、配图页、参考文献页与末页，并保留 15–45 pt WPS 跨套件安全余量。

---

## 随附资源索引

- **DOCX + PDF 坐标体检脚本（含页底留白与参考文献核查）**：[scripts/audit_docx_layout.py](./scripts/audit_docx_layout.py)
- **一键 OOXML 排版与参考文献/表后空段修复脚本**：[scripts/fix_docx_cjk.py](./scripts/fix_docx_cjk.py)
- **技术配图白边批量裁切脚本**：[scripts/trim_figure_margins.py](./scripts/trim_figure_margins.py)
- **底层原理与 13 大避坑速查手册**：[references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)
