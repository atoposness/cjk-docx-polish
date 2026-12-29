---
name: cjk-docx-polish
description: >-
  Diagnose, fix, and audit Chinese/English mixed-text Word (.docx) layout, math, and typography issues
  including phantom right-edge blank gaps (where Backspace jumps straight to the preceding character),
  giant stretched spaces and distributed CJK letter-spacing stretch around long English/code/URN identifiers
  under justification, asymmetric binary-operator spacing (e.g. "主机+ 3"), abnormal page-bottom whitespace
  before figures/tables/code blocks, docGrid-bloated ~20pt table spacers, nested or three-line tables splitting
  across pages, ragged or misaligned GB/T 7714 References (参考文献) with URL wrapping rivers, OMML equations
  rendering as [?] missing-glyph boxes or empty ToUnicode CMap under WPS/Cambria Math, italicized numbers or
  SI units (GB/T 3102.11), cross-line number-unit splits, leading-slash wraps, 1-char paragraph/table orphans,
  dead private-IP http:// URLs and Microsoft Edge Acrobat PDF viewer auto-linking (.sh/.py/.io/.com),
  single-page TOC overflow, awkward single-letter/number/caption wraps, misaligned cover underlines, excess
  Matplotlib diagram padding, WPS metadata/tracking leaks, and OOXML XSD validation failures inherited from
  legacy .doc templates. Use whenever polishing Chinese graduation theses, course lab reports, technical specs,
  or python-docx generated .docx files—even if the user only mentions "weird spaces around English words",
  "stretched Chinese characters", "big bottom gaps before tables/images", "equation turned into question marks
  in WPS", "filename became a broken link in Edge PDF", "ugly/uneven references alignment", "too many pages",
  or "table split across pages".
---

# CJK-DOCX Polish（中文技术文档与学位论文 Word 排版精修与验收 v3.1.0）

一套面向中文/中英混排技术 Word 文档（毕业论文、实验报告、课程设计、`python-docx` 生成文档）的端到端排版诊断、OOXML 原生根因修复与 PDF 坐标/字形级验收流程。

> **核心原则**：所有版式与公式兼容问题均用 Word 原生 OOXML 属性解决，**严禁插入零宽空格（ZWSP `\u200b`）、软连字符（SHY `\u00ad`）或不间断空格（NBSP `\u00a0`）**，确保用户在 Word/WPS 中编辑、选中、复制、退格删字时 1:1 自然流畅。

---

## 适用场景速查

- **假空格、拉伸大河与 CJK 均匀拉散行**：行尾一大截空白但退格直删前字，两端对齐下被长英文/代码变量/长 `urn:` 命名空间拉出夸张空隙或整行汉字被均匀拉散（`avg_cjk_gap > 2.2 pt`），以及二元运算符左紧右松（`主机+ 3`）；
- **OMML 公式变 `[?]` 缺字方框 / PDF 无法复制变量**：Word/WPS 下 `Cambria Math` 数学斜体把变量映射至 SMP 扩展区码位并产生空 `ToUnicode` CMap；以及 WPS COM 保存后在 `<m:nor/>` 下回写冲突 `<m:sty>` 导致 XSD 校验失败；
- **页底异常留白**：正文某页下方比前几页空出一大块，尤其出现在图片、三线表、代码块或小标题之前；
- **表后/占位框间距莫名拉大**：旧模板 `docGrid` 把表后空段撑大成 `~20 pt` 整行空白，或配图自带多余上下白边；
- **表格跨页拆分、窄列拉伸与微排版硬伤**：嵌套表跨页丢表头、三线表尾部孤行跨页、窄说明列混排英文被两端对齐拉散、表格纯数值误用等宽字体、跨行数字-单位断开（`0.393~0.492 / ms`、`10 / GB）`）、行首斜杠折行（`/出向`）及段末/表内单字孤行；
- **参考文献排版参差与 PDF 链接/Edge 自动超链接排雷**：中英文对齐不统一、行尾留空、`[1]`–`[9]` 与 `[10]`–`[N]` 及回行左端错位、长 URL 折行拉宽词距、正文内网明文 `http://172.20.x.x` 死链及 Edge Acrobat 引擎对 `.sh`/`.py`/`.io`/`.com` 的客户端误链诊断；
- **科技排版与元数据合规**：数字与 SI 单位误斜体（违背 `GB/T 3102.11`）、摘要英文作者行误用仿宋、目录溢页、封面下划线不齐、`docProps` 残留 WPS 指纹或异常年份时间戳。

---

## 标准五步工作流

### 第 1 步：体检基线（XML + 字形 CMap + 动态行距坐标全维度审计）

先不要凭肉眼猜测，直接运行体检脚本获取精确到 `0.1 pt` 与单字 CMap 的诊断报告：

```powershell
# 自动通过 Word COM 只读导出临时 PDF 并做全量体检（含动态 docGrid 行距、CJK 均匀拉散、微排版、链接/死链、OMML/字形 CMap、页底留白、参考文献与元数据）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<target.docx>" --export-pdf --body-start-page 6 --report-gaps --max-bottom-gap 36 --max-cjk-stretch 2.2 --strict-omml --check-links --check-metadata

# 若已有导出的 PDF，直接指定 --pdf 更快（可选 --forbid-year 与 --strict-orphans 严格门禁）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<target.docx>" --pdf "<target.pdf>" --body-start-page 6 --report-gaps --max-bottom-gap 36 --max-cjk-stretch 2.2 --strict-omml --check-links --check-metadata
```

脚本自动输出 7 类坐标、字形、微排版与 XML 体检指标：
1. **DOCX XML、OMML 与规范**：ZIP 目录项、红字/占位符、隐藏零宽字符、`docGrid` 行网格与自动推算行距上限、`compressPunctuation` 预警、表后被网格撑大的空段数、OMML WPS 缺字风险（无 `<m:nor/>` 的数学斜体）与 `<m:nor/>`/`<m:sty>` 冲突；并联动 `docx` 技能 `validate.py`（无 `validate.py` 时自动启用内置 `CT_PPr`/`CT_Style`/`CT_Shd` 校验）；
2. **全页字形 CMap 与科技单位**：扫描全稿所有 PDF 字符，捕获任何空字符 `''`、替换符 `U+FFFD`、SMP 扩展区数学码位（`> U+FFFF`）、`CambriaMath` 子集残留以及违背 `GB/T 3102.11` 的斜体数字+SI 单位（如斜体 `15 s`、`30 s`）；
3. **封面与全局对齐**：总页数、封面下划线右端 `x1` 偏差（`spread`）、嵌套表跨页状态与同页多代码块防误屏蔽三线表检测；
4. **零盲区混排断词、CJK 均匀拉散与微排版**：根据 `<w:docGrid w:linePitch>` 动态计算连续行距上限，扫描行尾假空白、行内拉伸巨缝、**CJK 均匀拉散行**（`--max-cjk-stretch`，默认 `2.2 pt`，含跨页末行）、数字/图表编号撕裂、**跨行数字-单位断开**（`unit_splits`，覆盖摘要/正文及三线表单元格）、**行首斜杠折行**（`leading_slash_wraps`）、单字母孤儿断行及**段末/表内 1 字孤行**（默认 `[HINT orphan]`，`--strict-orphans` 升级为 FAIL）；
5. **逐页页底留白与参考文献专项**：扫描每页净留白 `gap` 并标出诱因（`[IMG]`/`[TBL]`/标题）；自动定位“参考文献”页核查悬挂对齐 `tx0_spread`、`ref_rgaps` 与 `ref_widegaps`；
6. **链接与 Edge 自动超链接审计（`--check-links`）**：核查 DOCX `<w:hyperlink>`/`*.rels` 与 PDF 全页 `/Annots`（区分目录 `/Dest`、外部 `/URI` 与违规空 `/Link`）；将指向内网/回环 IP 的显式 `http(s)://` URL 判为 **FAIL（`dead_private_urls`）**；将非参考文献页中可能被 Edge Acrobat 引擎客户端误链的 `.sh`/`.py`/`.io`/`.com` 文件名/URN 报告为 **`[INFO edge_autolink]`** 并警示严禁使用 `\u200b` 或空 `/Link` 侵入式 hack；
7. **文档元数据与隐私指纹**：核查 `docProps/core.xml`、`app.xml`、`custom.xml`（WPS `KSOProductBuildVer`/`ICV`）、ZIP 条目年份及 PDF 元数据/XMP。

---

### 第 2 步：施加 OOXML 根因修复（原生脚本 + 构建规范）

对现成 `.docx` 直接运行修复脚本（或在 `python-docx` 构建器中复用其核心函数，底层顺序表详见 [references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)）：

```powershell
# 场景 A：密集长代码变量的实验报告（启用 wordWrap=0）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\fix_docx_cjk.py" --input "<in.docx>" --output "<out.docx>" --fix-url-wrap --fix-table-spacers --fix-omml

# 场景 B：正式学位论文（保护短缩写词、修复 OMML WPS 缺字、统一参考文献悬挂对齐与净化元数据）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\fix_docx_cjk.py" --input "<in.docx>" --output "<out.docx>" --no-wordwrap0 --fix-url-wrap --fix-refs --fix-table-spacers --fix-omml --sanitize-metadata --author "<作者>"
```

核心原生修复项：
1. **原生中文混排属性 + 对称运算符留白 + 长 URN 列表防拉伸**：按 ECMA-376 `CT_PPr` 严格顺序写入 `jc="both"`、`kinsoku="1"`、`overflowPunct="1"`、`autoSpaceDE="1"`、`autoSpaceDN="1"`；清理中英/中数字边界手工空格时自动保留两侧带空格二元运算符的对称留白（`主机 + 3 个`、`通常 > 18 GB`），仅收紧紧贴数字/字母的一元符号/前缀（`+30`、`-1`、`/interface`）；自动跳过以长 `urn:`/URL 开头易拉出 12 pt 大河的列表项并保持左对齐；正式论文用 `--no-wordwrap0` 保护 `SSH`/`IP`/`表5-1` 等短词；
2. **OMML 跨套件安全转换（`--fix-omml`）**：将 `Cambria Math` 数学斜体转为原生正常文本模式 `<m:rPr><m:nor/></m:rPr>` + `Times New Roman`（仅对变量设 `<w:i/><w:iCs/>`），保留堆叠分式 `<m:f>` 与下标 `<m:sSub>` 同时根治 WPS `[?]` 方框与空 CMap；默认 XML 净化自动剥离 WPS COM 在 `<m:nor/>` 下回写的互斥 `<m:sty>`/`<m:scr>`/`<m:lit>`；
3. **修复 `compressPunctuation` 踢行与 `docGrid` 表后空段**：`--fix-url-wrap` 设为 `doNotCompress`；`--fix-table-spacers` 压缩表后空段为 `snapToGrid="0"` + `EXACTLY 6 pt`；
4. **参考文献统一规范（`--fix-refs`）**：统一 `[N]\t正文` 悬挂制表符（`21 pt` / `420 dxa`）+ 中英文两端对齐 + `snapToGrid="0"` + 精确行距/段后距；
5. **元数据净化与内存一次落盘（`--sanitize-metadata`）**：重写干净的 `core.xml`/`app.xml`，联动清理 `custom.xml` 及其 `[Content_Types].xml`/`_rels/.rels` 引用，支持统一 ZIP 条目时间，通过内存 `BytesIO` 一次写盘规避 Windows 瞬时文件锁。

---

### 第 3 步：消除结构级留白、公式/字体细节与图文/参考文献硬伤

结合第 1 步坐标与字形报告，按类别解决脚本无法自动做语义决策的结构问题（21 类细则见 [references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)）：

1. **配图白边裁切、印刷字号与大图衔接**：
   - 先对自绘 PNG 配图批量裁除多余上下白边：`python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\trim_figure_margins.py" --input "<diagrams_dir>" --pad 24`；
   - Matplotlib 配图须按 Word 嵌入宽度倒推原始字号，保证最终印刷字号 ≥ `6.0 pt`，箭头不穿框、生命线不越界；
   - 大型架构图/时序图与紧邻说明段保持“先阐述机制、句尾引出如图 X-Y 所示、再接图示”，消除图前 `100–185 pt` 留白。
2. **公式、数值与中英字体一致性**：
   - 行内数学片段中所有数字、SI 单位（`s`/`ms`/`Mbps`）、期望算子 `E`、大写希腊字母 `Δ` 必须为正体，变量（`T`/`t`/`τ`/`U`/`n`）为斜体；
   - 表格与正文中的纯物理测量数值不要套用等宽代码字体（Consolas），统一使用 `Times New Roman`；
   - 英文摘要与英文作者行必须使用 `Times New Roman`（避免误套中文仿宋）。
3. **表格不拆、防单字孤行与代码块防残段**：
   - 可拆多行表仅对表头行 `r_idx == 0` 设 `keep_with_next=True`，窄说明列左对齐，按内容比重调优列宽消灭单字孤行；
   - 仅对短引导句（`<= 45` 字）设代码块前 `keep_with_next=True`；`<= 6` 行短代码块保持 `cantSplit` 不拆页，长代码块逐行拆表并在 `except:`/`else:` 等子句头与后继行间锁定防 2 行残段。
4. **参考文献长 URL 治理与单页目录五段流水线**：
   - 具备官方永久 DOI 的 IETF RFC / 国际标准按 `GB/T 7714—2025` 著录为 `[S]` + `DOI:`；在线文档 `[EB/OL]` 保留完整 URL；
   - 严格遵循五段式终态顺序：**首次 OOXML 写入 `doNotCompress` → Word/WPS COM 刷新目录保存 → 二次 OOXML 终态净化（含 `<m:nor/>` 去 `<m:sty>` 与元数据清洗）→ Word/WPS COM 只读导出 PDF → 可选 `pypdf` 净化 PDF 元数据与去 XMP**。

---

### 第 4 步：事实一致性与交叉引用核验

定稿前对照源码、实验数据与文献原件逐项复核：
- 参数常量、脚本路径、接口名与实测数据（均值/标准差/换算口径）100% 与源码及原始数据对齐，不夸大未实现功能；
- 专业名词大小写（如 `Clos` 姓氏非全大写 `CLOS`、`HTTP/2`、`VXLAN`、`gRPC`、`IP-VRF`）与缩略语表严格一致；
- 图表编号（`图1-1`、`表2-1`…）和参考文献 `[1]`–`[N]` 与正文上标引用按首次出现顺序 1:1 对应，无模板红字或错位时间线。

---

### 第 5 步：终稿双重验收（坐标+字形零告警 + 逐页高清看图）

1. 重跑 `audit_docx_layout.py --docx <final.docx> --pdf <final.pdf> --body-start-page <N> --max-bottom-gap 36 --max-cjk-stretch 2.2 --strict-omml --check-links --check-metadata`，确认全部指标归零：
   - `validate.py` XSD `PASSED`、`zip_dirs=0`、`snapped_tbl_spacers=0`、`wps_unsafe_italic_runs=0`、`nor_sty_conflicts=0`；
   - **全页字形零破损**：`broken/empty=0`、`smp(>U+FFFF)=0`、`italic_si_units=0`；
   - 动态行距与微排版扫描 `body_rgaps=0`、`tbl_rgaps=0`、`widegaps=0`、`cjk_stretch=0`、`num_splits=0`、`unit_splits=0`、`fig_splits=0`、`single_letter_splits=0`、`leading_slash_wraps=0`（并复核 `[HINT orphan]`）；
   - 链接与留白验收：`dead_private_urls=0`、`malformed_empty_links=0`、`pages_over_36pt=0`、`ref_tx0_spread <= 2.0pt`、`ref_rgaps=0`、`ref_widegaps=0`。
2. 用 `read_file`（`ContentLayers=["page_image", "page_text"]`，公式页与重点页使用 `MediaResolution="high"`）**逐页视觉 + 文本提取双重通览**导出 PDF（注意：部分 PDF 光栅器可能隐藏坏 `ToUnicode` CMap，必须同时核验提取文本与 `broken/empty=0`！），并保留 `15–45 pt` WPS 跨套件安全余量。

---

## 随附资源索引

- **DOCX + PDF 坐标、字形与元数据全维度体检脚本**：[scripts/audit_docx_layout.py](./scripts/audit_docx_layout.py)
- **一键 OOXML 排版、OMML WPS 兼容、参考文献、表后空段与元数据修复脚本**：[scripts/fix_docx_cjk.py](./scripts/fix_docx_cjk.py)
- **技术配图白边批量裁切脚本**：[scripts/trim_figure_margins.py](./scripts/trim_figure_margins.py)
- **底层原理与 21 大避坑速查手册**：[references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)
- **版本演进日志**：[CHANGELOG.md](./CHANGELOG.md)
