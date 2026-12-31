# 中文技术类 Word（OOXML）排版避坑与底层原理手册

本手册沉淀了实验报告、课程设计、B/C 端技术文档与本科/研究生毕业论文实战中高频出现、仅靠常规 Word 界面操作难以定位的 **25 类底层 OOXML、OMML、字体、图文印刷与排版陷阱**（25 大避坑）及其零副作用原生解法。

## 目录
1. [行尾假空白与行内拉伸巨缝的真相](#1-行尾一大截空白但按退格直接删到前面汉字的真相)
2. [ECMA-376 / ISO-29500 OOXML 子元素严格顺序](#2-ecma-376--iso-29500-ooxml-子元素严格顺序)
3. [外黑框大表格模板的两大 Word 坑](#3-外黑框大表格学校报告模板常见的两大-word-坑)
4. [`w:wordWrap="0"` 适用边界与美学收口检查](#4-wwordwrap0-适用边界与美学收口检查)
5. [封面下划线右端齐平技巧](#5-封面下划线右端齐平技巧)
6. [自绘流程图的防坑指南（Matplotlib 与白边裁切）](#6-自绘流程图的防坑指南matplotlib-与白边裁切)
7. [双面打印与跨套件（Word / WPS）页数余量](#7-双面打印与跨套件word--wps页数余量)
8. [中文文档网格（`docGrid`）引发的三大“莫名大间距”陷阱](#8-中文文档网格docgrid引发的三大莫名大间距陷阱)
9. [正文页底异常留白的 5 大根因与系统消除法](#9-正文页底异常留白的-5-大根因与系统消除法)
10. [旧模板 `compressPunctuation` 导致 URL 整条踢行与封面兼容](#10-旧模板-compresspunctuation-导致-url-整条踢行与封面兼容)
11. [参考文献（`GB/T 7714`）中英混排对齐、悬挂制表符与长 URL 拉伸治理](#11-参考文献gbt-7714中英混排对齐悬挂制表符与长-url-拉伸治理)
12. [学术三线表窄列拉伸与行内等宽代码视觉等高](#12-学术三线表窄列拉伸与行内等宽代码视觉等高)
13. [单页目录（TOC）配置与 Word COM 刷新终态顺序](#13-单页目录toc配置与-word-com-刷新终态顺序)
14. [OMML 公式在 WPS 中变 `[?]` 缺字方框与 PDF 空 CMap 的根因及终极解法](#14-omml-公式在-wps-中变--缺字方框与-pdf-空-cmap-的根因及终极解法)
15. [`docGrid` 1.5 倍行距下固定 `dy < 22 pt` 导致 73% 正文行漏检的审计盲区](#15-docgrid-15-倍行距下固定-dy--22-pt-导致-73-正文行漏检的审计盲区)
16. [数字与 SI 单位误斜体、纯实测数值滥用等宽字体及英文作者误用仿宋](#16-数字与-si-单位误斜体纯实测数值滥用等宽字体及英文作者误用仿宋)
17. [长 URN/命名空间列表大河、表格单字孤行与短代码块跨页残段治理](#17-长-urn命名空间列表大河表格单字孤行与短代码块跨页残段治理)
18. [DOCX/PDF 元数据、WPS 追踪指纹（`custom.xml`）与学术时间线一致性净化](#18-docxpdf-元数据wps-追踪指纹customxml与学术时间线一致性净化)
19. [Microsoft Edge（Adobe Acrobat 引擎）客户端自动超链接误识别与内网明文 `http://` 死链治理](#19-microsoft-edgeadobe-acrobat-引擎客户端自动超链接误识别与内网明文-http-死链治理)
20. [CJK 两端对齐“均匀拉散行”绕过单缝 `widegap` 与同页双代码块误屏蔽正文盲区](#20-cjk-两端对齐均匀拉散行绕过单缝-widegap-与同页双代码块误屏蔽正文盲区)
21. [二元运算符不对称去空格、跨行数字-单位断开、行首斜杠与段末/表格单字孤行治理](#21-二元运算符不对称去空格跨行数字-单位断开行首斜杠与段末表格单字孤行治理)
22. [图片段落漏设单倍行距与 `snapToGrid="0"` 导致 50% 隐形撑高踢页](#22-图片段落漏设单倍行距与-snaptogrid0-导致-50-隐形撑高踢页)
23. [画布过宽 + 缩窄嵌入引发印刷微字，以及图内描述性脚注污染](#23-画布过宽--缩窄嵌入引发印刷微字以及图内描述性脚注污染)
24. [拓扑图竖向连线穿透泳道标题栏与悬垂图标文字](#24-拓扑图竖向连线穿透泳道标题栏与悬垂图标文字)
25. [图表统计口径与正文文本漂移（图文数值不一致）](#25-图表统计口径与正文文本漂移图文数值不一致)

---

## 1. “行尾一大截空白，但按退格直接删到前面汉字”的真相

- **现象**：中文段落里紧跟一个较长的英文/代码标识符（如 `并切回站立态MARIO_STATE=0）。`），画面上在 `态` 后面空出一大截，看起来像打了十几个空格；但在 Word 里把 `MARIO_STATE=0` 删掉，按退格键立刻删到 `态`，中间根本没有空格。
- **根因**：
  1. Word 默认开启西文词完整保护（`w:wordWrap` 未设或为 `1`），不允许在拉丁词中间折行；
  2. 当段落设为**左对齐（`LEFT`）**且行尾剩余宽度装不下整个标识符时，Word 把整个词推到下一行，行尾出现巨大空白；
  3. 当段落设为**两端对齐（`JUSTIFY`）**但未关 `w:wordWrap` 时，Word 把长词推到下一行后，会把当前行剩余文字和手工空格强行拉宽，形成触目惊心的“大河空洞（Justification Rivers）”。
- **正确解法（原生零副作用）**：
  - 写入原生 `<w:jc w:val="both"/>` + `<w:kinsoku w:val="1"/>` + `<w:overflowPunct w:val="1"/>` + `<w:autoSpaceDE w:val="1"/>` + `<w:autoSpaceDN w:val="1"/>`（密集长代码报告叠加 `<w:wordWrap w:val="0"/>`）；
  - 清理中英文/中数字边界的手工普通空格，交由 Word 原生 `autoSpaceDE`/`autoSpaceDN` 提供固定均匀、不会被两端对齐拉宽的微距；
  - **绝对不要**插入零宽空格（`\u200b`）、软连字符（`\u00ad`）或不间断空格（`\u00a0`），Word 导 PDF 常把 `\u200b` 渲染为明显伪空格，且会破坏退格/复制体验。

---

## 2. ECMA-376 / ISO-29500 OOXML 子元素严格顺序

`python-docx` 允许随意 `.append()` XML 节点，但 Word 严格模式和 `docx` 技能的 `validate.py` XSD 校验要求 `<w:pPr>`、`<w:tblPr>`、`<w:tcPr>`、`<w:style>` 内部子元素严格按顺序排列：

- **`CT_PPr` 关键顺序**：
  `pStyle → keepNext → keepLines → pageBreakBefore → framePr → widowControl → numPr → suppressLineNumbers → pBdr → shd → tabs → suppressAutoHyphens → kinsoku → wordWrap → overflowPunct → topLinePunct → autoSpaceDE → autoSpaceDN → bidi → adjustRightInd → snapToGrid → spacing → ind → contextualSpacing → mirrorIndents → suppressOverlap → jc → textDirection → textAlignment → textboxTightWrap → outlineLvl → divId → cnfStyle → rPr → sectPr → pPrChange`
- **`CT_Style` 关键顺序（老 `.doc` 模板高频报错点）**：
  `name → aliases → basedOn → next → link → autoRedefine → hidden → uiPriority → semiHidden → unhideWhenUsed → qFormat → ...`
  - 老 `.doc` 转换成的 `.docx` 经常把 `<w:uiPriority>` 放在 `<w:qFormat>` 或 `<w:semiHidden>` 之后，且 `<w:style>` 内的 `<w:pPr>` 也常乱序；按上述顺序同时重排 `style` 与 `pPr` 即可无损修复。
- **`word/settings.xml` 与 `<w:shd>` 常见遗留违规**：
  - `<w:uiCompat97To2003/>` 违反 ISO-29500 `CT_Settings`，安全移除（保留全部 `<w:compat>`）；
  - 所有 `<w:shd>` 必须显式带有 `w:val="clear"`（缺失 `w:val` 会触发 `CT_Shd` XSD 报错）；
  - 打包 `.docx` 时过滤全部 `filename.endswith("/")` 目录项，避免云端预览或严格校验器报错。

---

## 3. 外黑框大表格（学校报告模板常见）的两大 Word 坑

许多高校实验报告模板把整个正文放在一张 1 列（或 2 列合并）的外黑框大表格 `Table 0` 中：

1. **坑一：单个表格单元格内部的分页符会被 Word 吞掉**
   - 在单元格里给段落加 `page_break_before=True` 或插入 `<w:br w:type="page"/>` 通常不生效。
   - **解法**：在 `Table 0` 中复制一行同宽、无内部横线的跨列合并新行 `w:tr`，将需要另起一页的标题放在新行首段并设置 `page_break_before=True`。
2. **坑二：嵌套表格忽略 `<w:tblHeader/>` 重复表头**
   - 把内容子表嵌套在 `Table 0` 单元格里时，一旦嵌套表跨页，Microsoft Word **不会**在下一页自动重复表头。
   - **解法**：通过合理分页与紧凑行距/图宽，确保每张嵌套表**整表落在同一页内**，再用 `pdfplumber` 断言每张表的页码唯一。

---

## 4. `w:wordWrap="0"` 适用边界与美学收口检查

- **何时开启 `w:wordWrap="0"`**：文档内充斥大量超长无空格代码标识符（如 `self.LUCKY_IS_DISPLAY`、`MARIO_STATE=0`）的实验报告，直接加 `fix_docx_cjk.py` 默认模式。
- **何时关闭 `w:wordWrap="0"`（`--no-wordwrap0`）**：正式本科/研究生毕业论文，文中含大量短英文缩写（`SSH`、`IP`、`VXLAN`、`BGP`）与图表号（`表5-1`）。此时全局开 `wordWrap="0"` 会机械撕裂短词与数字；应采用“清理中英边界手工空格 + `autoSpaceDE/DN` + `kinsoku` + `overflowPunct` + 语序微调”的无损方案，且**绝不在英文参考文献上开 `wordWrap="0"`**。
- **开启 `wordWrap="0"` 后的收口检查**：用 `audit_docx_layout.py` 扫出并微调 1–2 字或列宽以消灭：
  - 单字母孤儿（`Fals / e`、`（M / ario1.py`）；
  - 数字/符号断开（`（+ / 30分）`、`10 / 0`）；
  - 图表号断开（`如图 / 2-4`、`图2 / -3`）；
  - 函数名与空括号分离（`update_game / ()`）。

---

## 5. 封面下划线右端齐平技巧

- 不要肉眼估测空格数量，直接用 `pdfplumber` 读取第 1 页所有水平线段 `x1` 坐标：
  ```python
  ulines = [l for l in page.lines if abs(l["top"] - l["bottom"]) < 2 and (l["x1"] - l["x0"]) > 100]
  print([round(l["x1"], 1) for l in ulines])
  ```
- 将所有下划线 `x1` 调至相互偏差 ≤ 2 pt（理想为 `0.0 pt`）即可视觉完美齐平；若封面本身是 2 列表格，按 `CT_TcBorders` 规范顺序仅保留第 2 列底边框（`bottom="single"`），其余边均设 `nil`。

---

## 6. 自绘流程图的防坑指南（Matplotlib 与白边裁切）

- 中文字体优先选用 `Microsoft YaHei`（自带常规与粗体且字形全），避免 `SimHei` 缺失粗体警告；
- `FancyBboxPatch(..., boxstyle="round,pad=P")` 的外框会向四周各膨胀 `P`，务必保证相邻框净空 `gap >= 2*pad + 0.04`，防止箭头 **180° 反向翻转**；
- **必须裁除多余上下白边**：Matplotlib 固定 `ylim` 与默认 `pad_inches` 常在图片上下残留 100–350 px 纯白像素，插入 Word 后既拉大图与图注之间的空隙，又容易把紧随其后的小标题/表格顶到下一页形成大留白。使用 `scripts/trim_figure_margins.py --input diagrams/ --pad 24` 统一裁至 24 px 净边距（保留 300 DPI）。

---

## 7. 双面打印与跨套件（Word / WPS）页数余量

- 模板若有“第 1 页封面 + 第 2 页空白页（双面打印背面）+ 第 3 页起正文”，切勿在封面底部字样前误加分页符；
- 对单页收敛页面（如单页中英文摘要、单页目录、单页参考文献）及有总页数上限的文档，底部保留 **15–45 pt（约 1–2 行）安全缓冲**，防止在 WPS Writer 或不同系统字库下因微弱行高差异溢出到下一页。

---

## 8. 中文文档网格（`docGrid`）引发的三大“莫名大间距”陷阱

许多从旧 `.doc` 或高校模板继承来的 `.docx` 在 `<w:sectPr>` 中带有中文行网格（常见 `<w:docGrid w:type="lines" w:linePitch="312"/>`，每网格行 `15.6 pt`），会隐蔽地破坏多处间距：

1. **陷阱一：表后/代码块后的普通空段被撑大为 `~20 pt`（整行大白条）**
   - `python-docx` 为防止两张相邻表格合并，常在表后插入 `doc.add_paragraph()`；在 `docGrid` 下，哪怕设 `line_spacing=1.0`，它仍会吸附到 `15.6 pt + space_after ≈ 20 pt`！
   - **解法**：编写紧凑隔离段（或运行 `fix_docx_cjk.py --fix-table-spacers`）：设置 `<w:snapToGrid w:val="0"/>` + `WD_LINE_SPACING.EXACTLY` `6 pt` + `space_before/after=0` + `w:sz=8`（4 pt）。
   - **占位框特殊处理**：虚线截图占位框下方**不要**插空段，直接衔接居中图注（图注设 `space_before=4pt`），这样占位框内段落的 `keep_with_next=True` 才能真正把框和图注绑定在一起。
2. **陷阱二：五号（`10.5 pt`）目录与参考文献在 `1.5` 倍行距下被撑成 `23.4 pt`**
   - 吸附网格后 `10.5 pt × 1.5` 不是 `15.75 pt`，而是 `15.6 × 1.5 = 23.4 pt`（高达字号的 2.23 倍！），直接导致目录溢成 2 页或 15 条参考文献多出 3 条尾巴页。
   - **解法**：对目录样式与参考文献条目关闭 `snapToGrid="0"`，改用精确行距（如参考文献 `EXACTLY 17.2 pt` + `space_after 6.8 pt`；目录 `wdStyleTOC1/2/3` 关闭 `DisableLineHeightGrid=$true` + 精确 `13.6–15.0 pt`）。
3. **陷阱三：占位框内用 `\n...\n` 假空行导致垂直偏心且虚胖**
   - 当占位文字折成 2 行时，前后加 `\n` 会让框膨胀至 4 行高度且视觉偏上。改为 `cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER` + 对称单元格上下边距（如 `top=180, bottom=180` dxa）。

---

## 9. 正文页底异常留白的 5 大根因与系统消除法

排查页底比正常正文页多出 1.5–8 行空白（用 `audit_docx_layout.py --report-gaps --max-bottom-gap 36` 一键扫描定位）：

1. **表格过度捆绑行**：若对多行表同时给 `r_idx == 0` 和 `r_idx == 1` 设 `keep_with_next=True`，会把“表题 + 表头 + 第 1 行 + 第 2 行”锁成 `~150 pt` 不可拆块，只要页底剩余 `< 150 pt` 就会踢走整表留下巨洞。**正确做法**：可拆表仅给表头行 `r_idx == 0` 设 `keep_with_next=True`（杜绝孤立表头即可）；同时通过适度微调表垂直内边距（`44–92 dxa`）与前置图宽，优先让全稿三线表自然整表落地单页、零跨页拆分。
2. **长段落尾接代码块设 `keep_with_next`**：在 Word 中，表格前的段落若设 `keepNext`，Word 倾向把**整个长段落 + 表格首行**一起推到下一页，造成 `100+ pt` 页底留白。**正确做法**：仅对短引导句（`<= 45` 字，如 `核心配置片段如下：`）绑定 `keep_with_next`，超过 1 行的长段不绑定。
3. **折行代码块装进单行 `cantSplit` 单元格**：例如 4 条超长命令各自折成 2 行（实际 8 视觉行、`~105 pt`），若因“行数 `<= 10`”放进单行不可拆表格，就会留下 `50–100 pt` 页底空洞。**正确做法**：按估算视觉行数（如 `>= 4` 行且视觉超过 `5` 行）拆成逐行无内横线表（`line_spacing=1.00`，每行 `cantSplit`，仅锁定首 1–2 行与末 2 行防残行）。
4. **大图紧跟短引语导致图前 `100–185 pt` 留白**：先总述并紧接大架构图/时序图时，若页底空间装不下整张图，Word 会把整张图踢到下一页并留下大片空白。**正确做法**：将紧跟在图后的机制说明/各平面职责段落调至图前（先完成文字阐述，句尾引出“如图 X-Y 所示”，再紧接图示），并裁除图片白边 + 微调图宽。
5. **末页 1–5 行孤立尾巴与章节起页策略**：正文第 `1`–`N` 章之间自然连续衔接，关闭正文 `widowControl`；`参考文献`、`致谢` 独立另起新页留白（符合高校毕业论文常规视觉习惯）。

---

## 10. 旧模板 `compressPunctuation` 导致 URL 整条踢行与封面兼容

- 许多旧 `.doc` 封面模板在 `word/settings.xml` 中自带 `<w:characterSpacingControl w:val="compressPunctuation"/>`。在此模式下，Word 会拒绝在 URL 的连字符 `-` 处折行，把整条 `https://www.rfc-editor.org/rfc/rfc8365` 踢到下一行，在上一行行尾留下明显假空白。
- **解法**：将 `characterSpacingControl` 改为 `doNotCompress`（`fix_docx_cjk.py --fix-url-wrap`）。
- **必须联动检查的两件事**：
  1. 切换 `doNotCompress` 后全角冒号不再被压缩，若封面表格第 1 列偏窄（如 `1610 dxa`），`指导教师：` 可能被挤成 2 行撑破单页封面，需同步适度加宽第 1 列（如 `1820 dxa`）并用 `pdfplumber` 复核封面单页；
  2. 必须在 Word COM 刷新目录**之前**先写入 `doNotCompress`，确保目录页码与最终渲染 100% 一致。

---

## 11. 参考文献（`GB/T 7714`）中英混排对齐、悬挂制表符与长 URL 拉伸治理

1. **严禁中英文对齐策略分裂**：不要“中文两端对齐、英文左对齐”，否则英文条目的非末行右端参差不齐，与中文条目放在一起一眼可见留空。全部 `[1]`–`[N]` 统一使用 `WD_ALIGN_PARAGRAPH.JUSTIFY`。
2. **必须用悬挂制表符而非普通空格分隔 `[N]`**：普通空格会让 `[1]`–`[9]`、`[10]`–`[N]` 与回行左侧不在同一条垂线上。统一写为 `[N]\t正文`，并设置 `left_indent = Pt(21)`、`first_line_indent = Pt(-21)` 与 `<w:tabs><w:tab w:val="left" w:pos="420"/></w:tabs>`（可用 `fix_docx_cjk.py --fix-refs` 一键修复）。
3. **消灭两端对齐下长 URL 片段引发的英文大河（`13–17 pt` 词距）**：
   - Word 即使在 `doNotCompress` 下也只会在 `-` 处折断 URL，不会在 `/` 处折断；因此类似 `editor.org/rfc/rfc6241.`（约 `93 pt`）的整段掉行时，会把上一行仅有的 6–7 个英文空格拉成 `12–17 pt` 大缝；
   - **高雅学术解法**：对 IETF RFC、ISO/IEEE 等拥有官方永久 DOI 的技术标准，优先按 `GB/T 7714—2025` 著录为标准文献 `[S]` 并附永久 `DOI: 10.17487/RFCxxxx.`（符合 RFC 7669 官方规范），仅对无 DOI 的纯在线文档（`[EB/OL]`）保留完整 URL；同时保持 `snapToGrid="0"` + `EXACTLY 17.2 pt` 行距 + `space_after 6.8 pt`（`dy = 24.0 pt > 22.0 pt` 便于坐标审计区分段落边界）。
4. **验收标准**：运行 `audit_docx_layout.py` 核查参考文献专项指标——`tx0_spread <= 2.0 pt`（理想 `0.0 pt`）、`ref_rgaps = 0`、`ref_widegaps(>6.8pt) = 0`。

---

## 12. 学术三线表窄列拉伸与行内等宽代码视觉等高

- **窄单元格说明列统一左对齐**：三线表说明列若混排较长英文术语（如 `Designated Forwarder`、`Ingress Replication`），两端对齐常把汉字强行拉成稀疏字距（如 `执 行 指 定 转 发 者`）；将三线表数据说明列统一设为左对齐即可根除。
- **行内等宽代码视觉等高**：`Consolas` 在同字号下 x-height 与字符宽均大于宋体/Times New Roman；正文小四（`12 pt`）中行内代码宜设为 `10.5 pt`（超过 35 字符的超长路径/标识符设为 `9.5 pt`），既视觉等高又显著减少行尾折行压力。

---

## 13. 单页目录（TOC）配置与 Word COM 刷新终态顺序

- 通过 Word COM 配置内置目录样式时，应使用**语言无关的 `WdBuiltinStyle` 枚举整数**（`wdStyleTOC1=-20`、`wdStyleTOC2=-21`、`wdStyleTOC3=-22`），避免中英文版 Word 样式名差异（`"目录 1"` vs `"TOC 1"`）；关闭 `DisableLineHeightGrid = $true` 并设精确行距（如 `15.0 / 13.6 / 13.6 pt`）即可将 40+ 条三级目录稳定收敛至单页。
- **关键后处理顺序**：Word COM 执行 `$doc.Save()` 后会重新写入旧版 `<w:uiCompat97To2003/>`、`styles.xml` 节点乱序与 ZIP 目录项。因此自动化构建必须严格执行五段式流水线：
  1. `python-docx` 生成原始 `.docx`；
  2. **首次 OOXML 后处理**（重排节点、写入 `doNotCompress`）；
  3. **Word COM 刷新目录与域并保存**（基于最终 `doNotCompress` 版面计算 100% 准确页码）；
  4. **二次 OOXML 终态后处理**（清除 Word COM 回写的 `uiCompat97To2003`、乱序节点与 ZIP 目录项，含 Windows Defender 瞬时文件锁重试）；
  5. **Word COM 以只读模式（`ReadOnly=$true`）打开导出验证 PDF**，确保落盘 `.docx` 保持 100% 纯净并随时通过 `validate.py` 严格 XSD 校验。


---

## 14. OMML 公式在 WPS 中变 `[?]` 缺字方框与 PDF 空 CMap 的根因及终极解法

- **现象**：在 `python-docx` 中手写或通过工具生成原生 OOXML OMML 公式（`<m:oMathPara>` / `<m:oMath>`），采用标准 `<m:sty m:val="i"/>`（或省略 `<m:sty>` 的默认数学斜体）+ `Cambria Math` 字体。用部分 PDF 光栅器看渲染图似乎正常，但一在 **WPS Writer**、浏览器 PDF 查看器中打开，所有斜体数学变量（如 `t`、`T`、`τ`）全部变成 **`[?]` 缺字方框**，且从 PDF 复制公式时变量彻底丢失（`pdfplumber` 提取为空串 `''`）！
- **深层根因**：
  1. OMML 数学斜体引擎在渲染默认斜体/ `<m:sty m:val="i"/>` 时，会把普通 ASCII/希腊字母（`t` `0x74`、`T` `0x54`、`τ` `0x3C4`）自动重映射到 Unicode 扩展平面（SMP）的 Mathematical Alphanumeric Symbols（`U+1D461`、`U+1D447`、`U+1D70F`）；
  2. WPS Office 导出 PDF 或在不同字库环境下渲染 `Cambria Math` 子集时，这些 SMP 码位常缺失 `ToUnicode` CMap 或缺少有效字形回退，导致界面直接呈现 `[?]` 豆腐块；
  3. **次生 XSD 坑**：即使改用了正常文本模式 `<m:rPr><m:nor/></m:rPr>`，WPS/Word COM 在刷新目录并执行 `$doc.Save()` 时，仍可能在 `<m:nor/>` 节点下自动补写 `<m:sty m:val="p"/>`、`<m:scr>` 或 `<m:lit>`，直接触发 ECMA-376 `CT_RPR` 互斥约束导致 `validate.py` 严格 XSD 校验失败！
- **终极零副作用解法**：
  1. 对 OMML 内所有 `<m:r>` 启用正常文本模式 `<m:rPr><m:nor/></m:rPr>`（彻底关闭 SMP 扩展区重映射），并将 `<w:rPr>` 字体统一设为标准 BMP 字体 **`Times New Roman`**，仅对数学变量（`t`、`T`、`τ` 等）显式加 `<w:i/><w:iCs/>`（数字、运算符、期望算子 `E`、大写 `Δ`、下标 `SNMP`/`net` 保持正体），同时完好保留 `<m:f>` 堆叠分式与 `<m:sSub>` 真下标（可直接运行 `fix_docx_cjk.py --fix-omml` 一键转换）；
  2. 在二次 OOXML 终态后处理中，自动删除 `<m:nor/>` 同级下的互斥 `<m:sty>`/`<m:scr>`/`<m:lit>`，保证 100% 通过 `validate.py` XSD；
  3. **验收必须双重核验**：不能只看渲染缩略图，必须同时运行 `audit_docx_layout.py --strict-omml` 确认 `broken/empty=0`、`smp(>U+FFFF)=0`、`cambria_chars=0` 且 `pdfplumber` 提取的字符为真实 BMP `0x74`/`0x54`/`0x3c4`。

---

## 15. `docGrid` 1.5 倍行距下固定 `dy < 22 pt` 导致 73% 正文行漏检的审计盲区

- **现象**：旧版 `audit_docx_layout.py` 报告 `body_rgaps=0 | widegaps=0 | fig_splits=0 | ALL CHECKS PASSED!`，但人工翻阅 PDF 却在正文中肉眼看到 `12.0 pt` 拉伸大河与 `如表 / 5-4` 跨行拆断。
- **根因**：中文高校论文模板常带 `<w:docGrid w:linePitch="312"/>`（单网格行 `15.6 pt`），在正文 `1.5` 倍行距下，相邻两行基线间距实测为 **`dy = 23.4 pt`**（含上标或混排时高达 `24.4–26.4 pt`）。硬编码 `if dy < 22.0:` 会将超过 **72.8%** 的连续正文行对直接跳过！
- **解法**：`audit_docx_layout.py` v3 已改为从 `word/document.xml` 的 `<w:docGrid w:linePitch>` 动态推算连续行距上限 `max_body_dy = max(22.0, round(line_pitch_pt * 1.75, 1))`（如 `312 dxa → 27.3 pt`），并同步从 `<w:pgMar w:left>` 动态读取页面左边距，彻底消除高行距正文盲区（亦支持 `--max-body-dy` 与 `--widegap-threshold` 手动微调）。

---

## 16. 数字与 SI 单位误斜体、纯实测数值滥用等宽字体及英文作者误用仿宋

1. **数字与 SI 单位误斜体（违背 `GB/T 3102.11` / `ISO 80000`）**：
   - 编写 Markdown→DOCX 行内公式解析器（如 `$T = 5\text{ s}$`、`$15\text{ s}$`、`$30\text{ s}$`）时，若正则只匹配 `T = N\text{ s}` 而将独立 `$15\text{ s}$` 丢进兜底 `italic=True` 分支，就会出现 `5 s` 正体而紧邻的 `15 s`、`30 s` 全斜体的低级错误。
   - **解法**：解析器必须将数字、SI 单位、`\text{...}`、期望算子 `E`、大写 `Δ` 及运算符严格设为正体，仅单字母变量与小写希腊变量设为斜体；`audit_docx_layout.py` v3 已内置 `italic_si_units` 启发式巡检自动抓虫。
2. **表格与正文纯物理实测数值滥用等宽代码字体**：
   - 许多作者在 Markdown 里习惯把实测数字也包在反引号内（如 `` `4672.40` ``、`` `134.3×` ``），导致同一张学术三线表内理论值用 `Times New Roman` 衬线体、相邻实测值却用 `Consolas` 无衬线等宽体，视觉极度割裂。反引号仅应用于真实命令、路径、配置关键字与代码标识符，纯测量数值统一用正体 `Times New Roman`。
3. **英文摘要作者行误套中文字体**：
   - 复用中文摘要作者行渲染函数时，容易把英文作者行（如 `Communication Engineering  WU Jun-hui`）也硬编码为 `仿宋`，呈现细瘦怪异的仿宋西文字形；英文题目、英文作者行与英文摘要必须统一指定 `Times New Roman`。

---

## 17. 长 URN/命名空间列表大河、表格单字孤行与短代码块跨页残段治理

1. **长 URN / 命名空间列表强行两端对齐产生 `12 pt` 大河**：
   - 如 `• urn:nokia.com:srlinux:chassis:interfaces（协同 interfaces-vlans 与 interfaces-nbr 子模块）`，无空格超长前缀 + 模块名掉行后，剩余少量汉字会被 `JUSTIFY` 拉散出 `9–12 pt` 巨缝。`fix_docx_cjk.py` v3 已自动识别以长 `urn:` / URL / 路径开头的列表项并保持左对齐。
2. **学术三线表多行单字孤行**：
   - 当某列恰好比内容短 1 个字符时，极易出现 `平均耗 / 时`、`40 余 / 行）`、`2.31 s 清 / 除` 等刺眼单字孤行；通过微调列宽权重（±0.2–0.4 相对权）或精简 1 字即可让整表紧凑美观且稳居单页。
3. **短代码块 `3+2` 拆页与 `except:` 2 行残段**：
   - 若将 `>= 4` 行的所有代码块一刀切拆表跨页，5 行配置块易被切成 `3+2` 跨页；而长 Python 代码块若在 `except:` 后分页，会把 2 行异常体孤立在下一页顶部。建议 `<= 6` 行短代码块保持单单元格 `cantSplit` + `snapToGrid=0` 整块落页，长代码块拆表时额外对 `except:`/`else:`/`finally:` 子句头绑定 `keep_with_next`。

---

## 18. DOCX/PDF 元数据、WPS 追踪指纹（`custom.xml`）与学术时间线一致性净化

- **常见隐蔽泄露**：
  1. 用 WPS/Word COM 刷新目录并保存后，`docProps/core.xml` 会写入本机操作系统登录名与当天构建日期，`docProps/app.xml` 会写入 WPS 内部版本 GUID 及失真字数统计（如 `<Words>85</Words>`），`docProps/custom.xml` 会注入 `KSOProductBuildVer` 与 `ICV` 追踪字段；
  2. 导出的 PDF 会在 `/CreationDate`、`/ModDate`、`/Creator` 及 XMP 元数据包中留下 WPS 标识与真实构建日期。
- **一键净化方案**：
  - 使用 `fix_docx_cjk.py --sanitize-metadata --author "<作者>" --title "<题目>" --created <ISO> --modified <ISO> --zip-date "<YYYY-MM-DD HH:MM:SS>"` 自动重写 `core.xml`/`app.xml`、安全删除 `docProps/custom.xml` 并联动剔除 `[Content_Types].xml` 与 `_rels/.rels` 中的残留引用（确保严格 XSD `validate.py` 通过），同时在内存中通过 `BytesIO` 一次落盘规避 Windows Defender 瞬时文件锁；
  - 导出 PDF 后可用 `pypdf` 覆写 `/Author`、`/Creator`、`/CreationDate`、`/ModDate` 并移除 XMP 残留，再用 `audit_docx_layout.py --check-metadata --forbid-year <YYYY>` 做交付前终检。

---

## 19. Microsoft Edge（Adobe Acrobat 引擎）客户端自动超链接误识别与内网明文 `http://` 死链治理

- **现象**：用 Microsoft Edge 打开本地导出的论文 PDF 时，正文中的脚本文件名（如 `init-hosts.sh`、`telemetry_self_heal.py`）、镜像名（`quay.io/...`、`ghcr.io/...`）或命名空间（`urn:nokia.com:...`）在鼠标悬停时突然变成可点击超链接，点击后跳转到 `file:///.../init-hosts.sh` 并报错 `ERR_FILE_NOT_FOUND`。
- **取证真相（客户端启发式而非 DOCX/PDF 缺陷）**：
  1. 核查 DOCX `word/*.xml` 与 `**/*.rels` 为 0 个 `<w:hyperlink>` 与 0 个外部关系，PDF 全页 `/Annots` 仅在目录页存在内部 `/Dest` 跳转，正文为 100% 纯字形 `Tj`/`TD`；
  2. 真正原因在于 **Microsoft Edge 内置 PDF 查看器采用 Adobe Acrobat 引擎**，其客户端启发式功能 *"Create links from URLs"* 会在渲染时动态扫描文本层并匹配无协议头的 `<label>.<IANA-TLD>`（如 `.sh`=圣赫勒拿 ccTLD、`.py`=巴拉圭 ccTLD、`.io`、`.com`）；在本地 `file:///` 源下被解析为相对文件路径从而触发 `ERR_FILE_NOT_FOUND`（而 Chrome PDFium `CPDF_LinkExtract` 严格要求 `http://`/`https://`/`www.` 前缀，不会误链）。
- **7 种 PDF/DOCX 规避方案实测边界（切勿走弯路）**：
  - **无效方案**：DOCX 拆分 `<w:r>` run、对 `.` 设置 `<w:spacing>`（`0.1–1.0 pt`）、PDF 拆分 `TJ`/`TD` 或 `BT ... ET` 文本对象——渲染器仍按字形坐标重构连续文本 `init-hosts.sh`，全部无效；
  - **高危反模式（严禁使用）**：
    - 矢量圆点 + `/Span <</ActualText (.)>>`：导致 `pdfplumber`/`pypdf` 提取丢失 `.` 变成 `init-hosts sh`，且 Acrobat 仍解析 `/ActualText`；
    - 覆盖无 `/A` 无 `/Dest` 的空 `/Subtype /Link` 注释：直接违反 ISO 32000 / PDF/UA 规范并可能留下悬停小手图标；
    - 插入 `\u200b`（ZWSP）或形似点 `․`（`U+2024`）：前者在 Word/WPS 导 PDF 时渲染为可见伪空格，后者破坏 `Ctrl+F` 搜索与终端命令复制。
- **正确治理策略（`audit_docx_layout.py --check-links`）**：
  1. **必须清理的真缺陷（FAIL `dead_private_urls`）**：正文里凡带有显式 `http://` 或 `https://` 协议头且指向内网/回环地址（`10.x`、`127.x`、`192.168.x`、`172.16–31.x`、`localhost`）的 URL（如 `http://172.20.20.42:9090`），会被**所有** PDF 阅读器（Chrome/Edge/Acrobat/WPS/Preview）自动转为必然打不开的死链——应去掉协议头改写为 `172.20.20.42:9090`；
  2. **合法技术标识符保持纯净 ASCII**：对非参考文献页中的 `.sh`/`.py`/`.io`/`.com` 等 IANA TLD 文件名/镜像/URN，`--check-links` 仅输出 **`[INFO edge_autolink]`** 提示说明阅读器行为，不作报错，更严禁破坏原文 ASCII 编码；同时核查 PDF `/Annots` 拦截任何违规空 `/Link` 注释。

---

## 20. CJK 两端对齐“均匀拉散行”绕过单缝 `widegap` 与同页双代码块误屏蔽正文盲区

- **盲区一：CJK 均匀拉散行（`avg_cjk_gap ≥ 2.2 pt`）完美逃过单缝 `widegap > 7.5 pt` 检测**
  - **现象**：行尾紧跟较长不可断英文/IP/MAC/时间戳/函数名（如 `（10.10.20.13，VLAN 20）`、`gNMIclient`、`vxlan1.50001。`、`trigger_remediation()`）被踢到下一行后，Word 两端对齐把 40–85 pt 的余量**均匀平摊到每一个相邻汉字之间**，单个字距只有 `2.2–4.0 pt`（未触及 `7.5 pt` 阈值），但在页面上整行汉字肉眼松散刺眼，甚至引发连续 3 行多米诺骨牌式拉散。
  - **解法**：`audit_docx_layout.py` v3.1.0 新增 **`--max-cjk-stretch`**（默认 `2.2 pt`），对所有非段末正文行（含跨页延续的页底末行）中 `>= 4` 对相邻汉字计算 `avg_cjk = mean(b["x0"] - a["x1"])`，超标直接作为 FAIL 项报出触发下一行折行的罪魁 token；修复时只需精简/微调当前行 2–4 个冗余字把长 token 拉回或提前自然换行即可，不改变全稿总页数。
- **盲区二：同页双代码块触发 `_detect_excluded_block_bboxes()` 误合并为假“三线表”**
  - **现象**：若同一页出现 2 个带底纹和上下细线的代码块（例如页顶 3 行续接代码块 + 页中 1 行单行代码块），旧版 `_detect_excluded_block_bboxes()` 收集全部 `width > 250 pt` 的水平细线后，会把代码块 1 的顶线、底线与代码块 2 的顶线误拼成一张高达 `400+ pt` 的假“三线表”包围盒，导致两段代码块之间的**全部正文段落被审计脚本静默屏蔽**！
  - **解法**：v3.1.0 在收集三线表横线前，先剔除所有落在 Step 1 阴影块顶/底边缘 `±3 pt` 内的边框线，并严格要求三线表三道横线的左右起止坐标一致（`abs(x0_0 - x0_2) < 6` 且 `abs(x1_0 - x1_2) < 6`）且中间不含章节大标题，彻底根除同页多代码块屏蔽正文的盲区。

---

## 21. 二元运算符不对称去空格、跨行数字-单位断开、行首斜杠与段末/表格单字孤行治理

1. **二元运算符不对称去空格（`主机+ 3 个`、`容器+ gNMIc`、`模板渲染+ Python`）**
   - **根因**：旧版 `clean_prose_text()` 的正则 `([\u4e00-\u9fff])[ ]+([A-Za-z0-9_.\'\[+\-≥≤×/])` 一刀切删掉了汉字与 `+` 之间的空格，却保留了 `+` 与后续数字/英文之间的空格，形成视觉刺眼的左紧右松（`主机+ 3`、`模板渲染+ Python`）。
   - **解法**：`fix_docx_cjk.py` v3.1.0 改用正向前瞻 `[+\-≥≤×/<>~](?=[A-Za-z0-9_.])`：仅当一元符号/路径前缀紧贴字母/数字/点号（如 `+30`、`-1`、`/interface`、`~0.5`）时收紧左侧空格；凡两侧带空格的二元运算符（`主机 + 3 个`、`容器 + gNMIc`、`通常 > 18 GB`）严格保留对称空格。
2. **跨行数字-单位断开（`unit_splits`，如摘要 `0.393~0.492 / ms`、表格 `WSL2 10 / GB）`）**
   - 科技论文规范要求数值与其物理单位严禁跨行拆开。`audit_docx_layout.py` v3.1.0 已覆盖**摘要、正文与三线表/网格表全部单元格**（通过垂直空白栅格自动识别三线表列界），拦截行尾 `\d$` 紧接次行行首 SI/存储/速率单位（`ms|s|GB|GiB|MiB|MB|KB|Mbps|Gbps|bps|Hz|kHz|MHz|GHz|B|字节|比特|×`）的断行；修复时微调摘要 1–2 字或适度加宽对应表格列宽。
3. **行首斜杠折行（`leading_slash_wraps`，如 `/企微机器人`、`/出向流量`）**
   - Word 在 `中文A/中文B` 之间允许把 `/` 踢到下一行行首，既破坏可读性也不够正式；在正式学术文本中改为“钉钉或企微”“出入向”即可同时消除行首斜杠与连带孤行。
4. **段末与三线表单元格 1 字孤行（`[HINT orphan]` / `--strict-orphans`）**
   - 如段末孤留 `案：`、`变。`、`留；`、`目）。`，或三线表窄列尾行孤留 `算）`、`载）`、`由`、`本`、`测`。`audit_docx_layout.py` 默认输出 `[HINT orphan]` 供审校微调列宽或删改 1–2 字，交付高标准终稿时可附加 `--strict-orphans` 将其升级为强制门禁。

---

## 22. 图片段落漏设单倍行距与 `snapToGrid="0"` 导致 50% 隐形撑高踢页

- **现象**：一张高仅 `4.0 cm`（`114 pt`）的原理图，面对页底 `140 pt` 的充足剩余空间却依然被 Word 强行踢到下一页，造成页底出现 `140+ pt` 巨型留白；而只对部分章节图片设置了单倍行距时，其余章节插图却频频异常分页。
- **根因**：新建图片段落默认继承 `Normal` 样式的 `1.5` 倍行距与文档行网格吸附（`snapToGrid`），Word 会把 inline 图片视为行内大字符并按 `1.5×` 分配行盒高度（`114 pt × 1.5 = 171 pt`），凭空多出 `57 pt` 隐形空白。
- **正解**：**全稿每一张**插图段落都必须显式设置单倍行距（`line_spacing = 1.0` / `lineRule="auto" line="240"`）与 `<w:snapToGrid w:val="0"/>`；可使用 `fix_docx_cjk.py --fix-image-paras` 一键批修复，并用 `audit_docx_layout.py --check-figures` 自动拦截遗漏项。

---

## 23. 画布过宽 + 缩窄嵌入引发印刷微字，以及图内描述性脚注污染

- **现象**：原理图在 `1200 px` 宽画布上用了 `9–10 px` 小字，为了塞进页面又在 Word 中缩窄到 `11.8 cm`，结果实测印刷字号仅 `2.5–3.3 pt`，不放大完全看不清；同时图内底部夹带“依据 RFC xxxx…下排按 1:3 绘制”“注：…”或 `LEGEND · SHAPE CARRIES TYPE` 等 AI 风格元文案，导师审阅违和感极强。
- **根因**：按网页大屏分辨率设计 SVG/draw.io，未按 A4 实嵌入幅宽倒推物理字号；把正文解释文字和设计工具元标签错误地放进了图片像素里。
- **正解**：
  1. 主体技术图、拓扑图、多子图与标注截图在 Word 中统一占满版宽（`15.0–15.4 cm`），遇页底余量不足时**调整图前/图后阐释段顺序**而非缩图；
  2. SVG 画布宽收敛至 `840–880 px`（主字号 `14–16 px`、最小 `≥ 11.5 px`）、draw.io 宽 `920–990 px`、Matplotlib 直接按 1:1 物理尺寸 `154 × 64 mm` 出图，保证印刷字号 `≥ 6.0–8.0 pt`；
  3. 彻底清空图内底栏解说脚注、冗长英文眉标与教学式图例，并在纯白底色上按单图语义分配独立克制色板（详见 `references/visual_figure_playbook.md`）。

---

## 24. 拓扑图竖向连线穿透泳道标题栏与悬垂图标文字

- **现象**：使用 draw.io / Matplotlib 绘制多层架构或 Spine-Leaf 拓扑图时，跨层垂直连线直接穿过下层泳道顶部的居中标题文字，或穿过 Cisco/云图标下方悬垂的 `verticalLabelPosition=bottom` 节点名称，甚至穿过链路标签。
- **根因**：顶部水平泳道标题栏横跨所有节点上方，任何上下层连线必然穿行该 Y 区间；图标外挂文本不在形状碰撞盒内，自动布线器（如 `libavoid`）会将其视为空地直接穿行。
- **正解**：
  1. 改用**左置水平标题列**（固定位于最左侧 `x = 0..148`），所有设备卡片与垂直连线严格位于右侧区域，从几何上杜绝纵线穿标题；
  2. 将图标（`pointerEvents=0`）与设备文字封装进同一张带边框的矩形卡片节点，并配合显式端口锚点（`exitX`/`entryX`）、分轨正交通道、T 型节点黑点与 `jumpStyle=arc` 跳跃弧，实现 100% 90° 无穿字布线。

---

## 25. 图表统计口径与正文文本漂移（图文数值不一致）

- **现象**：多子图实验图由脚本从原始 `.csv` 动态算出 `全样本 ±1 SD (±7.24 ms)`，但正文紧邻分析段靠印象手写了 `标准差 5.14 ms`，导致同一页内上下两处数字直接打架。
- **根因**：文字撰写与图表脚本分离，改数或补写解读段时未从同一数据源重算校验。
- **正解**：凡实验类文档与论文，所有均值、样本标准差（统一明确 `ddof=1`）、最值与加速比必须直接由原始 `.csv` 经 Python 脚本一次性汇总输出并交叉核对，定稿高清看图时同步把图内数字与紧邻正文逐项比对。
