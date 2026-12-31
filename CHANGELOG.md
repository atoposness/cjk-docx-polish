# Changelog

本项目记录 `cjk-docx-polish` 五次实战迭代演进（对应 GitHub Releases `v1.0.0`、`v2.0.0`、`v3.0.0`、`v3.1.0`、`v4.0.0`）。

---

## [v4.0.0] — 全链路中文论文/B端/C端写作、去 AI 味印刷级图文与印刷图文体检引擎

将 `cjk-docx-polish` 从单一的“事后排版修复器”升级为覆盖 **从零写作 → 多技能图文协同与截图精准标注 → 原生 OOXML 修复 → 印刷级图文/坐标/字形全门禁验收** 的一体化中文 Word 交付引擎：

### 新增功能与重大升级
1. **四大受众分档交付体系（`thesis` / `report` / `b2b` / `c2c`）**
   - 新增 [references/audience_profiles.md](./references/audience_profiles.md)，系统固化学生学位论文、课程/工程实验报告、B端商业方案/标书/架构书、C端产品手册的文档骨架、排版参数、配图规范与验收红线；
   - `scripts/fix_docx_cjk.py` 新增 **`--preset {thesis,report,b2b,c2c}`** 与 **`--allow-wordwrap0`**，按受众一键装配最优原生修复参数组合；
   - `scripts/audit_docx_layout.py` 新增 **`--profile {thesis,report,b2b,c2c}`**，按受众自动装配页底留白上限、CJK 拉散阈值、OMML 严格模式、链接/元数据/印刷图文体检门禁（所有显式 CLI 参数仍可精准覆盖）。
2. **去 AI 味印刷级图文规范与多技能协同路由**
   - 新增 [references/visual_figure_playbook.md](./references/visual_figure_playbook.md)，沉淀 5 条不可妥协的去 AI 味与印刷可读红线（每图独立克制语义配色、纯白 `#FFFFFF` 无贴纸感底色、零图内长脚注/英文眉标、`14.8–15.4 cm` 满版宽嵌入、实测印刷字号 `6.0–8.0 pt` 倒推公式）、6 套独立克制色板，以及面向 5 类图表的 Antigravity 多技能协同与独立兜底路由（`drawio` MCP、`diagram-design`、`scientific-visualization`、`docx`、`pdf` + 内置标注套件）。
3. **新增 360 DPI 纯白编辑边栏截图精准标注套件（`scripts/annotate_screenshot_kit.py`）**
   - 1:1 真实 A4 厘米坐标系绘图（360 DPI，默认总宽 `15.4 cm`），支持 `right_margin`（左截图 + 右侧纯白编辑边栏 + 正交引线 + 方形编号标）与 `bottom_cards`（满宽截图 + 底部锐角左彩条卡片）双模式；
   - 内置 6 套独立语义配色（`steel_amber` / `teal_terra` / `green_crimson` / `orange_emerald` / `indigo_crimson` / `slate_blue`），同时提供零代码 JSON CLI（`--init-example` / `--spec`，支持 `norm` 归一化坐标与 `px` 像素坐标）与 Python 编程 API；
   - 内置 Matplotlib 渲染器 `get_window_extent()` 逐元素零溢出守卫，任何标注文字超出边界立即报错定位。
4. **新增图片宿主段一键矫正与 `python-docx` 默认 `<w:zoom/>` XSD 修复（`scripts/fix_docx_cjk.py`）**
   - 新增 **`--fix-image-paras`**，自动对正文图片宿主段落强制写入单倍行距（`line="240" lineRule="auto"`）、`snapToGrid="0"`、清除继承首行缩进（`firstLine="0"` 防居中右偏）并在紧邻图注时加 `keepNext="1"`，根治图片继承 `1.5×` 行距上方撑出 50% 隐形大空白的顽疾；
   - 修复 `python-docx` 默认空白模板 `word/settings.xml` 中 `<w:zoom/>` 缺少必填属性 `w:percent` 导致新建文档直接触发严格 OOXML XSD 校验失败的隐患（自动补齐 `w:percent="100"`）。
5. **新增印刷级图文专项体检（`scripts/audit_docx_layout.py --check-figures`）**
   - 动态解析正文有效版心宽度（`text_width_cm`），逐一核查所有正文插图宿主段（`snapToGrid=0`/单倍行距/`firstLine=0`）、嵌入有效分辨率（`--min-fig-dpi`，拦截糊图）、宽幅图嵌入宽度（`--min-fig-width-cm`，提示微缩字号风险）、四角底色亮度（`[INFO tinted_bg]` 提示非纯白浅底贴纸感）；
   - 新增全稿 `图X-Y` / `表X-Y` **分章编号连续性/查重体检**（`cap_seq_issues`）与 **正文交叉引用核查**（`orphan_captions`，捕获从未在正文中提及的孤立图表）。
6. **避坑手册扩充与主技能三模式重构**
   - `references/ooxml_pitfalls.md` 由 21 大避坑扩充至 **25 大避坑速查手册**（新增 #22 图片段继承 `1.5×` 行距与 `docGrid` 隐形撑高、#23 过宽画布+窄幅嵌入导致印刷微缩字号与图内长脚注、#24 正交拓扑图跨层连线穿字与泳道标题防遮挡、#25 数据图表与正文统计口径失同步）；
   - 精简并重构 `SKILL.md` 为三模式入口路由（从零撰写 / 图文重绘与标注 / 成品体检与修复），同步更新 `README.md`。

---

## [v3.1.0] — 多代码块防误屏蔽、CJK 均匀拉散、微排版与 PDF 链接审计升级

基于 35 页毕业论文全页高清对抗审计与 Edge PDF 客户端自动超链接取证，补齐 v3.0.0 的 5 类隐蔽排版/脚本盲区：

### 新增功能与关键修复
1. **修复同页多代码块误合为假“三线表”屏蔽正文的严重盲区（`audit_docx_layout.py`）**
   - `_detect_excluded_block_bboxes()` 在提取三线表横线前，剔除落在阴影块顶/底边缘 `±3 pt` 内的全部水平边框线，并严格校验三道横线起止水平跨度一致（`abs(x0_0 - x0_2) < 6` 且 `abs(x1_0 - x1_2) < 6`）及区间内无章节标题，根除同页双代码块拼出 `400+ pt` 假三线表屏蔽中间正文的问题。
2. **新增 CJK 均匀拉散行检测（`audit_docx_layout.py --max-cjk-stretch`，默认 `2.2 pt`）**
   - 扫描所有非段末正文行（含跨页延续的页底末行）中 `>= 4` 对相邻汉字的平均字距 `avg_cjk`，超标直接作为 FAIL 项报错并定位触发换行的下一行词头，解决长 token 掉行把余量均匀摊到汉字上（`2.2–4.0 pt`）绕过 `widegap > 7.5 pt` 检查的盲区。
3. **新增三项微排版体检（`audit_docx_layout.py`）**
   - **跨行数字-单位断开（`unit_splits`）**：覆盖摘要、正文、网格表及通过垂直空白栅格自动识别列界的三线表单元格，拦截行尾 `\d$` 紧接次行 SI/存储/速率单位（如 `0.393~0.492 / ms`、`10 / GB）`）；
   - **行首斜杠折行（`leading_slash_wraps`）**：拦截非等宽代码、非路径项的正文行以 `/` 开头（如 `/企微`、`/出向`）；
   - **1 字孤行提示与可选门禁（`[HINT orphan]` / `--strict-orphans`）**：检测段末 1 汉字 + 标点孤行与三线表/网格表单元格 1 汉字折行尾，默认输出提示，传 `--strict-orphans` 升级为强制失败。
4. **新增链接与 Edge 自动超链接风险审计模式（`audit_docx_layout.py --check-links`）**
   - 审计 DOCX `<w:hyperlink>`/`*.rels` 与 PDF 全页 `/Annots`（区分目录内部 `/Dest`、外部 `/URI` 与违反 PDF/UA 的空 `/Link`）；
   - 强制拦截指向私网/回环地址（`10.`、`127.`、`192.168.`、`172.16–31.`、`localhost`）的显式 `http(s)://` URL（FAIL `dead_private_urls`）；
   - 将非参考文献页中的 IANA TLD 文件名/镜像/URN（`.sh`/`.py`/`.io`/`.com` 等）报告为 `[INFO edge_autolink]`（非报错），阐明 Edge Adobe Acrobat 引擎客户端启发式行为并警示严禁使用 `\u200b` 或空 `/Link` hack。
5. **修复二元运算符不对称去空格 Bug（`fix_docx_cjk.py`）**
   - 修复 `clean_prose_text()` 将 `主机 + 3 个`、`容器 + gNMIc`、`模板渲染 + Python` 错误压缩成左紧右松（`主机+ 3`）的缺陷；改用正向前瞻保留二元运算符两侧对称留白，仅收紧紧贴数字/字母的一元符号或路径前缀（`+30`、`-1`、`/interface`）。
6. **避坑手册与文档同步升级**
   - `references/ooxml_pitfalls.md` 扩充至 **21 大避坑速查手册**（新增 #19 Edge 自动超链接取证边界与私网死链、#20 CJK 均匀拉散与同页双代码块误屏蔽、#21 二元运算符/跨行单位/行首斜杠/单字孤行治理）；同步更新 `SKILL.md` 与 `README.md`。

---

## [v3.0.0] — 全维度零盲区、OMML 跨套件兼容与元数据净化升级

针对长篇工科本科毕业论文（含公式、多套三线表、多图与 WPS/Word 跨套件交付）全稿深度审查与真实 WPS 缺字排雷，实现以下核心升级：

### 新增功能与关键修复
1. **根治 OMML 公式在 WPS 中变成 `[?]` 缺字方框与 PDF 空 CMap（`fix_docx_cjk.py --fix-omml` + `audit_docx_layout.py --strict-omml`）**
   - 定位根因：WPS Office 会将 OMML 数学斜体（`<m:sty m:val="i"/>` 或默认斜体）+ `Cambria Math` 映射至 Unicode SMP 扩展区码位（如 `U+1D461`/`U+1D447`/`U+1D70F`）并导出缺失 `ToUnicode` CMap 的字形，导致界面显示 `[?]` 方框且 PDF 无法复制变量。
   - 原生解法：`--fix-omml` 将 OMML `<m:r>` 转换为正常文本模式 `<m:rPr><m:nor/></m:rPr>` + `Times New Roman`（仅对变量加 `<w:i/><w:iCs/>`），保留堆叠分式 `<m:f>` 与真下标 `<m:sSub>` 同时实现全稿零 `CambriaMath`、零空 CMap；默认 XML 净化自动剥离 WPS/Word COM 在 `<m:nor/>` 下回写的互斥 `<m:sty>`/`<m:scr>`/`<m:lit>`，保障严格 OOXML XSD `PASSED`。
2. **消除 `docGrid` 1.5 倍行距导致 73% 正文行被跳过的坐标审计盲区（`audit_docx_layout.py`）**
   - 修复旧版硬编码 `dy < 22.0 pt` 阈值在 `docGrid linePitch=312` × 1.5 倍行距（实测基线距 `23.4–26.4 pt`）下跳过 72.8% 正文行的问题，改为根据文档 `<w:docGrid w:linePitch>` 动态计算行距上限（并支持 `--max-body-dy` 与 `--widegap-threshold` 参数），并动态读取页面左边距。
3. **新增全页 PDF 字形 CMap 与 `GB/T 3102.11` 科技单位误斜体审计（`audit_docx_layout.py`）**
   - 全页扫描捕获任何空字符 `''`、替换符 `U+FFFD`、SMP 扩展区数学码位（`> U+FFFF`）与 `CambriaMath` 残留，彻底避免“PDF 截图看着正常、实际 CMap 已损坏”的验收盲区；
   - 自动预警误渲染为斜体的数字+SI 单位（如斜体 `15 s`、`30 s`）。
4. **新增 DOCX / PDF 元数据与 WPS 追踪指纹净化及审计（`--sanitize-metadata` / `--check-metadata` / `--forbid-year`）**
   - `fix_docx_cjk.py` 支持重写干净的 `docProps/core.xml`、`app.xml`，安全剔除含 `KSOProductBuildVer`/`ICV` 的 `docProps/custom.xml`（同步清理 `[Content_Types].xml` 与 `_rels/.rels`），并支持统一 ZIP 条目时间戳（`--zip-date`）；
   - `audit_docx_layout.py` 支持联动 `pypdf` 审计 PDF 元数据、WPS/Kingsoft 指纹、XMP 残留与禁用年份。
5. **长 URN 列表防拉伸、内置 OOXML 兜底校验与 `BytesIO` 一次写盘**
   - `fix_docx_cjk.py` 自动识别长 `urn:`/URL 开头列表项并改左对齐（消除 `12 pt+` 拉伸大河），新增 `CT_RPr` 顺序重排，并改用内存 `io.BytesIO()` 一次落盘彻底规避 Windows 文件锁冲突；
   - `audit_docx_layout.py` 在未安装外部 `validate.py` 时自动启用内置 `CT_PPr`/`CT_Style`/`CT_Shd`/`uiCompat97To2003` 校验。
6. **文档与避坑手册全面扩充**
   - `references/ooxml_pitfalls.md` 由 13 大避坑扩充至 **18 大避坑速查手册**（新增 OMML WPS 缺字、动态行距盲区、数字/单位误斜体与纯数值字体混搭、长 URN 列表/表格单字孤行/短代码块残段、元数据与学术时间线净化）。

---

## [v2.0.0] — 学位论文级排版、页底留白、参考文献对齐与配图裁切升级

面向正式本科/研究生学位论文（数十页多章节、三线表、多图、单页目录、GB/T 7714 参考文献）实战沉淀，完成从“课程实验报告工具”到“正式学位论文精修体系”的跨越：

- **学位论文模式（`--no-wordwrap0`）**：保护 `SSH`/`IP`/`VXLAN`/`表5-1` 等短英文缩写与图表编号不被机械撕裂，仅靠清理中英边界手工空格 + 原生 `autoSpaceDE/DN` + `kinsoku` + `overflowPunct` 实现自然混排。
- **逐页页底留白扫描（`--report-gaps --max-bottom-gap`）**：自动计算正文连续页底缘留白并标注下一页 `[IMG]`/`[TBL]` 诱因，系统消除 100–185 pt 页底空洞。
- **参考文献全行坐标审计与一键悬挂对齐（`--fix-refs`）**：统一 `[N]\t正文` 悬挂制表符 + 中英文两端对齐 + `snapToGrid="0"`，并审计 `tx0_spread`、`ref_rgaps` 与 `ref_widegaps`；沉淀按 `GB/T 7714—2025` 将带永久 DOI 的 RFC/标准著录为 `[S]` + `DOI:` 的长 URL 拉伸治理规范。
- **`docGrid` 表后空段压缩与 URL 连字符折行（`--fix-table-spacers` / `--fix-url-wrap`）**：将 `docGrid` 撑大的 `~20 pt` 表后空段压缩为精确 `6 pt`；将旧 `.doc` 模板继承的 `compressPunctuation` 改为 `doNotCompress` 解决 URL 整条踢行。
- **新增 `scripts/trim_figure_margins.py`**：一键批量裁除 Matplotlib/流程图 PNG 多余上下白边至统一 24 px 净边距（保留 300 DPI）。
- **避坑手册扩充至 13 大类**：补全 `docGrid` 三大陷阱、页底异常留白 5 大根因、单页目录 `WdBuiltinStyle` 与五段式 Word COM 后处理流水线。

---

## [v1.0.0] — 初版发布：零隐藏字符 OOXML 中英混排修复与坐标级体检

从高校课程实验报告（含外黑框大表格、密集长代码标识符与自绘流程图）实战提炼出首版 `cjk-docx-polish` Skill：

- **核心原则确立**：坚持 100% 原生 OOXML 属性，严禁注入 `\u200b`（ZWSP）、`\u00ad`（SHY）、`\u00a0`（NBSP）等破坏编辑体验的隐藏字符。
- **原生混排修复脚本（`scripts/fix_docx_cjk.py`）**：一键写入 `JUSTIFY` + `kinsoku` + `wordWrap="0"` + `overflowPunct` + `autoSpaceDE/DN`，清理中英/中数字边界手工空格，按 ECMA-376 顺序重排 `document.xml`/`styles.xml`、补齐 `<w:shd w:val="clear"/>`、清除 `<w:uiCompat97To2003/>` 与 ZIP 空目录项。
- **DOCX + PDF 坐标审计脚本（`scripts/audit_docx_layout.py`）**：整合 XML 静态检查、Antigravity `docx` 技能 `validate.py` 严格 OOXML XSD 校验、Word COM 导出 PDF 及 `pdfplumber` 坐标扫描（封面下划线 `x1` 对齐、嵌套表跨页检测、行尾假空白、拉伸巨缝、数字/图表号拆行与单字母孤儿）。
- **首批 7 大底层避坑手册（`references/ooxml_pitfalls.md`）**：系统总结假空白根因、ECMA-376 节点顺序、外黑框大表格两大 Word 坑、`wordWrap="0"` 收口检查、封面下划线齐平、Matplotlib 箭头防翻转与跨套件页数余量。
