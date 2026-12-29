# Changelog

本项目记录 `cjk-docx-polish` 三次主要实战迭代演进（对应 GitHub Releases `v1.0.0`、`v2.0.0`、`v3.0.0`）。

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
