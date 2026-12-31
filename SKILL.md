---
name: cjk-docx-polish
description: >-
  End-to-end Chinese & CJK/English Word (.docx) authoring, print-grade de-slopped technical diagram/chart/screenshot
  production, and OOXML/PDF layout repair & audit suite for Student Theses (毕业论文), Lab/Tech Reports (实验报告),
  Enterprise B2B Proposals/Specs/RFPs (B端商业方案/标书/架构书), and Consumer C2C Manuals/Guides (C端产品手册).
  Use proactively whenever the user asks to write, draft, build, format, redesign figures for, or polish any Chinese
  Word (.docx) document — including creating a thesis or proposal from scratch, redrawing AI-sloppy uniform pastel
  rounded-box flowcharts/sequence/architecture/topology diagrams, annotating dark terminal/Wireshark/Grafana/UI
  screenshots for A4 printing, plotting publication-grade scientific/data charts, or diagnosing and fixing layout
  defects such as phantom right-edge spaces, CJK stretched lines, asymmetric binary operators, bloated image paragraphs
  (1.5x line spacing / inherited first-line indent), oversized page-bottom whitespace, docGrid table spacers, split
  tables, ragged GB/T 7714 References, OMML [?] tofu boxes in WPS, italicized SI units (GB/T 3102.11), cross-line
  unit splits, dead private-IP URLs, Edge PDF auto-links, tiny unreadable printed figures, unwanted in-figure captions
  or footnotes, WPS metadata leaks, and OOXML XSD errors. Even if the user only says "帮我写一份毕业论文/方案/手册 Word",
  "图太小打印看不清", "配图一股 AI 味", "图下面不要加奇怪的描述", "给黑底截图加标注", "中英混排怪空格",
  "WPS 公式变问号", or "页底大空白", trigger this skill.
---

# CJK-DOCX Polish v4.0.0（中文论文 / B端 / C端全链路写作、去 AI 味印刷级图文与全维度精修引擎）

本技能不仅是 `.docx` 排版修复器，更是面向 **学生学术（学位论文 / 实验报告）、B端商业交付（技术方案 / 标书 / 架构规格书）、C端消费体验（产品手册 / 操作指南）** 的全链路中文 Word 交付引擎：在**撰写之前**锁死版式与图文标准，在**配图阶段**协同专业图文技能与内置标注套件产出零 AI 味印刷级图表，在**交付之前**执行 OOXML 根因修复与 PDF 坐标/字形/分辨率全维度门禁验收。

> **两条铁律**：
> 1. **零隐藏字符**：所有混排、断行与公式问题均通过原生 OOXML 属性解决，**严禁注入 `\u200b`（ZWSP）、`\u00ad`（SHY）、`\u00a0`（NBSP）或空 `/Link` hack**，确保用户在 Word/WPS 中编辑、选中、退格、搜索 1:1 自然流畅。
> 2. **零 AI 味配图与真实印刷可读**：严禁整篇文档千篇一律的“浅蓝/浅绿/浅橙圆角矩形 + 居中黑字 + 灰色底框 + 图内长脚注 + 小图微缩字号”。每张图必须**纯白底色（`#FFFFFF`）、独立克制语义配色、满版宽（`14.8–15.4 cm`）嵌入且实测印刷字号 ≥ `6.0 pt`**。

---

## 第一步：识别任务入口（三模式自动路由）

接到请求后，先判定属于以下哪种模式并按需读取对应深度手册（渐进式披露，按需加载）：

| 任务模式 | 典型用户诉求 | 首读参考手册 | 核心执行路径 |
| :--- | :--- | :--- | :--- |
| **模式 A：从零撰写交付级 Word** | “写毕业论文 / 课程设计 / B端技术方案 / 标书 / C端产品手册，并输出 `.docx`” | [references/audience_profiles.md](./references/audience_profiles.md) + [references/visual_figure_playbook.md](./references/visual_figure_playbook.md) | 选定受众档位 → 先定大纲与图文清单 → 按图表类型产图 → 原生规范构建 `.docx` → `--profile` 验收 |
| **模式 B：去 AI 味图文重绘与截图标注** | “重绘架构/时序/流程图”“给终端/Wireshark/仪表盘截图加标注”“画 Nature 级对比图”“图太小看不清 / 配图千篇一律 / 去掉图底描述” | [references/visual_figure_playbook.md](./references/visual_figure_playbook.md) | 按 5 类图表路由至协同技能或内置 `annotate_screenshot_kit.py` → 核查分辨率/字号/零溢出 → 满版宽回填 |
| **模式 C：成品 `.docx` 体检与根因修复** | “修假空白 / CJK 拉散 / WPS 公式 `[?]` / 页底大留白 / 表格断页 / 参考文献错位 / XSD 报错” | [references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md) | `--profile` 体检基线 → `--preset` 一键根因修复 → 结构调优 → 坐标+字形+逐页视觉验收 |

---

## 模式 A：受众分档交付契约（写作前必先锁定）

动笔或建脚本前，根据受众选择对应档位（完整排版参数、结构骨架与交付门禁见 [references/audience_profiles.md](./references/audience_profiles.md)）：

- **`thesis`（学生学位论文 / 毕业设计）**：A4 封面+前置罗马页码+正文阿拉伯页码；宋体小四 `12 pt` + `Times New Roman`，`1.5×` 行距；`--no-wordwrap0` 保护短英文缩写；三线表整表不拆；OMML `<m:nor/>` + `Times New Roman`（零 `CambriaMath`）；`GB/T 3102.11` 正体数字与 SI 单位；`GB/T 7714—2025` 悬挂对齐单页/整洁参考文献；页底留白 `≤ 36 pt`，有效配图 `≥ 220 DPI`、宽图 `14.8–15.4 cm`。
- **`report`（课程实验报告 / 工程研发报告）**：允许 `--allow-wordwrap0` 应对密集超长路径/代码标识符；保留配置/命令代码块（`Consolas` 浅灰底框、`≤ 6` 行 `cantSplit`）；实测截图必须用纯白编辑边栏精准标注关键字段；页底留白 `≤ 48 pt`。
- **`b2b`（B端商业方案 / 投标书 / 架构规格书）**：结论前置（执行摘要 + 核心价值矩阵 + 量化 ROI/SLA）；品牌色严格克制（1 主色 + 1 强调色 + 中性灰）；架构图必须原生 `.drawio` 或高清正交矢量图；强制 `--sanitize-metadata` 清除 WPS/个人电脑隐私指纹与敏感内网 URL；页底留白 `≤ 48 pt`。
- **`c2c`（C端产品手册 / 用户操作指南）**：短段扫描式排版（每段 ≤ 4 行）、高留白呼吸感、序号化步骤（`Step 1 / 2 / 3`）、浅色无压迫视觉、UI 截图精准红框/编号引线直指按钮、面向小白的术语解释与排错速查表；页底留白 `≤ 54 pt`。

---

## 模式 B：多技能协同与去 AI 味印刷级图文路由

> **为什么专门路由？** 用通用 Matplotlib 代码硬画拓扑/时序图极易产出“五颜六色圆角盒 + 斜线穿字 + 缩放后字小如蚁”的 AI 味废图。遵循下列多技能协同表，若目标配套技能已在环境中安装则优先按其 `SKILL.md` 调用；若未安装则自动启用内置兜底方案（详细色板、尺寸公式与代码模板见 [references/visual_figure_playbook.md](./references/visual_figure_playbook.md)）：

| 图表类型 | 首选协同技能（已安装时优先） | 无配套技能时的内置兜底 | 强制视觉门禁 |
| :--- | :--- | :--- | :--- |
| **系统架构图 / 网络拓扑 / 部署图** | `drawio`（优先官方 `drawio` MCP 生成原生可编辑 `.drawio` + 正交路由） | 自包含正交网格 SVG + 无头 Edge/Chromium 3× PNG 导出 | **100% 90° 正交布线**、零斜线交叉、零连线穿文字或泳道标题、节点采用图标/清晰层级卡片 |
| **原理框图 / 时序图 / 状态机 / 流程图 / 报文封装图** | `diagram-design`（4px 网格纯白 HTML+SVG，经 `self_check.py` 与 `verify_geometry.py` 校验后导出 3× PNG） | 手写精确像素坐标 SVG + 浏览渲染导出 ≥ 300 DPI PNG | **画布收窄至 `840–880 px`** 保证 15 cm 嵌入后印刷字号 `6.5–8.0 pt`；报文位宽按真实比例绘制 |
| **实验数据对比 / 消融 / 统计图** | `scientific-visualization`（Nature/期刊样式 + Okabe-Ito 色盲友好色板 + 原子导出 300 DPI PNG & 矢量 PDF） | Matplotlib 1:1 物理尺寸 `figsize=(15.4/2.54, h/2.54)` @ 310 DPI | **1:1 真实物理幅面零缩放绘图**；误差棒与散点如实呈现；图例指标与正文统计值 100% 一致 |
| **终端 / Wireshark / Grafana / 软件 UI 实测截图** | **本技能内置** [scripts/annotate_screenshot_kit.py](./scripts/annotate_screenshot_kit.py)（360 DPI 纯白编辑边栏 + 零溢出守卫） | 同左（支持 `--spec json` 零代码 CLI 或 Python API 定制） | 禁止黑糊糊无标注原图直接入稿；右侧纯白边栏或底部锐角卡 + 正交引线 + `get_window_extent()` 零溢出 |
| **Word / PDF 原生生成与深层操作** | `docx`（含严格 OOXML XSD `validate.py`）与 `pdf` | 本技能内置 `fix_docx_cjk.py` + `audit_docx_layout.py` 内置顺序校验 | 严禁跳过 XSD 校验；图片宿主段强制单倍行距 + `snapToGrid="0"` + `firstLine="0"` + `keepNext` |

### 5 条不可妥协的去 AI 味与印刷可读红线
1. **每图独立语义配色**：禁止全篇所有图表共用同一套蓝/灰或“浅蓝+浅绿+浅橙”粉彩圆角盒；从 `visual_figure_playbook.md` 的 6 套克制语义色板中按每张图的主题分配独立主辅色（每图最多 2 语义强调色 + 中性墨灰）。
2. **纯白纸面融合（`#FFFFFF`）**：除深色终端截图本体外，一切原理图、拓扑图、数据图、标注边栏底色必须纯白 `#FFFFFF`，去掉外围灰底/浅蓝底大框，打印在 A4 白纸上自然无“贴纸感”。
3. **彻底移除图内冗余脚注与英文眉标**：论文/正式报告的图题统一由 Word 正文图注（`图X-Y ...`）承载；严禁在图片底部绘制 `注：依据 XXX 绘制...` 长说明栏或在顶部堆砌 `FIG 4-1 / SYSTEM ARCHITECTURE` 等冗杂英文眉标。
4. **满版宽嵌入 + 大印刷字号**：A4 正文有效版心约 `15.5 cm`；所有宽幅图统一按 **`14.8–15.4 cm`** 满版宽嵌入，按 `印刷字号 = 原图字号 × (嵌入宽 / 原图逻辑宽)` 倒推，确保辅助字 ≥ `6.0 pt`、正文标注 `6.5–8.0 pt`。
5. **图片宿主段绝不继承 `1.5×` 行距与首行缩进**：每个图片段落必须显式写入 `line="240" lineRule="auto"`、`snapToGrid="0"`、`firstLine="0"`、居中并在紧邻图注时加 `keepNext="1"`，杜绝图片上方出现 50% 隐形大空洞或居中右偏。

### 内置截图精准标注套件速用
```powershell
# 1) 生成示例 JSON 配置（支持 right_margin 右侧纯白边栏 / bottom_cards 底部锐角卡，norm 归一化坐标）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\annotate_screenshot_kit.py" --init-example fig_spec.json

# 2) 按 JSON 渲染 360 DPI 纯白印刷级标注图（自动执行 get_window_extent() 零文字溢出校验）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\annotate_screenshot_kit.py" --spec fig_spec.json

# 3) 批量裁除其他配图多余上下白边至统一 24 px 净边距
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\trim_figure_margins.py" --input "<diagrams_dir>" --pad 24
```

---

## 模式 C：五步体检、根因修复与双重验收流水线

### 第 1 步：一键按受众档位全维度体检
```powershell
# 学位论文全门禁体检（自动开启页底留白≤36pt、CJK拉散≤2.2pt、strict-omml、链接、元数据、印刷图文DPI/宽/编号/交叉引用、参考文献）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<target.docx>" --export-pdf --profile thesis --body-start-page 6 --report-gaps

# B端商业方案 / 标书体检（已有 PDF 时直接 --pdf 更快；可选 --forbid-year 2026 --strict-orphans）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\audit_docx_layout.py" --docx "<proposal.docx>" --pdf "<proposal.pdf>" --profile b2b --body-start-page 3 --report-gaps
```
脚本一次性输出 8 大维度精确诊断：DOCX XML 与 `docGrid` 动态行距、**印刷图文专项（宿主段行距/网格/缩进、有效 DPI、宽图幅面、浅底提醒、图表连号与孤立未引用图表）**、OMML 与全页 PDF 字形 CMap（空字符/SMP/`CambriaMath`/斜体 SI 单位）、OOXML XSD（联动 `docx/validate.py` 或内置兜底）、混排断词/CJK 拉散/微排版（`unit_splits`/`leading_slash_wraps`/`orphans`）、逐页页底留白、参考文献悬挂对齐、链接/私网死链/Edge 自动超链接提示、以及元数据指纹。

### 第 2 步：一键施加受众预设 OOXML 根因修复
```powershell
# 学位论文（自动启用 --no-wordwrap0 --fix-url-wrap --fix-refs --fix-table-spacers --fix-image-paras --fix-omml）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\fix_docx_cjk.py" --input "<in.docx>" --output "<out.docx>" --preset thesis --skip-top-paras 20 --sanitize-metadata --author "<作者>"

# B端商业方案 / 实验报告 / C端手册一键预设（--preset b2b | report | c2c）
python "$HOME\.gemini\config\skills\cjk-docx-polish\scripts\fix_docx_cjk.py" --input "<in.docx>" --output "<out.docx>" --preset b2b --author "<团队/作者>"
```
同时自动修复 `python-docx` 默认模板 `<w:zoom/>` 缺 `w:percent` 导致的 XSD 报错、对称保留二元运算符空格（`主机 + 3 个`）、保护长 `urn:` 列表项、清除 WPS COM 在 `<m:nor/>` 下回写的互斥 `<m:sty>`，并通过 `BytesIO` 一次写盘规避 Windows 文件锁。

### 第 3 步：结构级留白、表格与五段式终态构建
结合体检报告消除脚本无法做语义决策的结构问题（25 大避坑细则见 [references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)）：
- 大型图表遵循“先机制阐述、句尾引出如图 X-Y 所示、再接图示”，消除图前 `100–185 pt` 空洞；
- 多行表仅表头行 `keep_with_next=True`，窄说明列左对齐，实测纯数值用 `Times New Roman`（勿套 `Consolas`）；
- 带目录文档严守五段终态流水线：**首次 OOXML 写 `doNotCompress` → Word COM 刷新目录 → 二次 OOXML 终态净化（剥离 `<m:nor/>` 冲突 `<m:sty>` 与清理元数据）→ Word COM 只读导出 PDF → 可选 `pypdf` 净化 PDF 元数据与去 XMP**。

### 第 4 步：事实、数据与交叉引用一致性核验
对照源码、原始实验数据与图表逐项核对：图表内指标数值/图例口径与正文 100% 一致；所有 `图X-Y`/`表X-Y` 连续编号且正文均有引用（`orphan_captions=0`）；参考文献 `[1]–[N]` 与正文上标按首次出现顺序 1:1 匹配；无模板红字或错位时间线。

### 第 5 步：终稿双重验收（零告警 + 逐页高清看图）
1. 重跑 `audit_docx_layout.py --profile <thesis|report|b2b|c2c>` 确认输出 **`ALL CHECKS PASSED!`**（`validate.py PASSED`、`img_para_issues=0`、`low_dpi=0`、`cap_seq_issues=0`、`orphan_captions=0`、`broken/empty=0`、`cjk_stretch=0`、`pages_over_36pt=0`、`dead_private_urls=0`）。
2. 用 `read_file`（`ContentLayers=["page_image", "page_text"]`，重点图文/公式页 `MediaResolution="high"`）逐页通览导出 PDF，肉眼核验每一张图的真实印刷清晰度、配色层次、文字零遮挡与 WPS 跨套件安全余量（单页摘要/目录/参考文献留 `15–45 pt` 余量）。

---

## 随附资源索引

- **受众分档交付契约（学位论文 / 实验报告 / B端方案 / C端手册）**：[references/audience_profiles.md](./references/audience_profiles.md)
- **去 AI 味印刷级图文设计手册（多技能路由、6 套色板、印刷字号公式与截图/数据图规范）**：[references/visual_figure_playbook.md](./references/visual_figure_playbook.md)
- **底层原理与 25 大 OOXML / Word / WPS / 图文避坑速查手册**：[references/ooxml_pitfalls.md](./references/ooxml_pitfalls.md)
- **全维度 DOCX + PDF + 图文印刷体检脚本**：[scripts/audit_docx_layout.py](./scripts/audit_docx_layout.py)
- **受众预设一键 OOXML / 图片段 / OMML / 参考文献 / 元数据修复脚本**：[scripts/fix_docx_cjk.py](./scripts/fix_docx_cjk.py)
- **360 DPI 纯白编辑边栏截图精准标注套件（CLI + Python API + 零溢出守卫）**：[scripts/annotate_screenshot_kit.py](./scripts/annotate_screenshot_kit.py)
- **技术配图白边批量裁切脚本**：[scripts/trim_figure_margins.py](./scripts/trim_figure_margins.py)
- **版本演进日志**：[CHANGELOG.md](./CHANGELOG.md)
