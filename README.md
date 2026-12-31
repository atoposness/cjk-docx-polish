# cjk-docx-polish

一个**面向 Google Antigravity（并兼容标准 `SKILL.md` Agent 与独立 CLI）** 的**全链路中文 Word（`.docx`）写作、去 AI 味印刷级图文设计与全维度排版精修引擎（v4.0.0）**。

从 `v4.0.0` 起，本 Skill 不再只是事后修补 Word 排版的“修复器”，而是覆盖 **从零写作 → 专业图文协同绘制与截图精准标注 → 原生 OOXML 排版修复 → PDF 坐标/字形/分辨率全维度门禁验收** 的一体化交付工作台，开箱即满足四大高频中文文档场景：

- **学生学位论文（`thesis`）**：毕业论文 / 学位论文（封面、分节页码、单页目录、三线表、WPS 零缺字 OMML 公式、GB/T 3102.11 科技单位、GB/T 7714—2025 参考文献、15 cm 满版宽印刷级配图）
- **工程/实验报告（`report`）**：课程设计 / 实验报告 / 研发评审报告（密集代码/路径混排、`Consolas` 代码块不拆残段、黑底终端/抓包/仪表盘截图纯白边栏精准标注）
- **B端商业方案（`b2b`）**：技术标书 / 架构设计书 / 商业交付方案（结论前置、克制品牌语义配色、正交矢量架构图、自动净化个人电脑/WPS 元数据指纹与内网死链）
- **C端产品手册（`c2c`）**：用户操作指南 / 产品说明书（短段高呼吸感排版、步骤编号、UI 截图精准红框/索引引线标注）

> **适用环境说明**：本 Skill 针对 **Antigravity** 全局技能生态（`~/.gemini/config/skills/` 自动发现与 `/cjk-docx-polish` 调用）深度优化，自动协同已安装的 `diagram-design`、`drawio`（官方 MCP）、`scientific-visualization`、`docx`（严格 XSD `validate.py`）与 `pdf` 技能；未安装配套技能时自动回退至内置规则与 `scripts/` 独立脚本，零强依赖亦可全链路运行。

---

## 解决哪些高频痛点？

| 痛点现象 | 真实根因 | 本 Skill 的 v4.0.0 根治方案 |
| :--- | :--- | :--- |
| **写文档配图一股“AI 味”**：全篇千篇一律浅蓝/浅绿/浅橙圆角盒、斜线穿字、图底塞满奇怪的“注：依据 xxx 绘制”、打印字小如蚁 | 通用绘图随手套模板、画布过宽（`1600 px`）缩进窄框（`11 cm`）导致字号缩成 `3–4 pt`、图题与图内说明重复堆砌 | **去 AI 味图文手册 + 多技能路由**：按 5 类图表自动分流至 `drawio` / `diagram-design` / `scientific-visualization` / 内置标注引擎；强制**纯白 `#FFFFFF` 底色、每图独立克制配色、零图内长脚注/英文眉标、`14.8–15.4 cm` 满版宽嵌入、实测印刷字号 `6.0–8.0 pt`** |
| **一大张黑糊糊的终端/Wireshark/Grafana 截图**直接丢进论文，导师根本不想看 | 原始实测截图缺少视觉锚点与重点提炼，或手绘批注遮挡界面、文字溢出框外 | **内置 `scripts/annotate_screenshot_kit.py`**：1:1 A4 厘米坐标系 360 DPI 纯白编辑边栏 / 底部锐角卡标注、6 套独立语义配色、正交引线 + 方形编号标、内置 Matplotlib `get_window_extent()` 零溢出强制校验 |
| **图片莫名被撑出半页大空白、居中右偏，或低分糊图/漏编号/孤立图混入终稿** | 图片段落继承正文 `1.5×` 行距与 `docGrid` 撑高 50%，继承 `24 pt` 首行缩进导致右偏；缺乏嵌入有效 DPI 与正文交叉引用巡检 | `--fix-image-paras` 一键设单倍行距 + `snapToGrid=0` + `firstLine=0` + `keepNext`；`--check-figures` 自动体检**有效 DPI、宽图幅面、宿主段间距、浅色底框提醒、分章连号与正文未引用孤立图表** |
| **行尾假空白、整行汉字均匀拉散、长 `urn:` 大河、二元运算符左紧右松（`主机+ 3`）** | Word 禁西文词内换行把余量摊到汉字上（`avg_cjk > 2.2 pt` 逃过单缝检查）；粗暴去空格破坏二元 ` + ` 对称留白 | 原生 `JUSTIFY + kinsoku + overflowPunct + autoSpaceDE/DN`；保护二元运算符对称留白；`--max-cjk-stretch` 抓出整行拉散，**绝不插入 `\u200b` / `\u00ad` / `\u00a0` 隐藏字符** |
| **OMML 公式在 WPS 中变成 `[?]` 缺字方框** / PDF 无法复制变量 | WPS 将 `Cambria Math` 数学斜体映射至 SMP 扩展区码位并输出空 `ToUnicode` CMap；WPS COM 另在 `<m:nor/>` 下回写冲突 `<m:sty>` 破坏 XSD | `--fix-omml` 转为原生正常文本 `<m:rPr><m:nor/></m:rPr>` + `Times New Roman`（仅变量 `<w:i/><w:iCs/>`），默认净化剥离冲突 `<m:sty>`，全稿零 `CambriaMath`、零空 CMap |
| **跨行数字-单位断开、行首斜杠、单字孤行、Edge PDF 自动超链接与私网死链** | 固定行距阈值漏检正文行；正文遗留内网 `http://172.20.x.x` 死链；Edge Acrobat 引擎启发式误链 `.sh`/`.py`/`.io`/`.com` | 动态 `docGrid` 行距上限 + 三线表列栅格微排版巡检（`unit_splits` / `leading_slash_wraps` / `orphans` / `GB/T 3102.11` 斜体单位）；`--check-links` 强拦截私网死链与空 `/Link` 并区分客户端提示 |
| **页底异常大留白、参考文献参差不齐、WPS 指纹泄露与 `python-docx` XSD 报错** | 表后空段被 `docGrid` 撑成 `~20 pt`；中英参考文献对齐分裂；`docProps/custom.xml` 泄露 WPS 指纹；`python-docx` 默认 `<w:zoom/>` 缺 `w:percent` | `--preset {thesis,report,b2b,c2c}` 一键装配最优修复组合（含表后 `6 pt` 紧凑空段、`[N]\t` 悬挂制表符、`doNotCompress`、元数据净化与 `<w:zoom w:percent="100"/>` XSD 修复） |

---

## 版本演进（v1 → v2 → v3 → v4.0.0）

完整更新记录见 [CHANGELOG.md](./CHANGELOG.md) 与 [GitHub Releases](https://github.com/atoposness/cjk-docx-polish/releases)：

- **v4.0.0（全链路写作 + 去 AI 味印刷级图文 + 受众分档引擎升级）**：
  - **受众分档体系**：新增 [references/audience_profiles.md](./references/audience_profiles.md)，并在 `fix_docx_cjk.py` 新增 `--preset {thesis,report,b2b,c2c}`、在 `audit_docx_layout.py` 新增 `--profile {thesis,report,b2b,c2c}`，一站式满足学生毕业论文、实验报告、B端商业方案/标书、C端产品手册的差异化要求；
  - **去 AI 味印刷级图文流水线**：新增 [references/visual_figure_playbook.md](./references/visual_figure_playbook.md)（5 条印刷视觉红线、5 类图表多技能协同与独立兜底路由、6 套独立语义色板、A4 印刷字号黄金公式）及内置 **360 DPI 截图精准标注套件** [scripts/annotate_screenshot_kit.py](./scripts/annotate_screenshot_kit.py)（纯白编辑边栏 / 底部锐角卡、JSON CLI + Python API、渲染器级零文字溢出守卫）；
  - **图片段与印刷图文全维度审计/修复**：`fix_docx_cjk.py` 新增 `--fix-image-paras`（单倍行距 + `snapToGrid=0` + `firstLine=0` + `keepNext`）并修复 `python-docx` 默认 `<w:zoom/>` 缺 `w:percent` 的 XSD 顽疾；`audit_docx_layout.py` 新增 `--check-figures`（宿主段检查、有效 DPI、宽图幅面、非纯白浅底提醒、图表分章连号与未引用孤立图表核查）；避坑手册扩充至 **25 大避坑指南**。
- **v3.1.0**：修复同页多代码块误合并屏蔽正文盲区，新增 CJK 均匀拉散（`--max-cjk-stretch`）、微排版巡检（`unit_splits` / `leading_slash_wraps` / `--strict-orphans`）、`--check-links` 链接与 Edge 自动超链接审计、修复二元运算符不对称去空格。
- **v3.0.0**：根治 OMML 公式 WPS `[?]` 缺字方框与空 CMap（`--fix-omml`）、动态 `docGrid` 行距上限、全页 PDF 字形/斜体 SI 单位审计、元数据与 WPS 指纹净化（`--sanitize-metadata` / `--check-metadata`）、内置 OOXML 兜底校验与 `BytesIO` 一次写盘。
- **v2.0.0**：升级正式学位论文体系（`--no-wordwrap0`、逐页页底留白扫描、GB/T 7714 参考文献悬挂对齐、`docGrid` 表后空段压缩、`doNotCompress` URL 折行、`trim_figure_margins.py` 白边裁切）。
- **v1.0.0**：奠定零隐藏字符原生 OOXML 中英混排修复、ECMA-376 子节点排序与基础 `pdfplumber` 坐标审计。

---

## 目录结构

```text
cjk-docx-polish/
├── SKILL.md                           # 主技能指令（三模式入口路由、受众契约、多技能图文协同与五步验收）
├── README.md                          # 项目说明、核心能力对比、版本演进与安装指南
├── CHANGELOG.md                       # v1.0.0 → v4.0.0 详细变更日志
├── LICENSE                            # MIT 开源协议
├── .gitignore                         # 忽略 Python 缓存与 Word 临时文件
├── scripts/
│   ├── audit_docx_layout.py           # DOCX + PDF + 印刷图文全维度体检（支持 --profile thesis|report|b2b|c2c 与 --check-figures）
│   ├── fix_docx_cjk.py                # 一键受众预设 OOXML / 图片段 / OMML / 参考文献 / 元数据修复（支持 --preset 与 --fix-image-paras）
│   ├── annotate_screenshot_kit.py     # 360 DPI 纯白编辑边栏截图精准标注引擎（JSON CLI + Python API + 零溢出守卫）
│   └── trim_figure_margins.py         # 批量裁除技术配图冗余白边至统一边距
└── references/
    ├── audience_profiles.md           # 四大受众场景交付契约（学位论文 / 实验报告 / B端方案 / C端手册）
    ├── visual_figure_playbook.md      # 去 AI 味印刷级图文手册（5 红线、5 类图多技能路由、6 套色板、印刷字号公式）
    └── ooxml_pitfalls.md              # 中文技术类 Word 底层原理与 25 大避坑速查手册
```

---

## 快速安装为 Antigravity 全局 Skill

**Windows (PowerShell)：**
```powershell
git clone https://github.com/atoposness/cjk-docx-polish.git "$HOME\.gemini\config\skills\cjk-docx-polish"
```

**macOS / Linux：**
```bash
git clone https://github.com/atoposness/cjk-docx-polish.git ~/.gemini/config/skills/cjk-docx-polish
```

如已安装旧版，直接拉取最新 `v4.0.0` 即可生效：
```powershell
git -C "$HOME\.gemini\config\skills\cjk-docx-polish" pull origin main
```

安装完成后重启或新建对话即可自动生效：
- **显式调用**：`/cjk-docx-polish 帮我按毕业论文标准写/精修这份 Word，并重绘所有配图与标注截图`
- **自动触发**：在任意会话中要求撰写中文论文/B端方案/C端手册 Word、嫌配图有 AI 味或太小看不清、要求给截图加标注、或修复中英混排/公式方框/页底留白时自动激活。

---

## 命令行独立使用

### 依赖安装
```bash
pip install python-docx lxml pdfplumber Pillow matplotlib pypdf
```
> 注：`audit_docx_layout.py --export-pdf` 在 Windows 下调用本机 Word/WPS COM 只读导出临时 PDF；非 Windows 平台可手工导出 PDF 后传入 `--pdf`；`matplotlib` 仅在运行 `annotate_screenshot_kit.py` 时需要，`pypdf` 仅在启用 PDF 元数据检查时需要。

### 1. 按受众档位全维度体检（含印刷图文 DPI/宽度/连号/交叉引用）
```powershell
# 学位论文全门禁体检
python scripts/audit_docx_layout.py --docx thesis.docx --pdf thesis.pdf --profile thesis --body-start-page 6 --report-gaps

# B端商业方案 / 标书体检（自动导出 PDF 并核查元数据指纹与图文质量）
python scripts/audit_docx_layout.py --docx proposal.docx --export-pdf --profile b2b --body-start-page 3 --report-gaps
```

### 2. 一键受众预设修复（混排 + 图片段 + OMML + 参考文献 + 表后空段 + XSD + 元数据）
```powershell
# 学位论文一键预设
python scripts/fix_docx_cjk.py --input thesis.docx --output thesis_fixed.docx --preset thesis --skip-top-paras 20 --sanitize-metadata --author "张三"

# B端方案 / 实验报告 / C端手册一键预设（--preset b2b | report | c2c）
python scripts/fix_docx_cjk.py --input proposal.docx --output proposal_fixed.docx --preset b2b --author "项目组"
```

### 3. 360 DPI 纯白编辑边栏截图精准标注（零溢出校验）
```powershell
# 生成示例 JSON 规范模板
python scripts/annotate_screenshot_kit.py --init-example fig_spec.json

# 按 JSON 生成 360 DPI 印刷级标注图（自动执行文字边界零溢出校验）
python scripts/annotate_screenshot_kit.py --spec fig_spec.json
```

### 4. 批量裁除技术配图冗余白边
```powershell
python scripts/trim_figure_margins.py --input diagrams/ --pad 24
```

## License

本项目采用标准 [MIT License](./LICENSE) 开源协议。
