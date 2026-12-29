# cjk-docx-polish

一个**主要适用于 Google Antigravity** 的 Agent Skill，专注于**中文 / 中英混排技术类 Word（`.docx`）文档**（毕业论文、实验报告、课程设计、`python-docx` 生成文档）的排版诊断、OMML 公式跨套件兼容、OOXML 原生修复、元数据净化与 PDF 坐标/字形级验收。

> **适用环境说明**：本 Skill 主要针对 **Antigravity** 全局技能机制（`~/.gemini/config/skills/` 自动发现与 `/cjk-docx-polish` 斜杠调用，并联动 Antigravity `docx` 技能的 XSD 校验器）编写；同时也兼容其他支持标准 `SKILL.md` 规范的 Agent 工具，`scripts/` 中的脚本亦可脱离 Agent 独立在命令行使用。

## 解决哪些高频痛点？

| 痛点现象 | 真实根因 | 本 Skill 的原生解法（v3.1.0） |
| :--- | :--- | :--- |
| **行尾莫名一大截空白**，两端对齐下出现**整行汉字均匀拉散**、**长 `urn:` 大河**或**二元运算符左紧右松（`主机+ 3`）** | Word 禁西文词内换行导致余量平摊至每个汉字（`avg_cjk = 2.2–4.0 pt` 逃过单缝 `widegap`）；粗暴去空格破坏二元 ` + ` 对称留白 | 原生 `JUSTIFY + kinsoku + overflowPunct + autoSpaceDE/DN`；`clean_prose_text()` 保护对称二元运算符；新增 `--max-cjk-stretch` 抓出整行拉散并消除同页双代码块误屏蔽盲区，**绝不插入零宽/不间断隐藏字符** |
| **OMML 公式在 WPS 中变成 `[?]` 缺字方框**，或 PDF 选中公式无法复制变量 | WPS 将 OMML 数学斜体（`<m:sty m:val="i"/>` + `Cambria Math`）映射为 SMP 扩展区码位并输出空 `ToUnicode` CMap；WPS COM 另在 `<m:nor/>` 下注入违规 `<m:sty>` 破坏 XSD | `--fix-omml` 转为原生正常文本模式 `<m:rPr><m:nor/></m:rPr>` + `Times New Roman`（仅变量 `<w:i/><w:iCs/>`），保留堆叠分式同时彻底清除 `CambriaMath` 与空 CMap；默认 XML 净化自动剥离冲突 `<m:sty>` |
| **跨行数字-单位断开（`0.393~0.492 / ms`）、行首斜杠（`/出向`）、段末/表格单字孤行与正文漏检** | 旧版硬编码 `dy < 22 pt` 漏检 73% 正文行且缺乏三线表列栅格微排版巡检 | 动态 `docGrid` 行距上限 + 三线表列栅格检测，自动捕获 `unit_splits`、`leading_slash_wraps`、`[HINT orphan]`（`--strict-orphans`）及 `GB/T 3102.11` 斜体 SI 单位 |
| **Edge 打开 PDF 时 `init-hosts.sh` 变坏链，或正文内网 `http://172.20.x.x` 死链** | 正文显式内网 `http://` 会被所有 PDF 查看器转为死链；Edge（Adobe Acrobat 引擎）客户端启发式误链 `.sh`/`.py`/`.io`/`.com` | `--check-links` 审计 DOCX `<w:hyperlink>`/`*.rels` 与 PDF `/Annots`，强拦截私网/回环 `http(s)://` 死链与空 `/Link`，并对 IANA TLD 文件名/URN 输出 `[INFO edge_autolink]` 提示与避坑指南 |
| **页底莫名大留白**（尤其图片、表格、代码块或小标题之前） | `docGrid` 把表后空段撑大成 `~20 pt`、表格过度捆绑行、长段尾接代码块 `keepNext`、配图自带 100–350 px 上下白边 | 逐页坐标扫描定位诱因；压缩表后隔离段至 `snapToGrid=0` 精确 `6 pt`；仅表头行与短引导句绑定 `keepNext`；批量裁除配图冗余白边 |
| **参考文献中英混排参差不齐**、序号回行错位、长 URL 拉宽词距 | 中文两端对齐与英文左对齐分裂、用普通空格分隔 `[N]`、旧模板 `compressPunctuation` 踢行与无连字符 URL 片段无法折行 | 统一 `[N]\t正文` 悬挂制表符 + 中英文两端对齐 + `snapToGrid=0`；`doNotCompress` 解锁连字符折行；标准文献按 `GB/T 7714—2025` 采用永久 DOI |
| 外框大表格内的**嵌套表跨页丢表头** / 三线表窄列拉伸与单字孤行 | Word 忽略嵌套表 `<w:tblHeader/>`；窄单元格混排长英文术语时两端对齐拉散汉字；表格纯数值误套等宽字体 | 坐标审计核查跨页状态并引导整表落页；三线表说明列统一左对齐、纯实测数值用 `Times New Roman` |
| **文档元数据泄露 WPS 指纹/异常时间戳**、旧 `.doc` 转 `.docx` 后 **OOXML XSD 校验失败** | `docProps/custom.xml` 残留 `KSOProductBuildVer`/`ICV`、`app.xml` 失真字数、`core.xml`/ZIP 时间戳泄露；`pPr`/`rPr`/`styles.xml` 乱序、回写 `uiCompat97To2003` | `--sanitize-metadata` 重写干净 `core.xml`/`app.xml` 并联动剔除 `custom.xml`（含 `[Content_Types].xml`/`_rels/.rels`）；`BytesIO` 一次落盘消除 Windows 文件锁；无 `validate.py` 时内置 OOXML 顺序校验兜底 |

## 版本演进（v1 → v2 → v3.0 → v3.1.0）

完整更新记录见 [CHANGELOG.md](./CHANGELOG.md) 与 [GitHub Releases](https://github.com/atoposness/cjk-docx-polish/releases)：

- **v1.0.0（初版发布）**：奠定零隐藏字符原生 OOXML 中英混排修复（`kinsoku` / `overflowPunct` / `autoSpaceDE/DN` / `wordWrap=0`）、ECMA-376 子节点顺序重排、封面下划线齐平与基础 `pdfplumber` 坐标审计（含 7 类避坑手册）。
- **v2.0.0（学位论文级升级）**：新增 `--no-wordwrap0` 学位论文模式、逐页页底留白扫描（`--report-gaps --max-bottom-gap`）、参考文献悬挂制表符与两端对齐全行审计/修复（`--fix-refs`）、`docGrid` 表后空段压缩（`--fix-table-spacers`）、`compressPunctuation → doNotCompress` URL 折行修复（`--fix-url-wrap`）、`trim_figure_margins.py` 配图白边裁切与 13 大避坑手册。
- **v3.0.0（全维度零盲区与跨套件兼容升级）**：
  - 根治 **OMML 公式在 WPS 下显示 `[?]` 缺字方框与 PDF 空 CMap**（新增 `--fix-omml` 转为 `<m:nor/>` + `Times New Roman`、自动清除 WPS COM 冲突 `<m:sty>`、`audit_docx_layout.py` 全页空字符/SMP/`CambriaMath`/斜体 SI 单位审计）；
  - 消除 **`docGrid` 1.5× 行距下固定 `dy < 22 pt` 漏检 73% 正文行的盲区**（动态推导 `max_body_dy`）；
  - 新增 **DOCX/PDF 元数据与 WPS 追踪指纹净化/体检**（`--sanitize-metadata` / `--check-metadata` / `--forbid-year`）、长 URN 列表自动左对齐、内置 OOXML 顺序兜底校验、`BytesIO` 一次写盘防 Windows 文件锁，并将避坑手册扩充至 18 大避坑指南。
- **v3.1.0（微排版、CJK 均匀拉散与链接体检升级）**：
  - 修复 **`audit_docx_layout.py` 同页双代码块误合并为假“三线表”屏蔽正文的严重盲区**；
  - 新增 **CJK 均匀拉散行检测**（`--max-cjk-stretch`，默认 `2.2 pt`）、**微排版三项巡检**（摘要/正文/三线表跨行数字-单位断开 `unit_splits`、行首斜杠折行 `leading_slash_wraps`、段末/表内 1 字孤行 `[HINT orphan]` / `--strict-orphans`）与 **`--check-links` 链接/私网死链/Edge 自动超链接风险审计**；
  - 修复 **`fix_docx_cjk.py` `clean_prose_text()` 二元运算符不对称去空格 Bug**（保护 `主机 + 3 个`、`通常 > 18 GB` 对称留白），并将避坑手册扩充至 **21 大避坑指南**。

## 目录结构

```text
cjk-docx-polish/
├── SKILL.md                      # 主技能指令（5 步标准化诊断、修复与验收流程）
├── README.md                     # 项目说明、版本演进与安装使用指南
├── CHANGELOG.md                  # v1.0.0 / v2.0.0 / v3.0.0 / v3.1.0 详细变更日志
├── LICENSE                       # MIT 开源协议
├── .gitignore                    # 忽略 Python 缓存与 Word 临时文件
├── scripts/
│   ├── audit_docx_layout.py      # DOCX XML + OMML/字形 CMap + CJK 均匀拉散 + 微排版 + 链接 + 页底留白 + 参考文献 + 元数据体检
│   ├── fix_docx_cjk.py           # 一键 OOXML 排版、对称运算符保护、OMML WPS 兼容、URL 折行、参考文献、表后空段与元数据净化
│   └── trim_figure_margins.py    # 批量裁除 Matplotlib/流程图 PNG 冗余白边至统一边距
└── references/
    └── ooxml_pitfalls.md         # 中文技术类 Word 底层原理与 21 大避坑速查手册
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
- **自动触发**：在任意会话中提及中文 Word 论文/报告中英混排大空格、假空白、OMML 公式变问号、页底留白、表格跨页断头或参考文献不对齐时自动加载。

## 命令行独立使用

### 依赖安装
```bash
pip install python-docx lxml pdfplumber Pillow pypdf
```
> 注：`audit_docx_layout.py --export-pdf` 在 Windows 下调用本机 Word/WPS COM 只读导出临时 PDF；非 Windows 平台或无 Office 环境时可先手工导出 PDF，再通过 `--pdf <file.pdf>` 传入审计；`pypdf` 为可选依赖，仅在启用 `--check-metadata` / `--forbid-year` 检查 PDF 元数据时使用。

### 1. 全面体检（DOCX XML + OMML/字形 CMap + CJK 拉散 + 微排版 + 链接 + 页底留白 + 参考文献 + 元数据）
```powershell
# 自动通过 Word COM 只读导出临时 PDF 并启用全维度检查
python scripts/audit_docx_layout.py --docx thesis.docx --export-pdf --body-start-page 6 --report-gaps --max-bottom-gap 36 --max-cjk-stretch 2.2 --strict-omml --check-links --check-metadata

# 使用已有 PDF 直接检查（可附加 --forbid-year 2026 与 --strict-orphans 强化门禁）
python scripts/audit_docx_layout.py --docx thesis.docx --pdf thesis.pdf --body-start-page 6 --max-bottom-gap 36 --max-cjk-stretch 2.2 --strict-omml --check-links --check-metadata
```

### 2. 一键修复中英混排、OMML 公式、参考文献、表后空段与元数据
```powershell
# 正式学位论文模式（保留短缩写词、修复 OMML WPS 缺字、统一参考文献、表后紧凑空段与净化元数据）
python scripts/fix_docx_cjk.py --input thesis.docx --output thesis_fixed.docx --no-wordwrap0 --fix-url-wrap --fix-refs --fix-table-spacers --fix-omml --sanitize-metadata --author "张三" --skip-top-paras 20

# 密集长代码变量实验报告模式（默认启用 wordWrap=0）
python scripts/fix_docx_cjk.py --input report.docx --output report_fixed.docx --fix-url-wrap --fix-table-spacers --fix-omml
```

### 3. 批量裁除技术配图冗余白边
```powershell
python scripts/trim_figure_margins.py --input diagrams/ --pad 24
```

## License

本项目采用标准 [MIT License](./LICENSE) 开源协议。
