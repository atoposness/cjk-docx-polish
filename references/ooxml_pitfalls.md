# 中文技术类 Word（OOXML）排版避坑与底层原理手册

本手册记录了实战中高频出现、且仅靠常规 Word 界面操作难以察觉的 7 类底层问题与精准解法。

---

## 1. “行尾一大截空白，但按退格直接删到前面汉字”的真相

- **现象**：中文段落里紧跟一个较长的英文/代码标识符（如 `并切回站立态MARIO_STATE=0）。`），画面上在 `态` 后面空出一大截，看起来像打了十几个空格；但在 Word 里把 `MARIO_STATE=0` 删掉，按退格键立刻删到 `态`，中间根本没有空格。
- **根因**：
  1. Word 默认开启西文词完整保护（`w:wordWrap` 未设或为 `1`），不允许在拉丁词中间折行；
  2. 当段落设为**左对齐（`LEFT`）**且行尾剩余宽度装不下整个标识符时，Word 把整个词推到下一行，行尾出现巨大空白；
  3. 当段落设为**两端对齐（`JUSTIFY`）**但未关 `w:wordWrap` 时，Word 把长词推到下一行后，会把当前行剩余文字和手工空格强行拉宽，形成触目惊心的“大河空洞（Justification Rivers）”。
- **正确解法（原生零副作用）**：
  - 段落设为 **两端对齐**（`<w:jc w:val="both"/>`）+ **`<w:wordWrap w:val="0"/>`**（允许西文在单词中间换行）+ **`<w:kinsoku w:val="1"/>`** + **`<w:overflowPunct w:val="1"/>`** + **`<w:autoSpaceDE w:val="1"/>`** + **`<w:autoSpaceDN w:val="1"/>`**；
  - 清理中英文/中数字边界的手工普通空格，交由 Word 原生 `autoSpaceDE`/`autoSpaceDN` 提供固定均匀的微距；
  - **绝对不要**插入零宽空格（`\u200b`）、软连字符（`\u00ad`）或不间断空格（`\u00a0`），否则会导致退格需要多按一次、复制代码带出不可见乱码。

---

## 2. ECMA-376 / ISO-29500 OOXML 子元素严格顺序

`python-docx` 允许随意 `.append()` XML 节点，但 Word 严格模式和 `docx` 技能的 `validate.py` XSD 校验要求 `<w:pPr>`、`<w:tblPr>`、`<w:tcPr>`、`<w:style>` 内部子元素严格按顺序排列：

- **`CT_PPr` 关键顺序**：
  `pStyle → keepNext → keepLines → pageBreakBefore → framePr → widowControl → numPr → suppressLineNumbers → pBdr → shd → tabs → suppressAutoHyphens → kinsoku → wordWrap → overflowPunct → topLinePunct → autoSpaceDE → autoSpaceDN → bidi → adjustRightInd → snapToGrid → spacing → ind → contextualSpacing → mirrorIndents → suppressOverlap → jc → textDirection → textAlignment → textboxTightWrap → outlineLvl → divId → cnfStyle → rPr → sectPr → pPrChange`
- **`CT_Style` 关键顺序（老 `.doc` 模板高频报错点）**：
  `name → aliases → basedOn → next → link → autoRedefine → hidden → uiPriority → semiHidden → unhideWhenUsed → qFormat → ...`
  - 老 `.doc` 转换成的 `.docx` 经常把 `<w:uiPriority>` 放在 `<w:qFormat>` 或 `<w:semiHidden>` 之后，导致 `validate.py` 独立校验报错；按上述顺序重排即可无损修复。
- **`word/settings.xml` 常见遗留违规**：
  - `<w:uiCompat97To2003/>` 是旧 Word UI 标记，违反 ISO-29500 `CT_Settings` 架构，安全移除即可（**保留**全部 `<w:compat>` 兼容布局设置以免改变版式）。
- **ZIP 目录条目**：
  - 某些工具打包 `.docx` 时会写入 `word/`、`word/media/` 等空目录条目，应过滤 `filename.endswith("/")` 保持纯净。

---

## 3. 外黑框大表格（学校报告模板常见）的两大 Word 坑

许多高校实验报告模板把整个正文放在一张 1 列（或 2 列合并）的外黑框大表格 `Table 0` 中：

1. **坑一：单个表格单元格内部的分页符会被 Word 吞掉**
   - 在单元格里给段落加 `page_break_before=True` 或插入 `<w:br w:type="page"/>` 通常不生效。
   - **解法**：在 `Table 0` 中复制一行同宽、无内部横线的跨列合并新行 `w:tr`，将需要另起一页的标题放在新行首段并设置 `page_break_before=True`。
2. **坑二：嵌套表格忽略 `<w:tblHeader/>` 重复表头**
   - 把“角色表 / 方法表 / 迭代对照表”嵌套在 `Table 0` 单元格里时，一旦嵌套表跨页，Microsoft Word **不会**在下一页自动重复表头。
   - **解法**：通过合理分页与紧凑行距/图宽，确保每张嵌套表**整表落在同一页内**，再用 `pdfplumber` 断言每张表的页码唯一。

---

## 4. `w:wordWrap="0"` 开启后的美学收口检查

启用 `w:wordWrap="0"` 消灭了行尾大空白，但也可能顺带产生少量难看的机械断词，务必用 `audit_docx_layout.py` 扫出来并微调 1–2 个汉字或列宽消除：
- **尴尬词段**：例如 `GAME_P / ASS=True`；
- **单字母孤儿**：如 `Fals / e`、`hit_mari / o()`、`（M / ario1.py`；
- **数字或正负号断开**：如 `（+ / 30分）`、`10 / 0`；
- **图表引用编号断开**：如 `如图 / 2-4所示`、`图2 / -3`；
- **函数名与空括号分离**：如 `update_game / ()`。

---

## 5. 封面下划线右端齐平技巧

- 宋体/楷体全角汉字宽度约等于 2 个半角空格，但不同字体下英文/数字与汉字的半角比存在细微误差；
- 不要肉眼估测空格数量，直接用 `pdfplumber` 读取第 1 页所有水平线段 `x1` 坐标：
  ```python
  ulines = [l for l in page.lines if abs(l["top"] - l["bottom"]) < 2 and (l["x1"] - l["x0"]) > 100]
  print([round(l["x1"], 1) for l in ulines])
  ```
- 将所有下划线 `x1` 调至相互偏差 ≤ 2 pt 以内即可视觉完美齐平。

---

## 6. 自绘流程图的防坑指南（Matplotlib）

- 中文字体优先选用 `Microsoft YaHei`（自带常规与粗体且字形全），避免 `SimHei` 缺失粗体及特殊符号警告；
- 使用 `FancyBboxPatch(..., boxstyle="round,pad=P")` 时，视觉实际外框比 `(x, y, w, h)` 四周各向外膨胀 `P`！若两个框之间的净空小于 `2*P`，相邻箭头起点 `x1+w+P` 会超过终点 `x2-P`，导致箭头 **180° 反向翻转**。务必确保框间距 `gap >= 2*pad + 0.04` 并在生成后高分辨率目视检查每个箭头方向。

---

## 7. 双面打印与跨套件（Word / WPS）页数余量

- 模板中若有“第 1 页封面（含底部教务处制）+ 第 2 页空白页（双面打印背面）+ 第 3 页起正文”，切勿在「教务处制」前误加分页符；
- 目标页数有明确上限（如 15–20 页）时，尽量留出至少 1 页缓冲（如 18–19 页），避免收件人换用 WPS Writer 或不同系统字体时多挤出 1 页。
