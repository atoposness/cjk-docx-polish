# -*- coding: utf-8 -*-
"""通用中文技术类 DOCX + PDF 全维度排版与印刷级图文体检脚本（v4.0.0）。

检查维度：
1. 受众场景预设（--profile {thesis,report,b2b,c2c}）：
   - thesis（学位论文）：页底留白 ≤36pt、CJK 拉散 ≤2.2pt、strict-omml、链接/元数据/图文印刷体检、参考文献体检全开
   - report（技术/实验报告）：页底留白 ≤48pt、strict-omml、链接/图文印刷体检
   - b2b（企业商业方案/标书）：页底留白 ≤48pt、strict-omml、元数据净化核验、链接/图文印刷体检
   - c2c（C端产品手册/指南）：页底留白 ≤54pt、链接/图文印刷体检
2. DOCX XML 静态与图文印刷级体检：
   - ZIP 目录项、红字提示、占位符、隐藏断行字符（ZWSP/ZWNJ/SHY/NBSP）、wordWrap=0 统计、图/表编号提取
   - 文档网格（docGrid linePitch）、有效版心宽度（cm）、characterSpacingControl（compressPunctuation 预警）及表后网格撑大空段检测
   - 印刷级图文专项体检（--check-figures）：
     * 图片宿主段落是否关闭 snapToGrid、采用单倍行距（防 1.5× 撑高 50%）且清除首行缩进（防图片右偏）
     * 嵌入有效分辨率（Effective DPI = 像素宽 / 嵌入英寸宽，拦截 < --min-fig-dpi 的糊图）
     * 宽幅图嵌入宽度检查（宽幅示意图/截图嵌入 < --min-fig-width-cm 时预警微缩字号风险）
     * 非纯白浅底色块底图提示（建议纯白 #FFFFFF 融入 A4 纸面，消除贴纸感）
     * 图/表编号连续性检查（分章查漏/查重）及正文交叉引用核查（捕获从未在正文中引用的孤立图表）
   - OMML 公式合规与跨套件安全扫描：检测 WPS 易触发 [?] 缺字的 Cambria Math 数学斜体 (<m:sty m:val="i"/> / 默认斜体)
     及 WPS COM 保存时在 <m:nor/> 下违规注入的 <m:sty>/<m:scr>/<m:lit>
   - 文档元数据与隐私指纹体检（--check-metadata / --forbid-year）：核查 core.xml、app.xml 与 custom.xml WPS 追踪字段
   - 链接与外链关系体检（--check-links）：核查 DOCX <w:hyperlink> 与 *.rels 外链关系
3. 联动 docx 技能 validate.py 执行严格 OOXML XSD 校验（缺失时自动退回内置 CT_PPr/CT_Style/CT_Shd 顺序检查）；
4. PDF 坐标级与字形级全维度体检（通过 Word COM 只读导出或读取已有 PDF）：
   - 全页字形与 ToUnicode CMap 体检：捕获任何空字符 ''、替换符 U+FFFD、SMP 扩展区数学码位 (>U+FFFF) 与可疑 CambriaMath 子集
   - 科技排版单位误斜体启发式预警（如 15 s、30 ms 等数字+SI单位误用斜体，违背 GB/T 3102.11）
   - 总页数区间检查、第 2 页空白检查（可选）、封面水平下划线右端对齐度 (x1)
   - 嵌套表格跨页截断检测、三线表列栅格微排版扫描（消除同页多代码块误合为假三线表屏蔽正文的盲区）
   - 动态适配 docGrid 1.5× 行距：扫描行尾假空白、行内拉伸巨缝、CJK 均匀拉散行（--max-cjk-stretch）、数字/单位/图表号跨行撕裂、行首斜杠折行与单字孤行（--strict-orphans）
   - 正文逐页页底留白扫描（自动识别下一页起始的 [IMG]/[TBL]/标题诱因，支持 --max-bottom-gap 阈值校验）
   - 参考文献页全量坐标体检（悬挂左对齐 tx0 偏差、非末行右端参差、行内拉伸巨缝）
   - 链接与 Edge 自动超链接风险体检（--check-links）：审计 PDF /Annots、拦截私网/回环明文 http(s):// 死链并提示 IANA TLD 文件名/URN 风险
   - 可选 PDF 元数据与 XMP 审计（需 pypdf）

用法示例：
  python audit_docx_layout.py --docx thesis.docx --pdf thesis.pdf --profile thesis --body-start-page 6 --report-gaps
  python audit_docx_layout.py --docx proposal.docx --export-pdf --profile b2b --report-gaps
"""
import argparse
import io
import os
import re
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R_OFF = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"
DC = "{http://purl.org/dc/elements/1.1/}"
CP = "{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}"
DCTERMS = "{http://purl.org/dc/terms/}"
DEFAULT_VALIDATOR = os.path.join(
    os.path.expanduser("~"), ".gemini", "config", "skills", "docx", "scripts", "office", "validate.py"
)

UNIT_SPLIT_RE = re.compile(
    r"^(?:ms|s|GB|GiB|MiB|MB|KB|Mbps|Gbps|bps|Hz|kHz|MHz|GHz|B|字节|比特|×)(?:[，。；：、）\)\s]|$)"
)
PRIVATE_URL_RE = re.compile(
    r"https?://(?:10\.\d+\.\d+\.\d+|127\.\d+\.\d+\.\d+|192\.168\.\d+\.\d+|172\.(?:1[6-9]|2\d|3[01])\.\d+\.\d+|localhost)(?::\d+)?(?:/[^\s）\)\],，。；：]*)?",
    re.IGNORECASE,
)
ANY_URL_RE = re.compile(r"https?://[^\s）\)\],，。；：]+", re.IGNORECASE)
IANA_TLD_COLLISION_RE = re.compile(
    r"(?<![A-Za-z0-9_.-])([A-Za-z0-9_-]+\.(?:sh|py|io|com|ai|md|go|rs|zip|mov|cc|me|co|to|tv))(?![A-Za-z0-9_])",
    re.IGNORECASE,
)


def export_pdf_via_word(docx_path, out_pdf):
    ps = (
        f"$w = New-Object -ComObject Word.Application; "
        f"$w.Visible = $false; $w.DisplayAlerts = 0; "
        f"$d = $w.Documents.Open('{os.path.abspath(docx_path)}', $false, $true); "
        f"$d.ExportAsFixedFormat('{os.path.abspath(out_pdf)}', 17); "
        f"$d.Close($false); $w.Quit()"
    )
    res = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True)
    if res.returncode != 0 or not os.path.exists(out_pdf):
        raise RuntimeError(f"Word COM PDF export failed: {res.stderr or res.stdout}")


def _extract_docx_layout_meta(root, settings_xml):
    """Extract page/margin dims (pt & text_width_cm), docGrid linePitch, characterSpacingControl, and grid-snapped table spacers."""
    bottom_margin_pt = 72.0
    left_margin_pt = 85.0
    right_margin_pt = 70.9
    page_width_pt = 595.3
    doc_grids = []
    for sp in root.iter(W + "sectPr"):
        ps = sp.find(W + "pgSz")
        if ps is not None and ps.get(W + "w"):
            try:
                page_width_pt = int(ps.get(W + "w")) / 20.0
            except ValueError:
                pass
        pm = sp.find(W + "pgMar")
        if pm is not None:
            if pm.get(W + "bottom"):
                try:
                    bottom_margin_pt = int(pm.get(W + "bottom")) / 20.0
                except ValueError:
                    pass
            if pm.get(W + "left"):
                try:
                    left_margin_pt = int(pm.get(W + "left")) / 20.0
                except ValueError:
                    pass
            if pm.get(W + "right"):
                try:
                    right_margin_pt = int(pm.get(W + "right")) / 20.0
                except ValueError:
                    pass
        dg = sp.find(W + "docGrid")
        if dg is not None:
            lp = dg.get(W + "linePitch")
            if lp:
                doc_grids.append(lp)

    csc_val = None
    has_uicompat = False
    if settings_xml:
        sroot = ET.fromstring(settings_xml)
        csc = sroot.find(W + "characterSpacingControl")
        if csc is not None:
            csc_val = csc.get(W + "val")
        has_uicompat = sroot.find(W + "uiCompat97To2003") is not None

    # Count empty body paragraphs right after tables that still snap to document grid (typically bloat to ~20pt)
    body = root.find(W + "body")
    snapped_tbl_spacers = 0
    if body is not None:
        children = list(body)
        has_multi_sec = sum(1 for _ in root.iter(W + "sectPr")) > 1
        past_cover = not has_multi_sec
        for idx in range(len(children) - 1):
            cur = children[idx]
            if not past_cover:
                cur_ppr = cur.find(W + "pPr") if cur.tag == W + "p" else None
                if cur_ppr is not None and cur_ppr.find(W + "sectPr") is not None:
                    past_cover = True
                continue
            if cur.tag == W + "tbl" and children[idx + 1].tag == W + "p":
                p = children[idx + 1]
                txt = "".join(t.text or "" for t in p.iter(W + "t")).strip()
                has_draw = p.find(f".//{W}drawing") is not None
                ppr = p.find(W + "pPr")
                has_sect_or_br = (
                    (ppr is not None and ppr.find(W + "sectPr") is not None)
                    or (p.find(f".//{W}br") is not None)
                )
                if not txt and not has_draw and not has_sect_or_br:
                    snap = ppr.find(W + "snapToGrid") if ppr is not None else None
                    sp_el = ppr.find(W + "spacing") if ppr is not None else None
                    is_exact_small = (
                        sp_el is not None
                        and sp_el.get(W + "lineRule") == "exact"
                        and int(sp_el.get(W + "line") or "999") <= 200
                    )
                    if not is_exact_small and (snap is None or snap.get(W + "val") != "0"):
                        snapped_tbl_spacers += 1

    # Compute dynamic body line-spacing ceiling from docGrid linePitch (dxa -> pt)
    max_pitch_pt = max((int(lp) / 20.0 for lp in doc_grids if lp.isdigit()), default=15.6)
    recommended_max_dy = max(22.0, round(max_pitch_pt * 1.75, 1))
    text_width_cm = round(max(8.0, (page_width_pt - left_margin_pt - right_margin_pt) * 2.54 / 72.0), 2)

    return {
        "bottom_margin_pt": bottom_margin_pt,
        "left_margin_pt": left_margin_pt,
        "right_margin_pt": right_margin_pt,
        "text_width_cm": text_width_cm,
        "doc_grids": sorted(set(doc_grids)),
        "recommended_max_dy": recommended_max_dy,
        "csc_val": csc_val,
        "has_uicompat": has_uicompat,
        "snapped_tbl_spacers": snapped_tbl_spacers,
    }


def _audit_omml_runs(root):
    """Inspect OMML <m:r> nodes for WPS-unsafe math-italic SMP mapping and ECMA-376 <m:nor/> conflicts."""
    total_omath = sum(1 for _ in root.iter(M + "oMath"))
    unsafe_italic_runs = 0
    nor_conflict_runs = 0
    cambria_runs = 0

    for mr in root.iter(M + "r"):
        mrpr = mr.find(M + "rPr")
        wrpr = mr.find(W + "rPr")
        has_nor = mrpr is not None and mrpr.find(M + "nor") is not None
        sty = mrpr.find(M + "sty") if mrpr is not None else None
        sty_val = sty.get(M + "val") if sty is not None else None
        if has_nor and any(mrpr.find(M + bad) is not None for bad in ("sty", "scr", "lit")):
            nor_conflict_runs += 1
        rf = wrpr.find(W + "rFonts") if wrpr is not None else None
        font_names = " ".join(
            (rf.get(W + attr) or "") for attr in ("ascii", "hAnsi", "cs")
        ).lower() if rf is not None else ""
        if "cambria math" in font_names:
            cambria_runs += 1
        # Without <m:nor/>, OMML defaults to math-italic (or sty='i'/'bi'), which WPS maps to SMP glyphs
        txt = "".join(t.text or "" for t in mr.iter(M + "t"))
        has_alpha = bool(re.search(r"[A-Za-z\u0370-\u03ff]", txt))
        if (not has_nor) and has_alpha and sty_val in (None, "i", "bi"):
            unsafe_italic_runs += 1

    return {
        "total_omath": total_omath,
        "unsafe_italic_runs": unsafe_italic_runs,
        "nor_conflict_runs": nor_conflict_runs,
        "cambria_runs": cambria_runs,
    }


def _audit_docx_metadata(z, forbid_year=None):
    """Audit docProps/core.xml, app.xml, custom.xml, and ZIP entry years."""
    meta_warns = []
    info = {"creator": "", "lastModifiedBy": "", "created": "", "modified": "", "app": "", "has_custom_xml": False, "zip_years": []}

    names = set(z.namelist())
    info["zip_years"] = sorted({i.date_time[0] for i in z.infolist() if not i.filename.endswith("/")})
    if forbid_year and forbid_year in info["zip_years"]:
        meta_warns.append(f"DOCX ZIP entries contain forbidden year {forbid_year}: {info['zip_years']}")

    if "docProps/core.xml" in names:
        croot = ET.fromstring(z.read("docProps/core.xml"))
        for key, tag in [
            ("creator", DC + "creator"),
            ("lastModifiedBy", CP + "lastModifiedBy"),
            ("created", DCTERMS + "created"),
            ("modified", DCTERMS + "modified"),
        ]:
            el = croot.find(tag)
            info[key] = (el.text or "").strip() if el is not None else ""
        if forbid_year:
            fy = str(forbid_year)
            if fy in info["created"] or fy in info["modified"]:
                meta_warns.append(f"core.xml contains year {fy}: created={info['created']!r}, modified={info['modified']!r}")

    if "docProps/app.xml" in names:
        aroot = ET.fromstring(z.read("docProps/app.xml"))
        app_el = next((e for e in aroot if e.tag.endswith("}Application")), None)
        info["app"] = (app_el.text or "").strip() if app_el is not None else ""
        if "wps" in info["app"].lower() or "kingsoft" in info["app"].lower():
            meta_warns.append(f"app.xml leaks WPS/Kingsoft fingerprint: {info['app']!r}")

    if "docProps/custom.xml" in names:
        info["has_custom_xml"] = True
        raw_custom = z.read("docProps/custom.xml").decode("utf-8", errors="ignore")
        if "KSOProductBuildVer" in raw_custom or "ICV" in raw_custom:
            meta_warns.append("docProps/custom.xml leaks WPS tracking fields (KSOProductBuildVer/ICV)")

    return info, meta_warns


def _audit_docx_links(z):
    """Audit <w:hyperlink> elements across word/*.xml and external relationships in *.rels."""
    hyperlinks_total = 0
    hyperlinks_external = 0
    hyperlinks_anchor = 0
    external_rels = []
    dead_private_rels = []

    for name in z.namelist():
        if name.startswith("word/") and name.endswith(".xml"):
            try:
                xroot = ET.fromstring(z.read(name))
            except ET.ParseError:
                continue
            for hl in xroot.iter(W + "hyperlink"):
                hyperlinks_total += 1
                if hl.get(R_OFF + "id"):
                    hyperlinks_external += 1
                elif hl.get(W + "anchor"):
                    hyperlinks_anchor += 1
        elif name.endswith(".rels"):
            try:
                rroot = ET.fromstring(z.read(name))
            except ET.ParseError:
                continue
            for rel in rroot.iter(REL_NS + "Relationship"):
                tmode = (rel.get("TargetMode") or "").lower()
                rtype = (rel.get("Type") or "").lower()
                target = (rel.get("Target") or "").strip()
                if tmode == "external" or "hyperlink" in rtype:
                    external_rels.append((name, target))
                    if PRIVATE_URL_RE.search(target):
                        dead_private_rels.append((name, target))

    return {
        "hyperlinks_total": hyperlinks_total,
        "hyperlinks_external": hyperlinks_external,
        "hyperlinks_anchor": hyperlinks_anchor,
        "external_rels": external_rels,
        "dead_private_rels": dead_private_rels,
    }


def _audit_docx_figures(z, root, all_paras, text_width_cm, min_fig_dpi=200.0, min_fig_width_cm=12.5):
    """Audit embedded figure resolution, print width, image-paragraph spacing/indent, corner background, and caption numbering/cross-refs."""
    try:
        from PIL import Image
    except ImportError:
        Image = None

    rels_map = {}
    if "word/_rels/document.xml.rels" in z.namelist():
        try:
            rroot = ET.fromstring(z.read("word/_rels/document.xml.rels"))
            for rel in rroot.iter(REL_NS + "Relationship"):
                rid = rel.get("Id")
                tgt = (rel.get("Target") or "").lstrip("/")
                if rid and tgt:
                    rels_map[rid] = tgt if tgt.startswith("word/") else f"word/{tgt}"
        except ET.ParseError:
            pass

    body = root.find(W + "body")
    children = list(body) if body is not None else []
    has_multi_sec = sum(1 for _ in root.iter(W + "sectPr")) > 1
    past_cover = not has_multi_sec

    fig_records = []
    img_para_issues = []
    low_dpi_figs = []
    narrow_figs = []
    tinted_bg_figs = []

    for idx, el in enumerate(children):
        if not past_cover:
            ppr_c = el.find(W + "pPr") if el.tag == W + "p" else None
            if ppr_c is not None and ppr_c.find(W + "sectPr") is not None:
                past_cover = True
            continue
        if el.tag != W + "p":
            continue
        drawings = el.findall(f".//{W}drawing")
        if not drawings:
            continue

        # Look ahead for nearest caption label (e.g. "图5-1 ...")
        cap_label = f"para#{idx}"
        for j in range(idx + 1, min(idx + 3, len(children))):
            if children[j].tag != W + "p":
                break
            nt = "".join(t.text or "" for t in children[j].iter(W + "t")).strip()
            if nt:
                m_cap = re.match(r"^(图\s*\d+(?:-\d+)?|Figure\s+\d+(?:\.\d+)?)", nt, re.IGNORECASE)
                if m_cap:
                    cap_label = re.sub(r"\s+", "", m_cap.group(1))
                break

        p_txt = "".join(t.text or "" for t in el.iter(W + "t")).strip()
        ppr = el.find(W + "pPr")
        for dr in drawings:
            ext = dr.find(f".//{WP}extent")
            if ext is None:
                continue
            try:
                w_cm = int(ext.get("cx", "0")) / 360000.0
                h_cm = int(ext.get("cy", "0")) / 360000.0
            except ValueError:
                continue
            if w_cm < 4.0:
                continue  # skip tiny inline icons/emblems

            # Check image host paragraph spacing / grid / indent (standalone figure paragraphs)
            if len(p_txt) <= 12:
                snap = ppr.find(W + "snapToGrid") if ppr is not None else None
                sp = ppr.find(W + "spacing") if ppr is not None else None
                ind = ppr.find(W + "ind") if ppr is not None else None
                has_snap0 = snap is not None and snap.get(W + "val") == "0"
                bad_line = False
                if sp is None:
                    bad_line = True  # inherits Normal 1.5x line spacing -> 50% phantom height bloat
                else:
                    lr = sp.get(W + "lineRule")
                    lv = int(sp.get(W + "line")) if (sp.get(W + "line") or "").isdigit() else None
                    if lr == "auto" and lv is not None and lv > 260:
                        bad_line = True
                fl_val = int(ind.get(W + "firstLine")) if (ind is not None and (ind.get(W + "firstLine") or "").isdigit()) else 0
                reasons = []
                if not has_snap0:
                    reasons.append("snapToGrid!=0")
                if bad_line:
                    reasons.append("line>1.0x/inherited")
                if fl_val > 0:
                    reasons.append(f"firstLine={fl_val}dxa")
                if reasons:
                    img_para_issues.append((cap_label, f"{w_cm:.2f}cm", ",".join(reasons)))

            blip = dr.find(f".//{A}blip")
            rid = blip.get(R_OFF + "embed") if blip is not None else None
            media_path = rels_map.get(rid) if rid else None
            px_w = px_h = None
            eff_dpi = None
            corner_luma = None
            if Image is not None and media_path and media_path in z.namelist():
                try:
                    with Image.open(io.BytesIO(z.read(media_path))) as im:
                        px_w, px_h = im.size
                        eff_dpi = round(px_w / (w_cm / 2.54), 1)
                        rgb = im.convert("RGB")
                        pts = [
                            (min(2, px_w - 1), min(2, px_h - 1)),
                            (max(0, px_w - 3), min(2, px_h - 1)),
                            (min(2, px_w - 1), max(0, px_h - 3)),
                            (max(0, px_w - 3), max(0, px_h - 3)),
                        ]
                        lumas = [
                            0.299 * rgb.getpixel(pt)[0] + 0.587 * rgb.getpixel(pt)[1] + 0.114 * rgb.getpixel(pt)[2]
                            for pt in pts
                        ]
                        corner_luma = round(sum(lumas) / len(lumas), 1)
                except Exception:
                    pass

            fig_records.append(
                {
                    "label": cap_label,
                    "media": os.path.basename(media_path) if media_path else "?",
                    "w_cm": round(w_cm, 2),
                    "h_cm": round(h_cm, 2),
                    "px": (px_w, px_h) if px_w else None,
                    "eff_dpi": eff_dpi,
                    "corner_luma": corner_luma,
                }
            )
            if eff_dpi is not None and eff_dpi < min_fig_dpi:
                low_dpi_figs.append((cap_label, f"{px_w}x{px_h}", f"{w_cm:.2f}cm", f"{eff_dpi:.1f}dpi"))
            if px_w is not None and px_w >= 900 and (px_w / max(px_h, 1)) >= 1.25:
                if w_cm < min(min_fig_width_cm, text_width_cm - 0.5):
                    narrow_figs.append((cap_label, f"{w_cm:.2f}cm", f"text_w={text_width_cm:.1f}cm"))
            if corner_luma is not None and 175.0 < corner_luma < 248.0:
                tinted_bg_figs.append((cap_label, f"corner_luma={corner_luma}"))

    # Caption sequence continuity & cross-reference audit (图X-Y / 表X-Y)
    cap_seq_issues = []
    orphan_captions = []
    cap_lists = {"图": [], "表": []}
    non_cap_lines = []
    for pt in all_paras:
        st = pt.strip()
        if not st:
            continue
        m_ft = re.match(r"^([图表])\s*(\d+)-(\d+)(?:\s|$)", st)
        if m_ft and "\t" not in st:
            kind, ch, num = m_ft.group(1), int(m_ft.group(2)), int(m_ft.group(3))
            cap_lists[kind].append((f"{kind}{ch}-{num}", ch, num))
        else:
            # Skip TOC-like lines with trailing page numbers separated by tabs
            if "\t" in st and re.search(r"\t\d+$", st):
                continue
            non_cap_lines.append(st)

    body_ref_text = "\n".join(non_cap_lines)
    for kind, items in cap_lists.items():
        by_ch = {}
        seen = set()
        for label, ch, num in items:
            if label in seen:
                cap_seq_issues.append(f"duplicate caption {label}")
            seen.add(label)
            by_ch.setdefault(ch, []).append(num)
            pat = re.compile(rf"{re.escape(kind)}\s*{ch}-{num}(?!\d)")
            if not pat.search(body_ref_text):
                orphan_captions.append(label)
        for ch, nums in sorted(by_ch.items()):
            expected = list(range(1, len(nums) + 1))
            if nums != expected:
                cap_seq_issues.append(f"{kind}{ch}-* sequence {nums} != {expected}")

    return {
        "figures": fig_records,
        "img_para_issues": img_para_issues,
        "low_dpi_figs": low_dpi_figs,
        "narrow_figs": narrow_figs,
        "tinted_bg_figs": tinted_bg_figs,
        "cap_seq_issues": cap_seq_issues,
        "orphan_captions": orphan_captions,
    }


def audit_docx_xml(
    docx_path,
    validator_path=DEFAULT_VALIDATOR,
    check_metadata=False,
    forbid_year=None,
    strict_omml=False,
    check_links=False,
    check_figures=False,
    min_fig_dpi=200.0,
    min_fig_width_cm=12.5,
    has_pdf=True,
):
    print(f"=== [1/3] DOCX XML Audit: {os.path.basename(docx_path)} ===")
    issues = []
    with zipfile.ZipFile(docx_path) as z:
        dir_entries = [i.filename for i in z.infolist() if i.filename.endswith("/")]
        doc_xml = z.read("word/document.xml")
        settings_xml = z.read("word/settings.xml") if "word/settings.xml" in z.namelist() else None
        meta_info, meta_warns = _audit_docx_metadata(z, forbid_year=forbid_year)
        link_info = _audit_docx_links(z) if check_links else None
        root = ET.fromstring(doc_xml)
        meta = _extract_docx_layout_meta(root, settings_xml)
        all_paras = ["".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p")]
        fig_audit = (
            _audit_docx_figures(
                z,
                root,
                all_paras,
                text_width_cm=meta["text_width_cm"],
                min_fig_dpi=min_fig_dpi,
                min_fig_width_cm=min_fig_width_cm,
            )
            if check_figures
            else None
        )
    if dir_entries:
        issues.append(f"ZIP contains {len(dir_entries)} directory entries")

    omml = _audit_omml_runs(root)

    red_runs = []
    for r in root.iter(W + "r"):
        col = r.find(f"{W}rPr/{W}color")
        if col is not None and (col.get(W + "val") or "").upper() in ("FF0000", "C00000", "EE0000", "RED"):
            t = "".join(x.text or "" for x in r.iter(W + "t")).strip()
            if t:
                red_runs.append(t[:35])
    if red_runs:
        issues.append(f"Red text runs found ({len(red_runs)}): {red_runs[:3]}")

    full_txt = "\n".join(all_paras)
    for bad in ("……", "***", "TODO", "报告完成时请删除", "根据自己的背景进行替换"):
        if bad in full_txt:
            issues.append(f"Placeholder text found: {bad!r}")

    for ch_name, ch in [("ZWSP", "\u200b"), ("ZWNJ", "\u200c"), ("SHY", "\u00ad"), ("NBSP", "\u00a0")]:
        cnt = full_txt.count(ch)
        if cnt:
            issues.append(f"Invisible char {ch_name} count={cnt}")

    wrap0 = sum(1 for p in root.iter(W + "p") if p.find(f"{W}pPr/{W}wordWrap[@{W}val='0']") is not None)
    figs = [re.match(r"^(图\d+-\d+)", p.strip()).group(1) for p in all_paras if re.match(r"^图\d+-\d+\s", p.strip())]
    tbls = [re.match(r"^(表\d+-\d+)", p.strip()).group(1) for p in all_paras if re.match(r"^表\d+-\d+\s", p.strip())]
    has_urls = bool(re.search(r"https?://", full_txt))

    print(f"  zip_dirs={len(dir_entries)} | red_runs={len(red_runs)} | wordWrap0={wrap0} | figs={len(figs)} | tbls={len(tbls)}")
    print(
        f"  docGrid_linePitch={meta['doc_grids']} (auto_max_dy={meta['recommended_max_dy']}pt) | "
        f"charSpacingCtrl={meta['csc_val']} | uiCompat97={meta['has_uicompat']} | snapped_tbl_spacers={meta['snapped_tbl_spacers']}"
    )
    if omml["total_omath"] > 0:
        print(
            f"  OMML: equations={omml['total_omath']} | wps_unsafe_italic_runs={omml['unsafe_italic_runs']} | "
            f"nor_sty_conflicts={omml['nor_conflict_runs']} | cambria_runs={omml['cambria_runs']}"
        )
        if omml["nor_conflict_runs"] > 0:
            issues.append(f"OMML <m:nor/> conflicts with <m:sty>/<m:scr>/<m:lit> ({omml['nor_conflict_runs']} runs) — breaks XSD")
        if omml["unsafe_italic_runs"] > 0:
            msg = (
                f"OMML has {omml['unsafe_italic_runs']} math-italic run(s) without <m:nor/> "
                "(WPS maps these to SMP glyphs that can render as [?] tofu boxes; run fix_docx_cjk.py --fix-omml)"
            )
            if strict_omml:
                issues.append(msg)
            else:
                print(f"  [HINT] {msg}")

    if check_metadata or forbid_year:
        print(
            f"  Metadata: creator={meta_info['creator']!r} | modifiedBy={meta_info['lastModifiedBy']!r} | "
            f"created={meta_info['created']!r} | modified={meta_info['modified']!r} | "
            f"app={meta_info['app']!r} | custom_xml={meta_info['has_custom_xml']} | zip_years={meta_info['zip_years']}"
        )
        for mw in meta_warns:
            print(f"  [WARN metadata] {mw}")
            issues.append(mw)

    if check_links and link_info is not None:
        print(
            f"  DOCX Links: w:hyperlink={link_info['hyperlinks_total']} "
            f"(external={link_info['hyperlinks_external']}, anchor={link_info['hyperlinks_anchor']}) | "
            f"external_rels={len(link_info['external_rels'])}"
        )
        if link_info["dead_private_rels"]:
            issues.append(f"dead_private_urls(docx_rels)={len(link_info['dead_private_rels'])}: {link_info['dead_private_rels'][:3]}")
            for rname, tgt in link_info["dead_private_rels"][:5]:
                print(f"    [FAIL dead_private_urls] {rname} -> {tgt!r}")
        if not has_pdf:
            # Fallback text scan when no PDF is supplied
            priv_docx = []
            tld_docx = []
            in_refs_docx = False
            for idx_p, pt in enumerate(all_paras, 1):
                st = pt.strip()
                if st in ("参考文献", "References", "REFERENCES"):
                    in_refs_docx = True
                elif in_refs_docx and st in ("致谢", "致 谢", "附录", "Acknowledgments"):
                    in_refs_docx = False
                for m in PRIVATE_URL_RE.finditer(st):
                    priv_docx.append((f"para#{idx_p}", m.group(0)))
                if not in_refs_docx:
                    masked = ANY_URL_RE.sub(" ", st)
                    for m in IANA_TLD_COLLISION_RE.finditer(masked):
                        tld_docx.append((f"para#{idx_p}", m.group(1)))
            if priv_docx:
                issues.append(f"dead_private_urls={len(priv_docx)}: {priv_docx[:3]}")
                for it in priv_docx[:5]:
                    print(f"    [FAIL dead_private_urls] {it[0]}: {it[1]!r} (explicit private/loopback URL — remove http(s):// scheme)")
            if tld_docx:
                uniq_toks = sorted({tok for _, tok in tld_docx})
                print(
                    f"  [INFO edge_autolink] {len(tld_docx)} plain-text IANA-TLD token(s) outside References "
                    f"(e.g. {uniq_toks[:8]}). Note: Microsoft Edge's Adobe Acrobat PDF viewer heuristically "
                    f"auto-links bare .sh/.py/.io/.com tokens client-side; this is a viewer behavior, NOT a "
                    f"DOCX/PDF defect — keep plain ASCII intact and NEVER insert \\u200b or empty /Link hacks."
                )

    if meta["csc_val"] == "compressPunctuation" and has_urls:
        print("  [HINT] settings.xml uses compressPunctuation with URLs; switch to doNotCompress if hyphenated URLs kick to next line.")
    if meta["snapped_tbl_spacers"] > 0:
        print(f"  [HINT] {meta['snapped_tbl_spacers']} empty paragraph(s) after tables snap to docGrid (~20pt tall); use fix_docx_cjk.py --fix-table-spacers.")
    if fig_audit is not None:
        recs = fig_audit["figures"]
        dpis = [r["eff_dpi"] for r in recs if r["eff_dpi"] is not None]
        widths = [r["w_cm"] for r in recs]
        dpi_summary = f"min={min(dpis):.1f}dpi, max={max(dpis):.1f}dpi" if dpis else "n/a"
        w_summary = f"{min(widths):.2f}-{max(widths):.2f}cm" if widths else "n/a"
        print(
            f"  Figures Print Audit (text_width={meta['text_width_cm']}cm): body_figs={len(recs)} | "
            f"embed_w={w_summary} | eff_dpi=({dpi_summary}) | "
            f"img_para_issues={len(fig_audit['img_para_issues'])} | low_dpi(<{min_fig_dpi:.0f})={len(fig_audit['low_dpi_figs'])} | "
            f"narrow(<{min_fig_width_cm:.1f}cm)={len(fig_audit['narrow_figs'])} | "
            f"cap_seq_issues={len(fig_audit['cap_seq_issues'])} | orphan_captions={len(fig_audit['orphan_captions'])}"
        )
        if fig_audit["img_para_issues"]:
            issues.append(f"image_para_spacing_or_grid={len(fig_audit['img_para_issues'])}: {fig_audit['img_para_issues'][:4]}")
            for it in fig_audit["img_para_issues"][:8]:
                print(f"    [WARN img_para] {it[0]} ({it[1]}): {it[2]} (run fix_docx_cjk.py --fix-image-paras)")
        if fig_audit["low_dpi_figs"]:
            issues.append(f"low_dpi_figures(<{min_fig_dpi:.0f}dpi)={len(fig_audit['low_dpi_figs'])}: {fig_audit['low_dpi_figs'][:4]}")
            for it in fig_audit["low_dpi_figs"][:8]:
                print(f"    [FAIL low_dpi] {it[0]} px={it[1]} w={it[2]} eff={it[3]}")
        if fig_audit["narrow_figs"]:
            for it in fig_audit["narrow_figs"][:8]:
                print(f"    [HINT narrow_fig] {it[0]} embed_w={it[1]} ({it[2]}; consider 14.5-15.4cm full print width so small labels stay legible)")
        if fig_audit["tinted_bg_figs"]:
            print(f"    [INFO tinted_bg] {len(fig_audit['tinted_bg_figs'])} figure(s) have non-white tinted background corners: {fig_audit['tinted_bg_figs'][:5]} (pure #FFFFFF blends cleanly on printed A4)")
        if fig_audit["cap_seq_issues"]:
            issues.append(f"caption_sequence={len(fig_audit['cap_seq_issues'])}: {fig_audit['cap_seq_issues'][:4]}")
            for it in fig_audit["cap_seq_issues"][:8]:
                print(f"    [FAIL caption_seq] {it}")
        if fig_audit["orphan_captions"]:
            issues.append(f"unreferenced_captions={len(fig_audit['orphan_captions'])}: {fig_audit['orphan_captions'][:6]}")
            for it in fig_audit["orphan_captions"][:8]:
                print(f"    [WARN orphan_caption] {it} is never cited in body text")
    if figs:
        print(f"  figure_captions: {figs}")
    if tbls:
        print(f"  table_captions:  {tbls}")

    if validator_path and os.path.exists(validator_path):
        print("=== [2/3] OOXML XSD Validation (validate.py) ===")
        res = subprocess.run([sys.executable, "-B", validator_path, docx_path], capture_output=True, text=True)
        out = (res.stdout + res.stderr).strip()
        for line in out.splitlines():
            if line.strip():
                print(f"  {line}")
        if res.returncode != 0:
            issues.append("OOXML XSD validation FAILED (exit != 0)")
    else:
        print("=== [2/3] Built-in OOXML Order Check (validate.py not found) ===")
        ppr_order = {
            n: i for i, n in enumerate([
                "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
                "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
                "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
                "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
                "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
                "suppressOverlap", "jc", "textDirection", "textAlignment",
                "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
                "sectPr", "pPrChange",
            ])
        }
        style_order = {
            n: i for i, n in enumerate([
                "name", "aliases", "basedOn", "next", "link", "autoRedefine",
                "hidden", "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat",
                "locked", "personal", "personalCompose", "personalReply", "rsid",
                "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr",
            ])
        }
        ppr_bad = sum(
            1 for p in root.iter(W + "pPr")
            if [ppr_order.get(c.tag.split("}")[-1], 999) for c in list(p)]
            != sorted(ppr_order.get(c.tag.split("}")[-1], 999) for c in list(p))
        )
        style_bad = 0
        with zipfile.ZipFile(docx_path) as z:
            if "word/styles.xml" in z.namelist():
                sroot = ET.fromstring(z.read("word/styles.xml"))
                style_bad = sum(
                    1 for s in sroot.iter(W + "style")
                    if [style_order.get(c.tag.split("}")[-1], 999) for c in list(s)]
                    != sorted(style_order.get(c.tag.split("}")[-1], 999) for c in list(s))
                )
        shd_bad = sum(1 for s in root.iter(W + "shd") if (W + "val") not in s.attrib)
        print(f"  pPr_bad={ppr_bad} | style_bad={style_bad} | shd_no_val={shd_bad} | uiCompat97={meta['has_uicompat']}")
        if ppr_bad:
            issues.append(f"Misordered CT_PPr elements in document.xml: {ppr_bad}")
        if style_bad:
            issues.append(f"Misordered CT_Style elements in styles.xml: {style_bad}")
        if shd_bad:
            issues.append(f"<w:shd> missing required w:val: {shd_bad}")
        if meta["has_uicompat"]:
            issues.append("Deprecated <w:uiCompat97To2003/> found in word/settings.xml")

    return issues, meta


def _group_chars_into_lines(chars, y_tol=4.0):
    lines = []
    for c in sorted(chars, key=lambda x: (round(x["top"], 1), x["x0"])):
        if not lines or abs(c["top"] - lines[-1][0]["top"]) > y_tol:
            lines.append([c])
        else:
            lines[-1].append(c)
    return [sorted(ln, key=lambda x: x["x0"]) for ln in lines]


def _audit_pdf_metadata(pdf_path, forbid_year=None):
    """Optionally inspect PDF Info dict and XMP packet using pypdf if installed."""
    warns = []
    try:
        from pypdf import PdfReader
    except ImportError:
        return None, warns

    reader = PdfReader(pdf_path)
    md = reader.metadata or {}
    info = {
        "author": str(md.get("/Author", "")),
        "creator": str(md.get("/Creator", "")),
        "producer": str(md.get("/Producer", "")),
        "creation_date": str(md.get("/CreationDate", "")),
        "mod_date": str(md.get("/ModDate", "")),
        "has_xmp": reader.xmp_metadata is not None,
    }
    if any(k in (info["creator"] + info["producer"]).lower() for k in ("wps", "kingsoft")):
        warns.append(f"PDF metadata leaks WPS/Kingsoft: Creator={info['creator']!r}, Producer={info['producer']!r}")
    if forbid_year:
        fy = str(forbid_year)
        for field in ("creation_date", "mod_date"):
            if fy in info[field]:
                warns.append(f"PDF {field} contains forbidden year {fy}: {info[field]!r}")
    return info, warns


def _audit_references_pages(pdf, ref_page_indices, issues):
    """Audit References pages: hanging-indent left alignment (tx0), right-edge uniformity, and wide word gaps."""
    ref_tx0s = []
    ref_widegaps = []
    ref_rgaps = []
    total_ref_lines = 0

    for pi0 in ref_page_indices:
        page = pdf.pages[pi0]
        h = page.height
        chars = [c for c in page.chars if c["text"] not in ("\n", "\r") and c["top"] < h - 65]
        lines = _group_chars_into_lines(chars, y_tol=4.0)
        ref_lines = []
        for ln in lines:
            txt = "".join(c["text"] for c in ln).strip()
            if txt in ("参考文献", "References", "REFERENCES"):
                continue
            ref_lines.append((ln, txt))
        if not ref_lines:
            continue

        left_margin = min(ln[0]["x0"] for ln, _ in ref_lines)
        right_edges = [ln[-1]["x1"] for ln, txt in ref_lines if len(txt) > 35]
        rmargin = max(right_edges) if right_edges else 524.0

        wrapped_x0s = [ln[0]["x0"] for ln, txt in ref_lines if not re.match(r"^\[\d+\]", txt)]
        expected_tx0 = sorted(wrapped_x0s)[len(wrapped_x0s) // 2] if wrapped_x0s else (left_margin + 21.0)

        for idx, (ln, txt) in enumerate(ref_lines):
            total_ref_lines += 1
            starts_entry = bool(re.match(r"^\[\d+\]", txt))
            if starts_entry:
                rb_idx = next((k for k, c in enumerate(ln) if c["text"] == "]"), -1)
                after = [c for c in ln[rb_idx + 1:] if c["text"].strip()] if rb_idx >= 0 else []
                tx0 = after[0]["x0"] if after else ln[0]["x0"]
            else:
                tx0 = ln[0]["x0"]
            ref_tx0s.append(round(tx0, 1))

            is_nonfinal = (idx + 1 < len(ref_lines)) and (not re.match(r"^\[\d+\]", ref_lines[idx + 1][1]))
            if is_nonfinal:
                rgap = rmargin - ln[-1]["x1"]
                if rgap > 14.0:
                    ref_rgaps.append((pi0 + 1, round(rgap, 1), txt[:36]))
                gaps = []
                for a, b in zip(ln, ln[1:]):
                    if a["x0"] < expected_tx0 - 2.0:
                        continue
                    g = (a["x1"] - a["x0"]) if a["text"] == " " else (b["x0"] - a["x1"])
                    gaps.append(g)
                if gaps and max(gaps) > 6.8:
                    ref_widegaps.append((pi0 + 1, round(max(gaps), 1), txt[:44]))

    if total_ref_lines:
        tx0_spread = round(max(ref_tx0s) - min(ref_tx0s), 1)
        pages_1idx = [p + 1 for p in ref_page_indices]
        print(
            f"  References pages {pages_1idx} ({total_ref_lines} lines): "
            f"tx0_spread={tx0_spread}pt | ref_rgaps(>14pt)={len(ref_rgaps)} | ref_widegaps(>6.8pt)={len(ref_widegaps)}"
        )
        if tx0_spread > 2.0:
            issues.append(f"ref_tx0_misaligned: spread={tx0_spread}pt (use hanging tab stop '[N]\\tText')")
        if ref_rgaps:
            issues.append(f"ref_rgaps={len(ref_rgaps)}: {ref_rgaps[:3]}")
            for it in ref_rgaps[:5]:
                print(f"    [WARN ref_rgaps] P{it[0]} rgap={it[1]}pt | {it[2]!r}")
        if ref_widegaps:
            issues.append(f"ref_widegaps={len(ref_widegaps)}: {ref_widegaps[:3]}")
            for it in ref_widegaps[:5]:
                print(f"    [WARN ref_widegaps] P{it[0]} max_gap={it[1]}pt | {it[2]!r}")


def _is_monospace_font(fontname):
    fn = (fontname or "").lower()
    return any(m in fn for m in ("consolas", "courier", "mono", "menlo", "fira", "sourcecode"))


def _has_heading_in_span(page, y_top, y_bot):
    """Return True if a clear section heading (large font or numbered outline heading) sits inside (y_top, y_bot)."""
    span_chars = [
        c for c in page.chars
        if c["text"] not in ("\n", "\r") and (y_top + 2.0) <= c["top"] <= (y_bot - 2.0)
    ]
    if not span_chars:
        return False
    for ln in _group_chars_into_lines(span_chars, y_tol=4.0):
        txt = "".join(c["text"] for c in ln).strip()
        sizes = [c.get("size", 0.0) for c in ln if c["text"].strip()]
        max_sz = max(sizes) if sizes else 0.0
        if max_sz >= 13.0 and (
            re.match(r"^\d+(?:\.\d+)*\s+\S", txt) or re.match(r"^第[一二三四五六七八九十\d]+[章节]", txt)
        ):
            return True
    return False


def _detect_excluded_blocks(page, h):
    """Detect bounding boxes of shaded code/callout boxes and genuine academic three-line tables.

    Returns (bboxes, three_line_tables), where each three_line_table is (x0, y0, y1, x1, y2).
    """
    bboxes = []
    shaded_edges = []
    # 1) Shaded boxes (code blocks / placeholder frames / callouts)
    for rc in page.rects:
        if rc["top"] < h - 65 and (rc["x1"] - rc["x0"]) > 250 and (rc["bottom"] - rc["top"]) > 12:
            bboxes.append((rc["x0"] - 2, rc["top"] - 2, rc["x1"] + 2, rc["bottom"] + 2))
            shaded_edges.append((rc["top"], rc["bottom"]))

    # 2) Academic three-line tables (3 full-width horizontal rules of matching span, excluding shaded-box borders)
    hlines = []
    for ln in page.lines:
        if ln["top"] < h - 65 and abs(ln["bottom"] - ln["top"]) < 3.0 and (ln["x1"] - ln["x0"]) > 250:
            y = round(ln["top"], 1)
            if not any(abs(y - st) <= 3.0 or abs(y - sb) <= 3.0 for st, sb in shaded_edges):
                hlines.append((y, ln["x0"], ln["x1"]))
    for rc in page.rects:
        if rc["top"] < h - 65 and abs(rc["bottom"] - rc["top"]) < 3.0 and (rc["x1"] - rc["x0"]) > 250:
            y = round(rc["top"], 1)
            if not any(abs(y - st) <= 3.0 or abs(y - sb) <= 3.0 for st, sb in shaded_edges):
                hlines.append((y, rc["x0"], rc["x1"]))

    # Deduplicate rules within 2.5pt vertically
    hlines.sort(key=lambda t: t[0])
    dedup = []
    for y, x0, x1 in hlines:
        if not dedup or abs(y - dedup[-1][0]) > 2.5:
            dedup.append((y, x0, x1))

    # Group consecutive horizontal rules into three-line tables with matching horizontal span
    three_line_tables = []
    idx = 0
    while idx + 2 < len(dedup):
        y0, x0_0, x1_0 = dedup[idx]
        y1, x0_1, x1_1 = dedup[idx + 1]
        y2, x0_2, x1_2 = dedup[idx + 2]
        if (
            10.0 <= (y1 - y0) <= 85.0
            and (y2 - y1) <= 650.0
            and abs(x0_0 - x0_2) < 6.0
            and abs(x1_0 - x1_2) < 6.0
            and abs(x0_0 - x0_1) < 6.0
            and abs(x1_0 - x1_1) < 6.0
            and not _has_heading_in_span(page, y1, y2)
        ):
            tx0, tx1 = min(x0_0, x0_2), max(x1_0, x1_2)
            bboxes.append((tx0 - 4, y0 - 2, tx1 + 4, y2 + 2))
            three_line_tables.append((tx0, y0, y1, tx1, y2))
            idx += 3
            continue
        idx += 1
    return bboxes, three_line_tables


def _detect_excluded_block_bboxes(page, h):
    """Backward-compatible wrapper returning only excluded bounding boxes."""
    bboxes, _ = _detect_excluded_blocks(page, h)
    return bboxes


def _audit_three_line_table_cells(page, pi, tbl_tuple, unit_splits, tbl_orphans):
    """Infer column gutters inside an academic three-line table and scan wrapped cells for unit splits & 1-char orphans."""
    tx0, y0, y1, tx1, y2 = tbl_tuple
    tchars = [
        c for c in page.chars
        if c["text"] not in ("\n", "\r", " ")
        and tx0 - 2 <= c["x0"] and c["x1"] <= tx1 + 2
        and y0 - 1 <= c["top"] and c["bottom"] <= y2 + 1
    ]
    if not tchars:
        return
    ix0, ix1 = int(tx0), int(tx1)
    if ix1 <= ix0:
        return
    occ = [0] * (ix1 - ix0 + 2)
    for c in tchars:
        a = max(0, int(c["x0"]) - ix0)
        b = min(len(occ) - 1, int(c["x1"]) - ix0)
        for k in range(a, b + 1):
            occ[k] += 1
    gutters = []
    i = 0
    while i < len(occ):
        if occ[i] == 0:
            j = i
            while j < len(occ) and occ[j] == 0:
                j += 1
            if (j - i) >= 4 and i > 5 and j < len(occ) - 5:
                gutters.append(ix0 + (i + j) / 2.0)
            i = j
        else:
            i += 1
    col_bounds = [tx0 - 2.0] + gutters + [tx1 + 2.0]

    bchars = [c for c in page.chars if c["text"] not in ("\n", "\r") and y1 <= c["top"] <= y2 + 1.0]
    for ci in range(len(col_bounds) - 1):
        cx0, cx1 = col_bounds[ci], col_bounds[ci + 1]
        col_w = cx1 - cx0
        if col_w <= 10.0:
            continue
        cchars = [c for c in bchars if c["x0"] >= cx0 and c["x1"] <= cx1]
        clines = _group_chars_into_lines(cchars, y_tol=3.5)
        for li in range(len(clines) - 1):
            ln, nxt = clines[li], clines[li + 1]
            t1 = "".join(c["text"] for c in ln).strip()
            t2 = "".join(c["text"] for c in nxt).strip()
            dy = nxt[0]["top"] - ln[0]["top"]
            # Same-cell wrap heuristic: intra-cell line spacing (<=20.5pt), line 1 fills >=65% col width, matching left x0
            if (
                dy <= 20.5
                and (ln[-1]["x1"] - ln[0]["x0"]) > 0.65 * col_w
                and abs(nxt[0]["x0"] - ln[0]["x0"]) < 12.0
            ):
                if re.search(r"\d$", t1) and UNIT_SPLIT_RE.match(t2):
                    unit_splits.append((f"P{pi}-T-C{ci + 1}", t1[-14:], t2[:14]))
                next_dy = (clines[li + 2][0]["top"] - nxt[0]["top"]) if li + 2 < len(clines) else 999.0
                if (
                    next_dy > 20.5
                    and re.fullmatch(r"[\u4e00-\u9fff][，。；：！？、）\)]*", t2)
                    and not (t1 and t1[-1] in "。！？；")
                ):
                    tbl_orphans.append((f"P{pi}-T-C{ci + 1}", t1[-12:], t2))


def _audit_pdf_links(pdf, ref_page_indices, issues):
    """Audit PDF /Annots (internal /Dest vs external /URI vs malformed empty /Link), private-IP URLs, and Edge TLD risk."""
    try:
        from pdfminer.pdftypes import resolve1
    except ImportError:
        resolve1 = lambda x: x

    ref_set_1idx = {p + 1 for p in ref_page_indices}
    internal_dest_count = 0
    internal_dest_pages = set()
    external_uri_annots = []
    malformed_empty_links = []
    dead_private_urls = []
    edge_autolink_hits = []

    for pi, page in enumerate(pdf.pages, 1):
        for annot in (page.annots or []):
            data = annot.get("data") or {}
            st = data.get("Subtype", "")
            st_name = getattr(st, "name", str(st)).strip("/'\"")
            if st_name != "Link":
                continue
            uri = annot.get("uri")
            act = resolve1(data.get("A")) if "A" in data else None
            if not uri and isinstance(act, dict) and "URI" in act:
                raw_uri = resolve1(act["URI"])
                uri = raw_uri.decode("utf-8", errors="ignore") if isinstance(raw_uri, (bytes, bytearray)) else str(raw_uri)
            has_dest = "Dest" in data
            act_s = ""
            if isinstance(act, dict) and "S" in act:
                s_val = resolve1(act["S"])
                act_s = getattr(s_val, "name", str(s_val)).strip("/'\"")
            if uri:
                external_uri_annots.append((pi, uri))
                if PRIVATE_URL_RE.search(uri):
                    dead_private_urls.append((f"P{pi}-Annot", uri))
            elif has_dest or act_s in ("GoTo", "GoToR", "Named"):
                internal_dest_count += 1
                internal_dest_pages.add(pi)
            elif act is None:
                malformed_empty_links.append((pi, round(annot.get("x0", 0), 1), round(annot.get("top", 0), 1)))

        page_txt = page.extract_text(x_tolerance=1.5) or ""
        for m in PRIVATE_URL_RE.finditer(page_txt):
            dead_private_urls.append((f"P{pi}", m.group(0)))
        if pi not in ref_set_1idx:
            masked = ANY_URL_RE.sub(" ", page_txt)
            for m in IANA_TLD_COLLISION_RE.finditer(masked):
                edge_autolink_hits.append((pi, m.group(1)))

    print(
        f"  PDF Links (/Annots): internal_dest={internal_dest_count} (pages={sorted(internal_dest_pages)}) | "
        f"external_uri={len(external_uri_annots)} | malformed_empty_links={len(malformed_empty_links)} | "
        f"dead_private_urls={len(dead_private_urls)}"
    )
    if malformed_empty_links:
        issues.append(f"malformed_empty_links={len(malformed_empty_links)}: {malformed_empty_links[:4]}")
        for ml in malformed_empty_links[:6]:
            print(f"    [FAIL malformed_empty_link] P{ml[0]} pos=({ml[1]},{ml[2]}) (empty /Link violates PDF/UA)")
    if dead_private_urls:
        issues.append(f"dead_private_urls={len(dead_private_urls)}: {dead_private_urls[:4]}")
        for loc, url in dead_private_urls[:8]:
            print(f"    [FAIL dead_private_urls] {loc}: {url!r} (explicit private/loopback URL — remove http(s):// scheme)")
    if edge_autolink_hits:
        pages_hit = sorted({p for p, _ in edge_autolink_hits})
        uniq_tokens = sorted({tok for _, tok in edge_autolink_hits})
        print(
            f"  [INFO edge_autolink] {len(edge_autolink_hits)} plain-text IANA-TLD token(s) outside References "
            f"across {len(pages_hit)} page(s) {pages_hit}: {uniq_tokens[:10]}"
        )
        print(
            "    Note: Microsoft Edge (Adobe Acrobat PDF engine) heuristically auto-links bare .sh/.py/.io/.com "
            "tokens client-side (e.g. init-hosts.sh -> file:/// ERR_FILE_NOT_FOUND). This is a viewer heuristic, "
            "NOT a DOCX/PDF defect — keep plain ASCII intact and NEVER insert \\u200b, U+2024, or empty /Link hacks."
        )


def audit_pdf_layout(
    pdf_path,
    min_pages=None,
    max_pages=None,
    check_p2_blank=False,
    body_start_page=3,
    bottom_margin_pt=72.0,
    left_margin_pt=85.0,
    max_body_dy=27.3,
    widegap_threshold=6.5,
    max_cjk_stretch=2.2,
    max_bottom_gap=None,
    report_gaps=False,
    check_refs=True,
    check_metadata=False,
    forbid_year=None,
    strict_orphans=False,
    check_links=False,
):
    import pdfplumber

    print(f"=== [3/3] PDF Coordinate & Glyph Audit: {os.path.basename(pdf_path)} ===")
    issues = []

    if check_metadata or forbid_year:
        pmeta, pwarns = _audit_pdf_metadata(pdf_path, forbid_year=forbid_year)
        if pmeta is not None:
            print(
                f"  PDF Metadata: Author={pmeta['author']!r} | Creator={pmeta['creator']!r} | "
                f"CreationDate={pmeta['creation_date']!r} | ModDate={pmeta['mod_date']!r} | XMP={pmeta['has_xmp']}"
            )
            for pw in pwarns:
                print(f"  [WARN pdf_metadata] {pw}")
                issues.append(pw)

    with pdfplumber.open(pdf_path) as pdf:
        n_pages = len(pdf.pages)
        print(
            f"  Total pages: {n_pages} (line_dy_ceiling={max_body_dy:.1f}pt, "
            f"widegap_thresh={widegap_threshold:.1f}pt, max_cjk_stretch={max_cjk_stretch:.1f}pt)"
        )
        if min_pages is not None and n_pages < min_pages:
            issues.append(f"Page count {n_pages} < min_pages {min_pages}")
        if max_pages is not None and n_pages > max_pages:
            issues.append(f"Page count {n_pages} > max_pages {max_pages}")

        # Cover underlines
        p1 = pdf.pages[0]
        ulines = [l for l in p1.lines if abs(l["top"] - l["bottom"]) < 2 and (l["x1"] - l["x0"]) > 100]
        if ulines:
            x1s = [round(l["x1"], 1) for l in ulines]
            spread = round(max(x1s) - min(x1s), 1)
            print(f"  Cover underlines x1: {x1s} (spread={spread}pt)")
            if spread > 6.0:
                issues.append(f"Cover underline misalignment: spread={spread}pt ({x1s})")

        if check_p2_blank and n_pages >= 2:
            p2_txt = (pdf.pages[1].extract_text() or "").strip()
            print(f"  Page 2 blank: {p2_txt == ''}")
            if p2_txt:
                issues.append(f"Page 2 is not blank: {p2_txt[:40]!r}")

        body_rgaps, body_widegaps, cjk_stretch, num_splits, unit_splits = [], [], [], [], []
        single_splits, fig_splits, lead_spaces, leading_slash_wraps = [], [], [], []
        para_orphans, tbl_orphans = [], []
        tbl_rgaps, nested_tables_info = [], []
        broken_glyphs, smp_glyphs, cambria_chars, italic_si_units = [], [], [], []
        page_metrics = []
        ref_page_indices = []
        in_refs = False
        wrap_x0_ceiling = left_margin_pt + 2.5

        for pi, page in enumerate(pdf.pages, 1):
            h = page.height
            chars = [c for c in page.chars if c["text"] not in ("\n", "\r")]

            # 1) Full-page glyph & CMap integrity scan (catches WPS CambriaMath [?] missing glyphs!)
            for c in chars:
                t = c["text"]
                fn = c.get("fontname", "")
                if not t or "\ufffd" in t:
                    broken_glyphs.append((pi, repr(t), fn, round(c["x0"], 1), round(c["top"], 1)))
                elif ord(t[0]) > 0xFFFF:
                    smp_glyphs.append((pi, hex(ord(t[0])), fn, round(c["x0"], 1), round(c["top"], 1)))
                if "cambria" in fn.lower():
                    cambria_chars.append((pi, repr(t), fn))

            body_chars_all = [c for c in chars if c["top"] < h - 65]
            lines_all = _group_chars_into_lines(body_chars_all, y_tol=4.0)
            first_line_txt = "".join(c["text"] for c in lines_all[0]).strip() if lines_all else ""
            last_line_txt = "".join(c["text"] for c in lines_all[-1]).strip() if lines_all else ""

            # 2) Heuristic check for italicized numbers + SI units (GB/T 3102.11 violation, e.g. italic "15 s")
            for ln in lines_all:
                italic_buf = []
                for c in ln:
                    fn = c.get("fontname", "").lower()
                    if "italic" in fn or "oblique" in fn:
                        italic_buf.append(c["text"])
                    else:
                        if italic_buf:
                            seg = "".join(italic_buf).strip()
                            if re.fullmatch(r"\d+(?:\.\d+)?\s*(?:s|ms|us|ns|Hz|kHz|MHz|GHz|B|KB|MB|GB|GiB|MiB|Mbps|Gbps|bps|pt|cm|mm|%)", seg):
                                italic_si_units.append((pi, seg))
                            italic_buf = []
                if italic_buf:
                    seg = "".join(italic_buf).strip()
                    if re.fullmatch(r"\d+(?:\.\d+)?\s*(?:s|ms|us|ns|Hz|kHz|MHz|GHz|B|KB|MB|GB|GiB|MiB|Mbps|Gbps|bps|pt|cm|mm|%)", seg):
                        italic_si_units.append((pi, seg))

            # Track References pages automatically
            if any("".join(c["text"] for c in ln).strip() in ("参考文献", "References", "REFERENCES") for ln in lines_all[:3]):
                in_refs = True
            elif in_refs and any("".join(c["text"] for c in ln).strip() in ("致谢", "致 谢", "附录", "Acknowledgments") for ln in lines_all[:2]):
                in_refs = False
            if in_refs:
                ref_page_indices.append(pi - 1)

            # Compute exact page bottom extent (words, lines, rects, images above footer)
            max_y = 0.0
            if body_chars_all:
                max_y = max(max_y, max(c["bottom"] for c in body_chars_all))
            for ln_obj in page.lines:
                if ln_obj["top"] < h - 65:
                    max_y = max(max_y, ln_obj["bottom"])
            for rc in page.rects:
                if rc["top"] < h - 65:
                    max_y = max(max_y, rc["bottom"])
            for im in page.images:
                if im["top"] < h - 65:
                    max_y = max(max_y, im["bottom"])
            has_top_img = any(im["top"] < 170 for im in page.images)
            has_top_tbl = any(ln_obj["top"] < 170 and (ln_obj["x1"] - ln_obj["x0"]) > 200 for ln_obj in page.lines)
            content_bottom = h - bottom_margin_pt
            page_metrics.append({
                "pi": pi,
                "max_y": max_y,
                "gap": round(content_bottom - max_y, 1),
                "first": first_line_txt[:42],
                "last": last_line_txt[:36],
                "top_img": has_top_img,
                "top_tbl": has_top_tbl,
                "is_backmatter_start": first_line_txt in ("参考文献", "致谢", "致 谢", "附录", "References", "Acknowledgments"),
            })

            tables = page.find_tables()
            nested_bboxes = []
            for tb in tables:
                if len(tb.rows) <= 2 and len(tb.columns) <= 1:
                    continue
                if pi == n_pages:
                    continue
                nested_bboxes.append(tb.bbox)
                c0 = tb.rows[0].cells[0]
                hdr0 = ""
                if c0:
                    hdr0 = "".join(
                        c["text"] for c in chars
                        if c["x0"] >= c0[0] - 1 and c["x1"] <= c0[2] + 1
                        and c["top"] >= c0[1] - 1 and c["bottom"] <= c0[3] + 1
                    ).strip()
                nested_tables_info.append((pi, len(tb.rows), len(tb.columns), hdr0[:20]))

                # Cell-level wrap checks on all data cells (widegap/rgap on last col, unit/num/orphan on all cols)
                for ri, row in enumerate(tb.rows):
                    if ri == 0:
                        continue
                    for ci, bbox in enumerate(row.cells):
                        if bbox is None:
                            continue
                        x0, top, x1, bottom = bbox
                        cchars = [
                            c for c in chars
                            if c["x0"] >= x0 - 1.5 and c["x1"] <= x1 + 1.5
                            and c["top"] >= top - 1.5 and c["bottom"] <= bottom + 1.5
                        ]
                        clines = _group_chars_into_lines(cchars, y_tol=3.5)
                        for cli in range(len(clines) - 1):
                            cln, nxt = clines[cli], clines[cli + 1]
                            t1 = "".join(c["text"] for c in cln).strip()
                            t2 = "".join(c["text"] for c in nxt).strip()
                            if ci == len(row.cells) - 1:
                                rgap = x1 - cln[-1]["x1"]
                                if rgap > 14.0:
                                    tbl_rgaps.append((pi, ri, ci, round(rgap, 1), t1[-14:], t2[:14]))
                            if re.search(r"[\d+\-=]$", t1) and re.match(r"^\d", t2):
                                num_splits.append((f"P{pi}-T", t1[-10:], t2[:10]))
                            if re.search(r"\d$", t1) and UNIT_SPLIT_RE.match(t2):
                                unit_splits.append((f"P{pi}-T-R{ri}C{ci + 1}", t1[-14:], t2[:14]))
                            if (
                                cli + 1 == len(clines) - 1
                                and re.fullmatch(r"[\u4e00-\u9fff][，。；：！？、）\)]*", t2)
                                and not (t1 and t1[-1] in "。！？；")
                            ):
                                tbl_orphans.append((f"P{pi}-T-R{ri}C{ci + 1}", t1[-12:], t2))

            is_toc_page = any(
                re.sub(r"[\s\u3000]+", "", "".join(c["text"] for c in ln).strip()) in ("目录", "CONTENTS", "Contents")
                for ln in lines_all[:2]
            )
            excl_bboxes_page, three_line_tables = _detect_excluded_blocks(page, h) if pi >= 2 else ([], [])
            for tlt in three_line_tables:
                _audit_three_line_table_cells(page, pi, tlt, unit_splits, tbl_orphans)

            if pi >= 2 and not in_refs and not is_toc_page:
                excl_bboxes = list(nested_bboxes) + excl_bboxes_page
                bchars = [
                    c for c in body_chars_all
                    if not any(
                        c["x0"] >= bx0 - 1 and c["x1"] <= bx1 + 1 and c["top"] >= btop - 1 and c["bottom"] <= bbot + 1
                        for (bx0, btop, bx1, bbot) in excl_bboxes
                    )
                ]
                blines = _group_chars_into_lines(bchars, y_tol=4.0)
                right_edges = [max(c["x1"] for c in ln) for ln in blines if len(ln) > 20]
                page_rmargin = max(right_edges) if right_edges else 515.0
                in_body_range = body_start_page <= pi <= max(body_start_page, n_pages - 1)

                # Peek first non-empty line on next page for last-line CJK stretch reporting
                next_page_head = ""
                if pi < n_pages:
                    np_page = pdf.pages[pi]
                    np_chars = [c for c in np_page.chars if c["text"] not in ("\n", "\r") and c["top"] < np_page.height - 65]
                    np_lines = _group_chars_into_lines(np_chars, y_tol=4.0)
                    if np_lines:
                        next_page_head = "".join(c["text"] for c in np_lines[0]).strip()

                for li, ln in enumerate(blines):
                    t1 = "".join(c["text"] for c in ln)
                    t1_s = t1.strip()
                    nxt = blines[li + 1] if li + 1 < len(blines) else None
                    t2 = "".join(c["text"] for c in nxt) if nxt is not None else ""
                    t2_s = t2.strip()

                    is_regular_line = (
                        len(t1_s) > 15
                        and not re.match(r"^(图|表)\d+-\d+", t1_s)
                        and not re.match(r"^\d+(\.\d+)*\s", t1_s)
                        and not re.search(r"\(\d+-\d+\)$", t1_s)
                    )
                    is_same_para_wrap = (
                        nxt is not None
                        and (nxt[0]["top"] - ln[0]["top"]) < max_body_dy
                        and nxt[0]["x0"] < wrap_x0_ceiling
                        and not re.match(r"^\d+(\.\d+)*\s", t2_s)
                    )

                    # Number-unit cross-line split check (applies to abstract + body prose)
                    if is_regular_line and is_same_para_wrap:
                        if re.search(r"\d$", t1_s) and UNIT_SPLIT_RE.match(t2_s):
                            unit_splits.append((f"P{pi}", t1_s[-14:], t2_s[:14]))

                    if not in_body_range:
                        continue

                    # CJK distributed letter-spacing check (including non-final last line of a page)
                    is_nonfinal_prose = is_same_para_wrap or (
                        nxt is None
                        and ln[-1]["x1"] >= page_rmargin - 8.0
                        and not re.search(r"[。！？：；]$", t1_s)
                    )
                    if is_regular_line and is_nonfinal_prose:
                        cjk_gaps = [
                            b["x0"] - a["x1"]
                            for a, b in zip(ln, ln[1:])
                            if "\u4e00" <= a["text"] <= "\u9fff" and "\u4e00" <= b["text"] <= "\u9fff"
                        ]
                        if len(cjk_gaps) >= 4:
                            avg_cjk = sum(cjk_gaps) / len(cjk_gaps)
                            if avg_cjk > max_cjk_stretch:
                                nxt_preview = t2_s[:18] if nxt is not None else next_page_head[:18]
                                cjk_stretch.append((pi, round(avg_cjk, 2), t1_s[:34], nxt_preview))

                    if not (is_regular_line and is_same_para_wrap):
                        continue

                    # Leading-slash wrap check (non-code, non-path-bullet line starting with '/')
                    if (
                        t2_s.startswith("/")
                        and not _is_monospace_font(nxt[0].get("fontname", ""))
                        and not re.match(r"^[•·\-]\s*/", t1_s)
                        and not re.match(r"^/[A-Za-z0-9_.\-\[\]=]+(?:/|\[)", t2_s)
                    ):
                        leading_slash_wraps.append((pi, t1_s[-14:], t2_s[:18]))

                    # Paragraph-end 1-CJK-char + punctuation orphan line check
                    is_para_end_next = False
                    if li + 2 >= len(blines):
                        is_para_end_next = True
                    else:
                        nn = blines[li + 2]
                        nn_s = "".join(c["text"] for c in nn).strip()
                        if (
                            (nn[0]["top"] - nxt[0]["top"]) >= max_body_dy
                            or nn[0]["x0"] >= left_margin_pt + 10.0
                            or re.match(r"^(?:图|表)\d+-\d+|^\d+(?:\.\d+)*\s", nn_s)
                        ):
                            is_para_end_next = True
                    if is_para_end_next and re.fullmatch(r"[\u4e00-\u9fff][，。；：！？、）\)\"”’]+", t2_s):
                        para_orphans.append((f"P{pi}", t1_s[-14:], t2_s))

                    if re.match(r"^[•·\-]\s", t1):
                        continue

                    # Skip if previous line ended with sentence punctuation AND right-edge gap is huge (true paragraph end with unindented next line)
                    rgap = page_rmargin - ln[-1]["x1"]
                    if rgap > 12.0 and not re.search(r"[。！？：；）\)]$", t1_s):
                        body_rgaps.append((pi, round(rgap, 1), t1[-18:], t2[:18]))
                    if t2.startswith(" "):
                        lead_spaces.append((pi, t2[:25]))
                    if re.search(r"[\d+\-=]$", t1) and re.match(r"^\d", t2):
                        # Allow natural hyphenated identifiers like ESI-01 / mac-vrf-10010 when not standalone sign
                        if not re.search(r"[A-Za-z]-$", t1):
                            num_splits.append((f"P{pi}", t1[-10:], t2[:10]))
                    if (re.search(r"[图表]$", t1) and re.match(r"^\d+-\d+", t2)) or (
                        re.search(r"[图表]\d+$", t1) and re.match(r"^-\d+", t2)
                    ):
                        fig_splits.append((pi, t1[-10:], t2[:10]))
                    if (re.search(r"[^A-Za-z0-9_][A-Za-z]$", t1) and re.match(r"^[A-Za-z]", t2)) or (
                        re.search(r"[A-Za-z]$", t1) and re.match(r"^[A-Za-z](?:[^A-Za-z0-9_]|$)", t2)
                    ):
                        single_splits.append((pi, t1[-12:], t2[:12]))
                    for a, b in zip(ln, ln[1:]):
                        g = (a["x1"] - a["x0"]) if a["text"] == " " else (b["x0"] - a["x1"])
                        if g > widegap_threshold:
                            body_widegaps.append((pi, round(g, 1), a["text"], b["text"], t1[:32]))

        print(
            f"  Glyph CMap integrity (all {n_pages} pages): broken/empty={len(broken_glyphs)} | "
            f"smp(>U+FFFF)={len(smp_glyphs)} | cambria_chars={len(cambria_chars)} | italic_si_units={len(italic_si_units)}"
        )
        if broken_glyphs:
            issues.append(f"broken_or_empty_glyphs={len(broken_glyphs)}: {broken_glyphs[:4]}")
            for bg in broken_glyphs[:8]:
                print(f"    [FAIL broken_glyph] P{bg[0]} text={bg[1]} font={bg[2]} pos=({bg[3]},{bg[4]})")
        if smp_glyphs:
            issues.append(f"smp_math_glyphs(>U+FFFF)={len(smp_glyphs)}: {smp_glyphs[:4]}")
            for sg in smp_glyphs[:6]:
                print(f"    [WARN smp_glyph] P{sg[0]} cp={sg[1]} font={sg[2]} pos=({sg[3]},{sg[4]})")
        if italic_si_units:
            issues.append(f"italic_si_units(GB/T 3102.11)={len(italic_si_units)}: {italic_si_units[:4]}")
            for iu in italic_si_units[:6]:
                print(f"    [WARN italic_si_unit] P{iu[0]} {iu[1]!r} (numbers & SI units must be upright)")

        print(f"  Nested tables per page: {nested_tables_info}")
        print(
            f"  body_rgaps(>12pt)={len(body_rgaps)} | tbl_rgaps(>14pt)={len(tbl_rgaps)} | "
            f"widegaps(>{widegap_threshold:.1f}pt)={len(body_widegaps)} | "
            f"cjk_stretch(>{max_cjk_stretch:.1f}pt)={len(cjk_stretch)} | lead_spaces={len(lead_spaces)}"
        )
        print(
            f"  num_splits={len(num_splits)} | unit_splits={len(unit_splits)} | "
            f"fig_splits={len(fig_splits)} | single_letter_splits={len(single_splits)} | "
            f"leading_slash_wraps={len(leading_slash_wraps)} | "
            f"orphans(para={len(para_orphans)}, tbl={len(tbl_orphans)})"
        )

        # Bottom-of-page whitespace audit (exclude intentional breaks before References/Acknowledgments & final page)
        bottom_gap_warns = []
        ref_set_1idx = {p + 1 for p in ref_page_indices}
        gap_thresh = max_bottom_gap if max_bottom_gap is not None else 36.0
        for idx, pm in enumerate(page_metrics):
            pi = pm["pi"]
            if pi < body_start_page or pi == n_pages or pi in ref_set_1idx:
                continue
            nxt_pm = page_metrics[idx + 1] if idx + 1 < len(page_metrics) else None
            if nxt_pm and nxt_pm["is_backmatter_start"]:
                continue
            nxt_tags = []
            if nxt_pm and nxt_pm["top_img"]:
                nxt_tags.append("IMG")
            if nxt_pm and nxt_pm["top_tbl"]:
                nxt_tags.append("TBL")
            tag_str = f" [{'+'.join(nxt_tags)}]" if nxt_tags else ""
            if report_gaps:
                mark = " <<<" if pm["gap"] > gap_thresh else ""
                print(
                    f"    [GAP] P{pi:02d}: max_y={pm['max_y']:5.1f} gap={pm['gap']:5.1f}pt{mark} | "
                    f"end={pm['last']!r} | next={(nxt_pm['first'] if nxt_pm else '')!r}{tag_str}"
                )
            if pm["gap"] > gap_thresh:
                bottom_gap_warns.append((pi, pm["gap"], (nxt_pm["first"] if nxt_pm else "") + tag_str))

        max_body_gap = max(
            (
                pm["gap"]
                for idx, pm in enumerate(page_metrics)
                if body_start_page <= pm["pi"] < n_pages
                and pm["pi"] not in ref_set_1idx
                and not (idx + 1 < len(page_metrics) and page_metrics[idx + 1]["is_backmatter_start"])
            ),
            default=0.0,
        )
        print(f"  Body continuous pages max_bottom_gap={max_body_gap:.1f}pt | pages_over_{gap_thresh:.0f}pt={len(bottom_gap_warns)}")
        if max_bottom_gap is not None and bottom_gap_warns:
            issues.append(f"bottom_gaps(>{gap_thresh:.0f}pt)={len(bottom_gap_warns)}: {bottom_gap_warns[:3]}")
        for item in bottom_gap_warns[:5]:
            print(f"    [{'WARN' if max_bottom_gap is not None else 'INFO'} bottom_gap] P{item[0]} gap={item[1]}pt | next={item[2]!r}")

        if check_refs and ref_page_indices:
            _audit_references_pages(pdf, ref_page_indices, issues)

        if check_links:
            _audit_pdf_links(pdf, ref_page_indices, issues)

        for name, arr in [
            ("body_rgaps", body_rgaps),
            ("tbl_rgaps", tbl_rgaps),
            ("widegaps", body_widegaps),
            ("cjk_stretch", cjk_stretch),
            ("lead_spaces", lead_spaces),
            ("num_splits", num_splits),
            ("unit_splits", unit_splits),
            ("fig_splits", fig_splits),
            ("single_letter_splits", single_splits),
            ("leading_slash_wraps", leading_slash_wraps),
        ]:
            if arr:
                issues.append(f"{name}={len(arr)}: {arr[:3]}")
                for item in arr[:10]:
                    print(f"    [WARN {name}] {item}")

        all_orphans = [("para", o) for o in para_orphans] + [("tbl", o) for o in tbl_orphans]
        if all_orphans:
            if strict_orphans:
                issues.append(f"orphans={len(all_orphans)}: {[o for _, o in all_orphans[:4]]}")
            for kind, o in all_orphans[:12]:
                tag = "WARN orphan" if strict_orphans else "HINT orphan"
                print(f"    [{tag}] ({kind}) {o}")

    return issues


AUDIT_PROFILES = {
    "thesis": {
        "max_bottom_gap": 36.0,
        "max_cjk_stretch": 2.2,
        "strict_omml": True,
        "check_links": True,
        "check_metadata": True,
        "check_figures": True,
        "min_fig_dpi": 220.0,
        "min_fig_width_cm": 13.5,
        "no_check_refs": False,
    },
    "report": {
        "max_bottom_gap": 48.0,
        "max_cjk_stretch": 2.4,
        "strict_omml": True,
        "check_links": True,
        "check_metadata": False,
        "check_figures": True,
        "min_fig_dpi": 180.0,
        "min_fig_width_cm": 12.0,
        "no_check_refs": True,
    },
    "b2b": {
        "max_bottom_gap": 48.0,
        "max_cjk_stretch": 2.4,
        "strict_omml": True,
        "check_links": True,
        "check_metadata": True,
        "check_figures": True,
        "min_fig_dpi": 200.0,
        "min_fig_width_cm": 12.5,
        "no_check_refs": True,
    },
    "c2c": {
        "max_bottom_gap": 54.0,
        "max_cjk_stretch": 2.5,
        "strict_omml": False,
        "check_links": True,
        "check_metadata": False,
        "check_figures": True,
        "min_fig_dpi": 180.0,
        "min_fig_width_cm": 11.5,
        "no_check_refs": True,
    },
}


def main():
    ap = argparse.ArgumentParser(description="Audit CJK technical .docx and exported PDF layout, print-grade figures, OMML glyphs, links, and metadata (v4.0.0).")
    ap.add_argument("--docx", required=True, help="Target .docx path")
    ap.add_argument("--pdf", help="Existing exported PDF path")
    ap.add_argument("--export-pdf", action="store_true", help="Export temporary PDF via Word COM")
    ap.add_argument("--profile", choices=sorted(AUDIT_PROFILES.keys()), default=None, help="Audience audit profile: thesis, report, b2b, c2c")
    ap.add_argument("--min-pages", type=int, default=None)
    ap.add_argument("--max-pages", type=int, default=None)
    ap.add_argument("--check-p2-blank", action="store_true")
    ap.add_argument("--body-start-page", type=int, default=3)
    ap.add_argument("--max-body-dy", type=float, default=None, help="Override consecutive body line dy ceiling in pt (default: auto from docGrid linePitch)")
    ap.add_argument("--widegap-threshold", type=float, default=7.5, help="Flag inter-word gaps wider than N pt in body prose (default: 7.5)")
    ap.add_argument("--max-cjk-stretch", type=float, default=None, help="Fail if non-final body prose line avg adjacent CJK gap exceeds N pt (default: 2.2)")
    ap.add_argument("--max-bottom-gap", type=float, default=None, help="Fail if any continuous body page has bottom gap > N pt (e.g. 36)")
    ap.add_argument("--report-gaps", action="store_true", help="Print per-page bottom gap table for all body pages")
    ap.add_argument("--no-check-refs", action="store_true", help="Skip References page coordinate audit")
    ap.add_argument("--strict-omml", action="store_true", help="Fail if OMML uses WPS-unsafe math-italic without <m:nor/>")
    ap.add_argument("--strict-orphans", action="store_true", help="Fail on 1-CJK-char paragraph-end and table-cell orphan wrap tails (default: [HINT orphan])")
    ap.add_argument("--check-links", action="store_true", help="Audit DOCX hyperlinks/rels, PDF /Annots, private-IP explicit URLs (FAIL), and Edge IANA-TLD auto-link risk (INFO)")
    ap.add_argument("--check-metadata", action="store_true", help="Audit DOCX core/app/custom.xml and PDF metadata for WPS fingerprints")
    ap.add_argument("--check-figures", action="store_true", help="Audit figure DPI, print width, image-paragraph spacing/grid/indent, corner bg, and caption continuity/cross-refs")
    ap.add_argument("--min-fig-dpi", type=float, default=None, help="Fail if embedded body figure effective DPI is below N (default: 200; thesis profile: 220)")
    ap.add_argument("--min-fig-width-cm", type=float, default=None, help="Hint if wide diagram/screenshot is narrower than N cm (default: 12.5; thesis profile: 13.5)")
    ap.add_argument("--forbid-year", type=int, default=None, help="Fail if DOCX/PDF metadata or ZIP timestamps contain this year (e.g. 2026)")
    ap.add_argument("--validator", default=DEFAULT_VALIDATOR, help="Optional path to OOXML validate.py")
    args = ap.parse_args()

    prof = AUDIT_PROFILES.get(args.profile, {}) if args.profile else {}
    max_bottom_gap = args.max_bottom_gap if args.max_bottom_gap is not None else prof.get("max_bottom_gap")
    max_cjk_stretch = args.max_cjk_stretch if args.max_cjk_stretch is not None else prof.get("max_cjk_stretch", 2.2)
    strict_omml = args.strict_omml or prof.get("strict_omml", False)
    check_links = args.check_links or prof.get("check_links", False)
    check_metadata = args.check_metadata or prof.get("check_metadata", False)
    check_figures = args.check_figures or prof.get("check_figures", False)
    min_fig_dpi = args.min_fig_dpi if args.min_fig_dpi is not None else prof.get("min_fig_dpi", 200.0)
    min_fig_width_cm = args.min_fig_width_cm if args.min_fig_width_cm is not None else prof.get("min_fig_width_cm", 12.5)
    no_check_refs = args.no_check_refs or prof.get("no_check_refs", False)

    if args.profile:
        print(f"=== Active Audit Profile: {args.profile} ===")

    has_pdf = bool(args.pdf or args.export_pdf)
    all_issues, meta = audit_docx_xml(
        args.docx,
        validator_path=args.validator,
        check_metadata=check_metadata,
        forbid_year=args.forbid_year,
        strict_omml=strict_omml,
        check_links=check_links,
        check_figures=check_figures,
        min_fig_dpi=min_fig_dpi,
        min_fig_width_cm=min_fig_width_cm,
        has_pdf=has_pdf,
    )

    tmp_pdf = None
    pdf_path = args.pdf
    try:
        if not pdf_path and args.export_pdf:
            fd, tmp_pdf = tempfile.mkstemp(suffix=".pdf")
            os.close(fd)
            export_pdf_via_word(args.docx, tmp_pdf)
            pdf_path = tmp_pdf
        if pdf_path:
            all_issues.extend(
                audit_pdf_layout(
                    pdf_path,
                    min_pages=args.min_pages,
                    max_pages=args.max_pages,
                    check_p2_blank=args.check_p2_blank,
                    body_start_page=args.body_start_page,
                    bottom_margin_pt=meta["bottom_margin_pt"],
                    left_margin_pt=meta["left_margin_pt"],
                    max_body_dy=args.max_body_dy if args.max_body_dy is not None else meta["recommended_max_dy"],
                    widegap_threshold=args.widegap_threshold,
                    max_cjk_stretch=max_cjk_stretch,
                    max_bottom_gap=max_bottom_gap,
                    report_gaps=args.report_gaps,
                    check_refs=not no_check_refs,
                    check_metadata=check_metadata,
                    forbid_year=args.forbid_year,
                    strict_orphans=args.strict_orphans,
                    check_links=check_links,
                )
            )
    finally:
        if tmp_pdf and os.path.exists(tmp_pdf):
            os.remove(tmp_pdf)

    print("\n=== SUMMARY ===")
    if all_issues:
        print(f"FAILED with {len(all_issues)} issue category(ies):")
        for it in all_issues:
            print(f"  - {it}")
        sys.exit(1)
    print("ALL CHECKS PASSED!")


if __name__ == "__main__":
    main()
