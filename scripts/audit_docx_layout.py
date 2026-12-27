# -*- coding: utf-8 -*-
"""通用中文技术类 DOCX + PDF 坐标级排版体检脚本（v2）。

检查维度：
1. DOCX XML 静态体检：
   - ZIP 目录项、红字提示、占位符、隐藏断行字符（ZWSP/ZWNJ/SHY/NBSP）、wordWrap=0 统计、图/表编号提取
   - 文档网格（docGrid linePitch）、characterSpacingControl（compressPunctuation 预警）及表后网格撑大空段检测
2. 联动 docx 技能 validate.py 执行严格 OOXML XSD 校验（若本机已安装）；
3. PDF 坐标级版式体检（通过 Word COM 导出或读取已有 PDF）：
   - 总页数区间检查、第 2 页空白检查（可选）
   - 封面水平下划线右端对齐度 (x1)
   - 嵌套表格跨页截断检测（检测无重复表头的跨页表格）
   - 行尾假空白 (rgap > 12pt) 与行内拉伸巨缝 (> 6.5pt)
   - 数字/正负号/图表号跨行撕裂、单字母孤儿断行检测
   - 正文逐页页底留白扫描（自动识别下一页面起始的 [IMG]/[TBL]/标题诱因，支持 --max-bottom-gap 阈值校验）
   - 参考文献页全量坐标体检（自动检测“参考文献”页，核查左端悬挂对齐 tx0 偏差、非末行右端参差及行内拉伸巨缝）

用法示例：
  python audit_docx_layout.py --docx report.docx --export-pdf
  python audit_docx_layout.py --docx thesis.docx --pdf thesis.pdf --body-start-page 6 --max-bottom-gap 36
"""
import argparse
import os
import re
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
DEFAULT_VALIDATOR = os.path.join(
    os.path.expanduser("~"), ".gemini", "config", "skills", "docx", "scripts", "office", "validate.py"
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
    """Extract bottom margin (pt), docGrid linePitch, characterSpacingControl, and grid-snapped table spacers."""
    bottom_margin_pt = 72.0
    doc_grids = []
    for sp in root.iter(W + "sectPr"):
        pm = sp.find(W + "pgMar")
        if pm is not None and pm.get(W + "bottom"):
            try:
                bottom_margin_pt = int(pm.get(W + "bottom")) / 20.0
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
        # Skip Section 1 (cover page) when document has multiple sections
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

    return {
        "bottom_margin_pt": bottom_margin_pt,
        "doc_grids": sorted(set(doc_grids)),
        "csc_val": csc_val,
        "has_uicompat": has_uicompat,
        "snapped_tbl_spacers": snapped_tbl_spacers,
    }


def audit_docx_xml(docx_path, validator_path=DEFAULT_VALIDATOR):
    print(f"=== [1/3] DOCX XML Audit: {os.path.basename(docx_path)} ===")
    issues = []
    with zipfile.ZipFile(docx_path) as z:
        dir_entries = [i.filename for i in z.infolist() if i.filename.endswith("/")]
        doc_xml = z.read("word/document.xml")
        settings_xml = z.read("word/settings.xml") if "word/settings.xml" in z.namelist() else None
    if dir_entries:
        issues.append(f"ZIP contains {len(dir_entries)} directory entries")

    root = ET.fromstring(doc_xml)
    meta = _extract_docx_layout_meta(root, settings_xml)

    red_runs = []
    for r in root.iter(W + "r"):
        col = r.find(f"{W}rPr/{W}color")
        if col is not None and (col.get(W + "val") or "").upper() in ("FF0000", "C00000", "EE0000", "RED"):
            t = "".join(x.text or "" for x in r.iter(W + "t")).strip()
            if t:
                red_runs.append(t[:35])
    if red_runs:
        issues.append(f"Red text runs found ({len(red_runs)}): {red_runs[:3]}")

    all_paras = ["".join(t.text or "" for t in p.iter(W + "t")) for p in root.iter(W + "p")]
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
        f"  docGrid_linePitch={meta['doc_grids']} | charSpacingCtrl={meta['csc_val']} | "
        f"uiCompat97={meta['has_uicompat']} | snapped_tbl_spacers={meta['snapped_tbl_spacers']}"
    )
    if meta["csc_val"] == "compressPunctuation" and has_urls:
        print("  [HINT] settings.xml uses compressPunctuation with URLs; switch to doNotCompress if hyphenated URLs kick to next line.")
    if meta["snapped_tbl_spacers"] > 0:
        print(f"  [HINT] {meta['snapped_tbl_spacers']} empty paragraph(s) after tables snap to docGrid (~20pt tall); use fix_docx_cjk.py --fix-table-spacers.")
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
        print("=== [2/3] OOXML XSD Validation skipped (validate.py not found) ===")

    return issues, meta


def _group_chars_into_lines(chars, y_tol=4.0):
    lines = []
    for c in sorted(chars, key=lambda x: (round(x["top"], 1), x["x0"])):
        if not lines or abs(c["top"] - lines[-1][0]["top"]) > y_tol:
            lines.append([c])
        else:
            lines[-1].append(c)
    return [sorted(ln, key=lambda x: x["x0"]) for ln in lines]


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
        # Skip the centered heading "参考文献"
        ref_lines = []
        for ln in lines:
            txt = "".join(c["text"] for c in ln).strip()
            if txt in ("参考文献", "References", "REFERENCES"):
                continue
            ref_lines.append((ln, txt))
        if not ref_lines:
            continue

        # Estimate left margin (x0 of [N]) and right margin (max x1 of full lines)
        left_margin = min(ln[0]["x0"] for ln, _ in ref_lines)
        right_edges = [ln[-1]["x1"] for ln, txt in ref_lines if len(txt) > 35]
        rmargin = max(right_edges) if right_edges else 524.0

        # Estimate hanging text start x0 (from wrapped lines that don't start with '[')
        wrapped_x0s = [ln[0]["x0"] for ln, txt in ref_lines if not re.match(r"^\[\d+\]", txt)]
        expected_tx0 = sorted(wrapped_x0s)[len(wrapped_x0s) // 2] if wrapped_x0s else (left_margin + 21.0)

        for idx, (ln, txt) in enumerate(ref_lines):
            total_ref_lines += 1
            starts_entry = bool(re.match(r"^\[\d+\]", txt))
            if starts_entry:
                # Find first char strictly after ']'
                rb_idx = next((k for k, c in enumerate(ln) if c["text"] == "]"), -1)
                after = [c for c in ln[rb_idx + 1:] if c["text"].strip()] if rb_idx >= 0 else []
                tx0 = after[0]["x0"] if after else ln[0]["x0"]
            else:
                tx0 = ln[0]["x0"]
            ref_tx0s.append(round(tx0, 1))

            # Is this a non-final line of a reference entry? (next line does NOT start with '[N]')
            is_nonfinal = (idx + 1 < len(ref_lines)) and (not re.match(r"^\[\d+\]", ref_lines[idx + 1][1]))
            if is_nonfinal:
                rgap = rmargin - ln[-1]["x1"]
                if rgap > 14.0:
                    ref_rgaps.append((pi0 + 1, round(rgap, 1), txt[:36]))
                # Measure max inter-word gap strictly in the body text (x0 >= expected_tx0 - 2)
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


def audit_pdf_layout(
    pdf_path,
    min_pages=None,
    max_pages=None,
    check_p2_blank=False,
    body_start_page=3,
    bottom_margin_pt=72.0,
    max_bottom_gap=None,
    report_gaps=False,
    check_refs=True,
):
    import pdfplumber

    print(f"=== [3/3] PDF Coordinate Layout Audit: {os.path.basename(pdf_path)} ===")
    issues = []
    with pdfplumber.open(pdf_path) as pdf:
        n_pages = len(pdf.pages)
        print(f"  Total pages: {n_pages}")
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

        body_rgaps, body_widegaps, num_splits, single_splits, fig_splits, lead_spaces = [], [], [], [], [], []
        tbl_rgaps, nested_tables_info = [], []
        page_metrics = []
        ref_page_indices = []
        in_refs = False

        for pi, page in enumerate(pdf.pages, 1):
            h = page.height
            chars = [c for c in page.chars if c["text"] not in ("\n", "\r")]
            body_chars_all = [c for c in chars if c["top"] < h - 65]
            lines_all = _group_chars_into_lines(body_chars_all, y_tol=4.0)
            first_line_txt = "".join(c["text"] for c in lines_all[0]).strip() if lines_all else ""
            last_line_txt = "".join(c["text"] for c in lines_all[-1]).strip() if lines_all else ""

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

                # Cell-level wrap checks on wide description column (last col)
                for ri, row in enumerate(tb.rows):
                    for ci, bbox in enumerate(row.cells):
                        if bbox is None or ci != len(row.cells) - 1 or ri == 0:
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
                            t1 = "".join(c["text"] for c in cln)
                            t2 = "".join(c["text"] for c in nxt)
                            rgap = x1 - cln[-1]["x1"]
                            if rgap > 14.0:
                                tbl_rgaps.append((pi, ri, ci, round(rgap, 1), t1[-14:], t2[:14]))
                            if re.search(r"[\d+\-=]$", t1) and re.match(r"^\d", t2):
                                num_splits.append((f"P{pi}-T", t1[-10:], t2[:10]))

            if body_start_page <= pi <= max(body_start_page, n_pages - 1):
                bchars = [
                    c for c in chars
                    if not any(
                        c["x0"] >= bx0 - 1 and c["x1"] <= bx1 + 1 and c["top"] >= btop - 1 and c["bottom"] <= bbot + 1
                        for (bx0, btop, bx1, bbot) in nested_bboxes
                    )
                ]
                blines = _group_chars_into_lines(bchars, y_tol=4.0)
                right_edges = [max(c["x1"] for c in ln) for ln in blines if len(ln) > 20]
                page_rmargin = max(right_edges) if right_edges else 515.0

                for li in range(len(blines) - 1):
                    ln, nxt = blines[li], blines[li + 1]
                    t1 = "".join(c["text"] for c in ln)
                    t2 = "".join(c["text"] for c in nxt)
                    dy = nxt[0]["top"] - ln[0]["top"]
                    if dy < 22.0 and nxt[0]["x0"] < 87.0 and len(t1) > 15 and not re.match(r"^(图|表)\d+-\d+", t1):
                        rgap = page_rmargin - ln[-1]["x1"]
                        if rgap > 12.0:
                            body_rgaps.append((pi, round(rgap, 1), t1[-18:], t2[:18]))
                        if t2.startswith(" "):
                            lead_spaces.append((pi, t2[:25]))
                        if re.search(r"[\d+\-=]$", t1) and re.match(r"^\d", t2):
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
                            if g > 6.5:
                                body_widegaps.append((pi, round(g, 1), a["text"], b["text"], t1[:32]))

        print(f"  Nested tables per page: {nested_tables_info}")
        print(
            f"  body_rgaps(>12pt)={len(body_rgaps)} | tbl_rgaps(>14pt)={len(tbl_rgaps)} | "
            f"widegaps(>6.5pt)={len(body_widegaps)} | lead_spaces={len(lead_spaces)}"
        )
        print(
            f"  num_splits={len(num_splits)} | fig_splits={len(fig_splits)} | single_letter_splits={len(single_splits)}"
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

        for name, arr in [
            ("body_rgaps", body_rgaps),
            ("tbl_rgaps", tbl_rgaps),
            ("widegaps", body_widegaps),
            ("lead_spaces", lead_spaces),
            ("num_splits", num_splits),
            ("fig_splits", fig_splits),
            ("single_letter_splits", single_splits),
        ]:
            if arr:
                issues.append(f"{name}={len(arr)}: {arr[:3]}")
                for item in arr[:5]:
                    print(f"    [WARN {name}] {item}")

    return issues


def main():
    ap = argparse.ArgumentParser(description="Audit CJK technical .docx and exported PDF layout.")
    ap.add_argument("--docx", required=True, help="Target .docx path")
    ap.add_argument("--pdf", help="Existing exported PDF path")
    ap.add_argument("--export-pdf", action="store_true", help="Export temporary PDF via Word COM")
    ap.add_argument("--min-pages", type=int, default=None)
    ap.add_argument("--max-pages", type=int, default=None)
    ap.add_argument("--check-p2-blank", action="store_true")
    ap.add_argument("--body-start-page", type=int, default=3)
    ap.add_argument("--max-bottom-gap", type=float, default=None, help="Fail if any continuous body page has bottom gap > N pt (e.g. 36)")
    ap.add_argument("--report-gaps", action="store_true", help="Print per-page bottom gap table for all body pages")
    ap.add_argument("--no-check-refs", action="store_true", help="Skip References page coordinate audit")
    ap.add_argument("--validator", default=DEFAULT_VALIDATOR, help="Optional path to OOXML validate.py")
    args = ap.parse_args()

    all_issues, meta = audit_docx_xml(args.docx, validator_path=args.validator)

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
                    max_bottom_gap=args.max_bottom_gap,
                    report_gaps=args.report_gaps,
                    check_refs=not args.no_check_refs,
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
