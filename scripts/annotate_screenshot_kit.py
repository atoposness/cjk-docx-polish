#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""印刷级技术截图去 AI 味标注引擎（cjk-docx-polish v4.0.0）。

特性：
- 按 A4 真实物理幅面（默认总宽 15.4 cm，360 DPI）1:1 厘米坐标系绘图，字号即印刷实测磅值（6.0–7.2 pt）；
- 纯白底色（#FFFFFF）无缝融入纸面，零冗余英文眉标、零图内描述性长脚注（图题归位 Word 图注）；
- 内置 6 套独立克制的语义配色（每图独立配色，严禁全稿千篇一律粉彩圆角框）：
  steel_amber / teal_terra / green_crimson / orange_emerald / indigo_crimson / slate_blue；
- 支持两种出版级布局：
  1) right_margin：左截图 + 右侧纯白编辑边栏（顶细线 + 彩色短横强调条 + 正交直角引线 + 方形索引标）
  2) bottom_cards：顶部满宽截图 + 底部锐角左彩条说明卡（适合超宽终端/仪表盘截图）
- 内置 Matplotlib 渲染器 get_window_extent() 逐元素零溢出校验，任何文字越界立即精准报错；
- 既可作为 Python 库 import 调用（完全定制复杂布局），也可通过 JSON 规范一键 CLI 生成。

CLI 用法：
  python annotate_screenshot_kit.py --init-example fig_spec.json
  python annotate_screenshot_kit.py --spec fig_spec.json
"""
import argparse
import json
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.patches as patches
import matplotlib.pyplot as plt
from PIL import Image

plt.rcParams["font.sans-serif"] = [
    "Microsoft YaHei",
    "PingFang SC",
    "Noto Sans CJK SC",
    "SimHei",
    "WenQuanYi Micro Hei",
    "DejaVu Sans",
]
plt.rcParams["axes.unicode_minus"] = False

DPI = 360
CM_PER_IN = 2.54

WHITE = "#FFFFFF"
INK = "#1E293B"
MUTED = "#334155"
SOFT = "#64748B"
RULE = "#CBD5E1"
RULE_DARK = "#94A3B8"

# 6 distinct, restrained domain-specific palettes (light-bg accent, dark-screenshot highlight)
PALETTES: Dict[str, Dict[str, Tuple[str, str]]] = {
    "steel_amber": {
        "primary": ("#1E4E8C", "#60A5FA"),
        "secondary": ("#B45309", "#FBBF24"),
        "neutral": ("#475569", "#94A3B8"),
    },
    "teal_terra": {
        "primary": ("#0F6270", "#2DD4BF"),
        "secondary": ("#B8441F", "#FB923C"),
        "neutral": ("#475569", "#94A3B8"),
    },
    "green_crimson": {
        "primary": ("#156649", "#4ADE80"),
        "secondary": ("#B42318", "#F87171"),
        "neutral": ("#475569", "#94A3B8"),
    },
    "orange_emerald": {
        "primary": ("#C2410C", "#FB923C"),
        "secondary": ("#156649", "#4ADE80"),
        "neutral": ("#475569", "#94A3B8"),
    },
    "indigo_crimson": {
        "primary": ("#3730A3", "#818CF8"),
        "secondary": ("#B42318", "#F87171"),
        "neutral": ("#475569", "#94A3B8"),
    },
    "slate_blue": {
        "primary": ("#274C77", "#60A5FA"),
        "secondary": ("#0F6270", "#2DD4BF"),
        "neutral": ("#475569", "#94A3B8"),
    },
}


def new_canvas(w_cm: float, h_cm: float, dpi: int = DPI):
    """Create a 1:1 physical-centimeter pure-white canvas with inverted Y axis (top=0)."""
    fig = plt.figure(figsize=(w_cm / CM_PER_IN, h_cm / CM_PER_IN), dpi=dpi, facecolor=WHITE)
    ax = fig.add_axes([0.0, 0.0, 1.0, 1.0])
    ax.set_xlim(0.0, w_cm)
    ax.set_ylim(h_cm, 0.0)
    ax.axis("off")
    ax.set_facecolor(WHITE)
    ax._overflow_checks = []
    return fig, ax


def place_screenshot(
    ax,
    img_path: Path,
    x0: float,
    y0: float,
    w_cm: float,
    border_color: str = INK,
    lw: float = 0.75,
):
    """Embed a raster screenshot at (x0, y0) with physical width w_cm and hairline border."""
    im = Image.open(img_path).convert("RGB")
    pw, ph = im.size
    h_cm = w_cm * (ph / pw)
    ax.imshow(
        im,
        extent=[x0, x0 + w_cm, y0 + h_cm, y0],
        aspect="auto",
        interpolation="lanczos",
        zorder=1,
    )
    ax.add_patch(
        patches.Rectangle(
            (x0, y0), w_cm, h_cm, facecolor="none", edgecolor=border_color, linewidth=lw, zorder=10
        )
    )

    def px(u: float, v: float):
        return (x0 + (u / pw) * w_cm, y0 + (v / ph) * h_cm)

    def box(u0: float, v0: float, u1: float, v1: float):
        cx0, cy0 = px(u0, v0)
        cx1, cy1 = px(u1, v1)
        return (cx0, cy0, cx1 - cx0, cy1 - cy0)

    def norm_box(u0: float, v0: float, u1: float, v1: float):
        return (x0 + u0 * w_cm, y0 + v0 * h_cm, (u1 - u0) * w_cm, (v1 - v0) * h_cm)

    return h_cm, px, box, norm_box, (pw, ph)


def draw_frame_mark(
    ax,
    rect_cm: Tuple[float, float, float, float],
    color: str,
    fill_alpha: float = 0.08,
    lw: float = 1.1,
    ls: str = "-",
    zorder: int = 4,
):
    """Draw a crisp sharp-cornered highlight rectangle over a screenshot region."""
    x, y, w, h = rect_cm
    if fill_alpha > 0:
        ax.add_patch(
            patches.Rectangle((x, y), w, h, facecolor=color, edgecolor="none", alpha=fill_alpha, zorder=zorder)
        )
    ax.add_patch(
        patches.Rectangle(
            (x, y), w, h, facecolor="none", edgecolor=color, linewidth=lw, linestyle=ls, zorder=zorder + 1
        )
    )


def draw_index_tag(
    ax,
    cx: float,
    cy: float,
    code: str,
    color: str,
    bg: str = WHITE,
    w: float = 0.36,
    h: float = 0.25,
    fs: float = 5.8,
    zorder: int = 12,
):
    """Draw a compact sharp-cornered alphanumeric index badge (e.g. '01', 'A')."""
    ax.add_patch(
        patches.Rectangle(
            (cx - w / 2.0, cy - h / 2.0), w, h, facecolor=bg, edgecolor=color, linewidth=0.9, zorder=zorder
        )
    )
    ax.text(
        cx,
        cy + 0.005,
        code,
        ha="center",
        va="center",
        fontsize=fs,
        fontweight="bold",
        fontfamily="Consolas",
        color=color,
        zorder=zorder + 1,
    )


def draw_editorial_note(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    code: str,
    title: str,
    body: str,
    accent: str = "#1E4E8C",
    title_fs: float = 6.8,
    body_fs: float = 6.1,
    linespacing: float = 1.22,
    top_rule: bool = True,
    hdr_offset: float = 0.21,
    body_gap: float = 0.19,
    zorder: int = 8,
):
    """Draw a pure-white editorial right-margin callout (top hairline + colored bar, no heavy tinted card)."""
    if top_rule:
        ax.plot([x, x + w], [y, y], color=RULE, linewidth=0.7, zorder=zorder)
    ax.plot([x, x + 0.45], [y, y], color=accent, linewidth=1.5, zorder=zorder + 1)

    hdr_y = y + hdr_offset
    ax.text(
        x,
        hdr_y,
        code,
        ha="left",
        va="center",
        fontsize=title_fs,
        fontweight="bold",
        fontfamily="Consolas",
        color=accent,
        zorder=zorder + 2,
    )
    t_title = ax.text(
        x + 0.40,
        hdr_y,
        title,
        ha="left",
        va="center",
        fontsize=title_fs,
        fontweight="bold",
        color=INK,
        zorder=zorder + 2,
    )
    ax._overflow_checks.append((f"Note {code} title", t_title, x - 0.04, y, x + w, y + h))
    if body:
        t_body = ax.text(
            x,
            hdr_y + body_gap,
            body,
            ha="left",
            va="top",
            fontsize=body_fs,
            color=MUTED,
            linespacing=linespacing,
            zorder=zorder + 2,
        )
        ax._overflow_checks.append((f"Note {code} body", t_body, x - 0.04, y, x + w, y + h))


def draw_sharp_strip(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    code: str,
    text: str,
    accent: str = "#1E4E8C",
    bg: str = WHITE,
    fs: float = 6.0,
    zorder: int = 9,
):
    """Draw a single-line sharp-cornered label strip with a left accent stripe."""
    ax.add_patch(
        patches.Rectangle((x, y), w, h, facecolor=bg, edgecolor=RULE_DARK, linewidth=0.7, zorder=zorder)
    )
    ax.add_patch(
        patches.Rectangle((x, y), 0.08, h, facecolor=accent, edgecolor="none", zorder=zorder + 1)
    )
    cy = y + h / 2.0
    if code:
        ax.text(
            x + 0.14,
            cy + 0.004,
            code,
            ha="left",
            va="center",
            fontsize=fs,
            fontweight="bold",
            fontfamily="Consolas",
            color=accent,
            zorder=zorder + 2,
        )
        tx = x + 0.46
    else:
        tx = x + 0.15
    t = ax.text(tx, cy + 0.004, text, ha="left", va="center", fontsize=fs, fontweight="bold", color=INK, zorder=zorder + 2)
    ax._overflow_checks.append((f"Strip {code or text[:8]}", t, x, y, x + w, y + h))


def draw_sharp_card(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    code: str,
    title: str,
    body: str,
    accent: str = "#1E4E8C",
    bg: str = WHITE,
    title_fs: float = 6.4,
    body_fs: float = 5.8,
    linespacing: float = 1.18,
    hdr_offset: float = 0.21,
    body_gap: float = 0.18,
    zorder: int = 9,
):
    """Draw a white sharp-cornered card with left accent bar (for bottom-row callout grids)."""
    ax.add_patch(
        patches.Rectangle((x, y), w, h, facecolor=bg, edgecolor=RULE_DARK, linewidth=0.75, zorder=zorder)
    )
    ax.add_patch(
        patches.Rectangle((x, y), 0.085, h, facecolor=accent, edgecolor="none", zorder=zorder + 1)
    )
    hdr_y = y + hdr_offset
    ax.text(
        x + 0.15,
        hdr_y,
        code,
        ha="left",
        va="center",
        fontsize=title_fs,
        fontweight="bold",
        fontfamily="Consolas",
        color=accent,
        zorder=zorder + 2,
    )
    t_title = ax.text(
        x + 0.50,
        hdr_y,
        title,
        ha="left",
        va="center",
        fontsize=title_fs,
        fontweight="bold",
        color=INK,
        zorder=zorder + 2,
    )
    ax._overflow_checks.append((f"Card {code} title", t_title, x, y, x + w, y + h))
    if body:
        t_body = ax.text(
            x + 0.15,
            hdr_y + body_gap,
            body,
            ha="left",
            va="top",
            fontsize=body_fs,
            color=MUTED,
            linespacing=linespacing,
            zorder=zorder + 2,
        )
        ax._overflow_checks.append((f"Card {code} body", t_body, x, y, x + w, y + h))


def draw_leader(
    ax,
    x_from: float,
    y_from: float,
    x_to: float,
    y_to: float,
    color: str,
    lw: float = 0.9,
    knee_x: Optional[float] = None,
    knee_y: Optional[float] = None,
    zorder: int = 9,
):
    """Draw a square-origin orthogonal leader line ending in a crisp filled arrowhead."""
    ax.add_patch(
        patches.Rectangle(
            (x_from - 0.035, y_from - 0.035), 0.07, 0.07, facecolor=color, edgecolor="none", zorder=zorder + 2
        )
    )
    if knee_x is not None:
        ax.plot(
            [x_from, knee_x, knee_x],
            [y_from, y_from, y_to],
            color=color,
            lw=lw,
            solid_capstyle="butt",
            solid_joinstyle="miter",
            zorder=zorder + 1,
        )
        ax.annotate(
            "",
            xy=(x_to, y_to),
            xytext=(knee_x, y_to),
            arrowprops=dict(arrowstyle="-|>", color=color, lw=lw, mutation_scale=7.8, shrinkA=0, shrinkB=0),
            zorder=zorder + 1,
        )
    elif knee_y is not None:
        ax.plot(
            [x_from, x_from, x_to],
            [y_from, knee_y, knee_y],
            color=color,
            lw=lw,
            solid_capstyle="butt",
            solid_joinstyle="miter",
            zorder=zorder + 1,
        )
        ax.annotate(
            "",
            xy=(x_to, y_to),
            xytext=(x_to, knee_y),
            arrowprops=dict(arrowstyle="-|>", color=color, lw=lw, mutation_scale=7.8, shrinkA=0, shrinkB=0),
            zorder=zorder + 1,
        )
    else:
        ax.annotate(
            "",
            xy=(x_to, y_to),
            xytext=(x_from, y_from),
            arrowprops=dict(arrowstyle="-|>", color=color, lw=lw, mutation_scale=7.8, shrinkA=0, shrinkB=0),
            zorder=zorder + 1,
        )


def verify_and_save(fig, ax, out_path: Path, dpi: int = DPI, min_pad_cm: float = 0.015):
    """Run renderer-level text bounding-box overflow audit and save 360-DPI pure-white PNG."""
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    inv = ax.transData.inverted()
    issues: List[str] = []
    for label, artist, bx0, by0, bx1, by1 in ax._overflow_checks:
        bb_disp = artist.get_window_extent(renderer=renderer)
        p0 = inv.transform((bb_disp.x0, bb_disp.y0))
        p1 = inv.transform((bb_disp.x1, bb_disp.y1))
        tx0, tx1 = min(p0[0], p1[0]), max(p0[0], p1[0])
        ty0, ty1 = min(p0[1], p1[1]), max(p0[1], p1[1])
        if tx0 < bx0 - min_pad_cm:
            issues.append(f"{label}: left overflow {bx0 - tx0:.3f}cm")
        if tx1 > bx1 + min_pad_cm:
            issues.append(f"{label}: right overflow {tx1 - bx1:.3f}cm")
        if ty0 < by0 - min_pad_cm:
            issues.append(f"{label}: top overflow {by0 - ty0:.3f}cm")
        if ty1 > by1 + min_pad_cm:
            issues.append(f"{label}: bottom overflow {ty1 - by1:.3f}cm")

    if issues:
        plt.close(fig)
        raise RuntimeError(
            f"Text overflow detected in {out_path.name} ({len(issues)} item(s)):\n  - " + "\n  - ".join(issues)
        )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(out_path, dpi=dpi, facecolor=WHITE, edgecolor="none")
    plt.close(fig)
    im = Image.open(out_path)
    print(f"[OK] {out_path} -> {im.size[0]}x{im.size[1]}px @ {dpi} DPI (0 text overflows)")


def _resolve_colors(palette_name: str, role: str, dark_screenshot: bool) -> Tuple[str, str]:
    """Return (editorial_text_accent, screenshot_box_accent) for a given role or explicit hex."""
    if role.startswith("#"):
        return role, role
    pal = PALETTES.get(palette_name, PALETTES["steel_amber"])
    light_c, dark_c = pal.get(role, pal["primary"])
    return light_c, (dark_c if dark_screenshot else light_c)


def render_from_spec(spec: dict, base_dir: Optional[Path] = None):
    """Render an annotated print-ready screenshot directly from a JSON specification dict."""
    base = base_dir or Path.cwd()
    in_path = Path(spec["input"])
    if not in_path.is_absolute():
        in_path = (base / in_path).resolve()
    out_path = Path(spec["output"])
    if not out_path.is_absolute():
        out_path = (base / out_path).resolve()

    layout = spec.get("layout", "right_margin")
    palette = spec.get("palette", "steel_amber")
    dark_bg = bool(spec.get("dark_screenshot", False))
    coord_mode = spec.get("coord_mode", "norm")
    dpi = int(spec.get("dpi", DPI))
    total_w = float(spec.get("width_cm", 15.4))
    pad = float(spec.get("pad_cm", 0.08))
    items = spec.get("annotations", [])

    im_probe = Image.open(in_path)
    pw, ph = im_probe.size
    im_probe.close()

    if layout == "right_margin":
        margin_ratio = float(spec.get("right_margin_ratio", 0.34))
        gap_cm = float(spec.get("gap_cm", 0.48))
        note_w = round((total_w - 2 * pad - gap_cm) * margin_ratio, 3)
        img_w = round(total_w - 2 * pad - gap_cm - note_w, 3)
        img_h = img_w * (ph / pw)
        min_note_h = float(spec.get("min_note_height_cm", 1.15))
        total_h = max(img_h + 2 * pad, len(items) * min_note_h + 2 * pad)
        fig, ax = new_canvas(total_w, total_h, dpi=dpi)
        img_y0 = pad + (total_h - 2 * pad - img_h) / 2.0
        _, _, box_px, box_norm, _ = place_screenshot(ax, in_path, pad, img_y0, img_w)

        note_x = pad + img_w + gap_cm
        slot_h = (total_h - 2 * pad) / max(len(items), 1)
        for idx, it in enumerate(items):
            code = str(it.get("code", f"{idx + 1:02d}"))
            title = it["title"]
            body = it.get("body", "")
            role = it.get("role", "primary")
            text_c, box_c = _resolve_colors(palette, role, dark_bg)
            rect = None
            if "box" in it:
                b = it["box"]
                rect = box_norm(*b) if coord_mode == "norm" else box_px(*b)
                draw_frame_mark(
                    ax,
                    rect,
                    box_c,
                    fill_alpha=float(it.get("fill_alpha", 0.10 if dark_bg else 0.08)),
                    lw=float(it.get("lw", 1.15)),
                    ls=it.get("ls", "-"),
                )
            ny = pad + idx * slot_h
            draw_editorial_note(
                ax,
                note_x,
                ny,
                note_w,
                slot_h - 0.06,
                code,
                title,
                body,
                accent=text_c,
                title_fs=float(it.get("title_fs", 6.8)),
                body_fs=float(it.get("body_fs", 6.0)),
                top_rule=(idx > 0 or bool(spec.get("first_top_rule", True))),
            )
            if rect is not None:
                rx, ry, rw, rh = rect
                tag_x = rx + rw - 0.16 if (rx + rw) > (pad + img_w - 0.35) else rx + rw + 0.14
                tag_y = ry + rh / 2.0
                draw_index_tag(ax, tag_x, tag_y, code, box_c, bg="#0F172A" if dark_bg else WHITE)
                knee = pad + img_w + gap_cm * (0.28 + 0.12 * (idx % 4))
                draw_leader(ax, note_x - 0.06, ny + 0.21, rx + rw, tag_y, text_c, knee_x=knee)
    elif layout == "bottom_cards":
        img_w = total_w - 2 * pad
        img_h = img_w * (ph / pw)
        gap_y = float(spec.get("gap_cm", 0.38))
        card_h = float(spec.get("card_height_cm", 1.38))
        total_h = pad + img_h + gap_y + card_h + pad
        fig, ax = new_canvas(total_w, total_h, dpi=dpi)
        _, _, box_px, box_norm, _ = place_screenshot(ax, in_path, pad, pad, img_w)

        n = max(len(items), 1)
        col_gap = 0.22
        card_w = (img_w - col_gap * (n - 1)) / n
        card_y = pad + img_h + gap_y
        for idx, it in enumerate(items):
            code = str(it.get("code", f"{idx + 1:02d}"))
            title = it["title"]
            body = it.get("body", "")
            role = it.get("role", "primary")
            text_c, box_c = _resolve_colors(palette, role, dark_bg)
            cx = pad + idx * (card_w + col_gap)
            draw_sharp_card(
                ax,
                cx,
                card_y,
                card_w,
                card_h,
                code,
                title,
                body,
                accent=text_c,
                title_fs=float(it.get("title_fs", 6.4)),
                body_fs=float(it.get("body_fs", 5.8)),
            )
            if "box" in it:
                b = it["box"]
                rect = box_norm(*b) if coord_mode == "norm" else box_px(*b)
                draw_frame_mark(
                    ax,
                    rect,
                    box_c,
                    fill_alpha=float(it.get("fill_alpha", 0.10 if dark_bg else 0.08)),
                    lw=float(it.get("lw", 1.15)),
                    ls=it.get("ls", "-"),
                )
                rx, ry, rw, rh = rect
                draw_index_tag(ax, rx + 0.22, ry + 0.16, code, box_c, bg="#0F172A" if dark_bg else WHITE)
                draw_leader(
                    ax,
                    cx + card_w / 2.0,
                    card_y,
                    rx + rw / 2.0,
                    ry + rh,
                    text_c,
                    knee_y=pad + img_h + gap_y * 0.5,
                )
    else:
        raise ValueError(f"Unsupported layout: {layout!r} (expected 'right_margin' or 'bottom_cards')")

    verify_and_save(fig, ax, out_path, dpi=dpi)


def write_example_spec(path: Path):
    example = {
        "input": "raw_screenshot.png",
        "output": "annotated_screenshot.png",
        "layout": "right_margin",
        "palette": "teal_terra",
        "dark_screenshot": False,
        "coord_mode": "norm",
        "width_cm": 15.4,
        "right_margin_ratio": 0.34,
        "annotations": [
            {
                "code": "01",
                "role": "primary",
                "title": "外层 VTEP 隧道头",
                "body": "Src 10.0.1.2 → Dst 10.0.1.3\nDF=1 禁止外层分片",
                "box": [0.02, 0.20, 0.62, 0.25],
            },
            {
                "code": "02",
                "role": "secondary",
                "title": "VXLAN VNI 封装焦点",
                "body": "UDP 4789 携带 L3 VNI 50001\nFlags=0x0800 标志有效",
                "box": [0.02, 0.68, 0.65, 0.85],
            },
        ],
    }
    path.write_text(json.dumps(example, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[OK] Wrote example spec to {path}")


def main():
    ap = argparse.ArgumentParser(
        description="Print-grade pure-white screenshot annotation kit with zero-overflow verification (cjk-docx-polish v4.0.0)."
    )
    ap.add_argument("--spec", type=Path, help="Path to JSON annotation specification")
    ap.add_argument("--init-example", type=Path, help="Write a starter JSON spec template and exit")
    args = ap.parse_args()

    if args.init_example:
        write_example_spec(args.init_example)
        return
    if not args.spec:
        ap.error("Provide --spec <file.json> or --init-example <file.json>.")
    spec = json.loads(args.spec.read_text(encoding="utf-8"))
    render_from_spec(spec, base_dir=args.spec.resolve().parent)


if __name__ == "__main__":
    main()
