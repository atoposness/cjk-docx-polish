# -*- coding: utf-8 -*-
"""批量裁除技术配图（Matplotlib / 流程图 / 截图）四周多余纯白留边并保留统一边距。

痛点：Matplotlib 默认 `ylim` 或 `bbox_inches="tight"` 常在图上下残留 100–350 px 纯白边，
插入 Word 后导致“图与图注之间白带过宽”、把下方小标题或表格挤到下一页产生页底大留白。

用法示例：
  python trim_figure_margins.py --input diagrams/ --pad 24
  python trim_figure_margins.py --input fig2_1.png --pad 24 --dry-run
"""
import argparse
from pathlib import Path
from PIL import Image, ImageChops


def trim_image(path: Path, pad_px: int = 24, dry_run: bool = False) -> bool:
    im = Image.open(path)
    dpi = im.info.get("dpi", (300, 300))
    rgb = im.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    bbox = ImageChops.difference(rgb, bg).getbbox()
    if not bbox:
        print(f"  [SKIP] {path.name}: blank image")
        return False
    w0, h0 = rgb.size
    pad_top, pad_bot = bbox[1], h0 - bbox[3]
    pad_left, pad_right = bbox[0], w0 - bbox[2]
    cropped = rgb.crop(bbox)
    w1, h1 = cropped.size
    new_w, new_h = w1 + 2 * pad_px, h1 + 2 * pad_px
    changed = (new_w, new_h) != (w0, h0)
    print(
        f"  {'[DRY]' if dry_run else '[OK] '} {path.name}: {w0}x{h0} -> {new_w}x{new_h} "
        f"(old_pad T={pad_top} B={pad_bot} L={pad_left} R={pad_right})"
    )
    if changed and not dry_run:
        canvas = Image.new("RGB", (new_w, new_h), (255, 255, 255))
        canvas.paste(cropped, (pad_px, pad_px))
        canvas.save(path, dpi=dpi)
    return changed


def main() -> int:
    ap = argparse.ArgumentParser(description="Trim excessive white borders from diagram PNGs to a uniform margin.")
    ap.add_argument("--input", "-i", required=True, help="Single image file or directory of PNGs")
    ap.add_argument("--pad", type=int, default=24, help="Uniform white border padding in pixels (default: 24)")
    ap.add_argument("--dry-run", action="store_true", help="Report padding without overwriting files")
    args = ap.parse_args()

    target = Path(args.input)
    files = sorted(target.glob("*.png")) if target.is_dir() else [target]
    if not files:
        print("No PNG files found:", target)
        return 1
    for p in files:
        if p.exists():
            trim_image(p, pad_px=args.pad, dry_run=args.dry_run)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
