"""Image preparation utilities for clean academic slides.

Subcommands:
  transparent-icon  Remove solid outer white background via exterior border BFS
                    flood-fill (preserving interior white shapes!) + tight crop.
  extract-docx      Extract lossless embedded images from a .docx file.
  crop              Crop margins (pixels or fractions 0..1) from an image.
  relabel-top       Add clean header panel labels above a multi-panel figure.

Usage:
  python image_prep.py transparent-icon raw_icon.jpg icon_clean.png
  python image_prep.py extract-docx manuscript.docx ./extracted_figs
  python image_prep.py crop fig4.png fig4_clean.png --top 42
  python image_prep.py relabel-top tree.png tree_labeled.png \
      --labels "A. 16S rRNA|B. Core Genes" --positions "40,620" \
      --colors "#742C8A,#1E7A46" --header-height 54
"""

from __future__ import annotations

import argparse
import os
import zipfile
from pathlib import Path
from typing import Sequence

import numpy as np
from PIL import Image, ImageDraw, ImageFont


def make_transparent_icon(src: Path, dst: Path, threshold: int = 238) -> tuple[int, int]:
    """Flood-fill remove exterior near-white background while keeping interior whites opaque."""
    im = Image.open(src).convert("RGBA")
    arr = np.array(im)
    h, w, _ = arr.shape
    near_white = (arr[:, :, 0] > threshold) & (arr[:, :, 1] > threshold) & (arr[:, :, 2] > threshold)
    visited = np.zeros((h, w), dtype=bool)
    stack: list[tuple[int, int]] = []

    for x in range(w):
        if near_white[0, x]:
            stack.append((0, x))
            visited[0, x] = True
        if near_white[h - 1, x]:
            stack.append((h - 1, x))
            visited[h - 1, x] = True
    for y in range(h):
        if near_white[y, 0] and not visited[y, 0]:
            stack.append((y, 0))
            visited[y, 0] = True
        if near_white[y, w - 1] and not visited[y, w - 1]:
            stack.append((y, w - 1))
            visited[y, w - 1] = True

    while stack:
        cy, cx = stack.pop()
        for ny, nx in ((cy - 1, cx), (cy + 1, cx), (cy, cx - 1), (cy, cx + 1)):
            if 0 <= ny < h and 0 <= nx < w and not visited[ny, nx] and near_white[ny, nx]:
                visited[ny, nx] = True
                stack.append((ny, nx))

    arr[visited, 3] = 0
    out_im = Image.fromarray(arr)
    bbox = out_im.getbbox()
    if bbox:
        out_im = out_im.crop(bbox)
    dst.parent.mkdir(parents=True, exist_ok=True)
    out_im.save(dst)
    return out_im.size


def extract_docx_media(docx_path: Path, out_dir: Path) -> list[Path]:
    """Extract lossless embedded media files from word/media/ inside a .docx archive."""
    out_dir.mkdir(parents=True, exist_ok=True)
    extracted: list[Path] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        media_entries = sorted(
            name for name in zf.namelist()
            if name.startswith("word/media/") and not name.endswith("/")
        )
        for idx, entry in enumerate(media_entries, 1):
            base = os.path.basename(entry)
            target = out_dir / f"img_{idx:03d}_{base}"
            with zf.open(entry) as src_f, open(target, "wb") as dst_f:
                dst_f.write(src_f.read())
            extracted.append(target)
    return extracted


def crop_image(src: Path, dst: Path, top: float, bottom: float, left: float, right: float) -> tuple[int, int]:
    """Crop margins in pixels (>=1) or proportions (<1) from each edge."""
    im = Image.open(src)
    w, h = im.size
    px_top = int(round(h * top)) if 0 < top < 1 else int(top)
    px_bot = int(round(h * bottom)) if 0 < bottom < 1 else int(bottom)
    px_left = int(round(w * left)) if 0 < left < 1 else int(left)
    px_right = int(round(w * right)) if 0 < right < 1 else int(right)
    cropped = im.crop((px_left, px_top, w - px_right, h - px_bot))
    dst.parent.mkdir(parents=True, exist_ok=True)
    cropped.save(dst)
    return cropped.size


def _load_bold_font(size: int):
    for candidate in ("arialbd.ttf", "DejaVuSans-Bold.ttf", "LiberationSans-Bold.ttf"):
        try:
            return ImageFont.truetype(candidate, size)
        except OSError:
            continue
    return ImageFont.load_default()


def _parse_hex_rgba(hex_color: str) -> tuple[int, int, int, int]:
    h = hex_color.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16), 255)


def relabel_top(
    src: Path,
    dst: Path,
    labels: Sequence[str],
    positions: Sequence[int],
    colors: Sequence[str],
    header_height: int = 54,
    font_size: int = 28,
) -> tuple[int, int]:
    """Prepend a crisp white header strip with custom panel titles."""
    im = Image.open(src).convert("RGBA")
    w, h = im.size
    canvas = Image.new("RGBA", (w, h + header_height), (255, 255, 255, 255))
    canvas.paste(im, (0, header_height))
    draw = ImageDraw.Draw(canvas)
    font = _load_bold_font(font_size)
    y_pos = max((header_height - font_size) // 2 - 2, 4)
    for idx, label in enumerate(labels):
        x_pos = positions[idx] if idx < len(positions) else int(w * idx / max(len(labels), 1)) + 24
        col = _parse_hex_rgba(colors[idx] if idx < len(colors) else "#222222")
        draw.text((x_pos, y_pos), label.strip(), fill=col, font=font)
    dst.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(dst)
    return canvas.size


def main() -> None:
    parser = argparse.ArgumentParser(description="Prepare icons and figures for academic slides.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_icon = sub.add_parser("transparent-icon", help="Remove outer white background via border flood-fill.")
    p_icon.add_argument("src", type=Path)
    p_icon.add_argument("dst", type=Path)
    p_icon.add_argument("--threshold", type=int, default=238, help="RGB threshold for white (default: 238)")

    p_docx = sub.add_parser("extract-docx", help="Extract embedded media from a .docx file.")
    p_docx.add_argument("docx_path", type=Path)
    p_docx.add_argument("out_dir", type=Path)

    p_crop = sub.add_parser("crop", help="Crop margins from an image (pixels or 0..1 fraction).")
    p_crop.add_argument("src", type=Path)
    p_crop.add_argument("dst", type=Path)
    p_crop.add_argument("--top", type=float, default=0)
    p_crop.add_argument("--bottom", type=float, default=0)
    p_crop.add_argument("--left", type=float, default=0)
    p_crop.add_argument("--right", type=float, default=0)

    p_rel = sub.add_parser("relabel-top", help="Add clean panel labels above a figure.")
    p_rel.add_argument("src", type=Path)
    p_rel.add_argument("dst", type=Path)
    p_rel.add_argument("--labels", required=True, help="Pipe-separated panel titles, e.g. 'A. Old|B. New'")
    p_rel.add_argument("--positions", default="", help="Comma-separated X pixel offsets")
    p_rel.add_argument("--colors", default="#2A1B3D", help="Comma-separated hex colors")
    p_rel.add_argument("--header-height", type=int, default=54)
    p_rel.add_argument("--font-size", type=int, default=28)

    args = parser.parse_args()
    if args.cmd == "transparent-icon":
        size = make_transparent_icon(args.src, args.dst, threshold=args.threshold)
        print(f"Saved transparent icon {args.dst} ({size[0]}x{size[1]} px)")
    elif args.cmd == "extract-docx":
        files = extract_docx_media(args.docx_path, args.out_dir)
        print(f"Extracted {len(files)} media files to {args.out_dir}")
    elif args.cmd == "crop":
        size = crop_image(args.src, args.dst, args.top, args.bottom, args.left, args.right)
        print(f"Saved cropped image {args.dst} ({size[0]}x{size[1]} px)")
    elif args.cmd == "relabel-top":
        labels = [s for s in args.labels.split("|") if s.strip()]
        positions = [int(p) for p in args.positions.split(",") if p.strip()]
        colors = [c.strip() for c in args.colors.split(",") if c.strip()]
        size = relabel_top(
            args.src, args.dst, labels, positions, colors,
            header_height=args.header_height, font_size=args.font_size,
        )
        print(f"Saved relabeled image {args.dst} ({size[0]}x{size[1]} px)")


if __name__ == "__main__":
    main()
