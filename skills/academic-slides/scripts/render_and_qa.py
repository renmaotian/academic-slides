"""Render .pptx slides to PNG and run automated academic-slide QA checks.

Checks performed:
  1. Per-slide visible word density (warns when a slide exceeds max_slide_words).
  2. Speaker Notes completeness (flags missing, short, or truncated notes).
  3. Estimated total presentation runtime at 135 words/minute.
  4. High-resolution PNG rendering for mandatory visual inspection:
     - Windows: Microsoft PowerPoint COM automation (exact native rendering)
     - Cross-platform fallback: LibreOffice headless PDF -> pypdfium2 / pdftoppm

Usage:
  python render_and_qa.py my_talk.pptx --out-dir ./rendered_slides
  python render_and_qa.py my_talk.pptx --audit-only
"""

from __future__ import annotations

import argparse
import platform
import shutil
import subprocess
import sys
from pathlib import Path

from pptx import Presentation


def _count_words(text: str) -> int:
    return sum(1 for tok in text.split() if any(ch.isalnum() for ch in tok))


def audit_deck(pptx_path: Path, min_note_words: int = 70, max_slide_words: int = 125) -> tuple[bool, list[str]]:
    """Run automated slide density and Speaker Notes completeness audit."""
    prs = Presentation(str(pptx_path))
    warnings: list[str] = []
    errors: list[str] = []
    total_note_words = 0

    print(f"=== Deck Audit: {pptx_path.name} ({len(prs.slides)} slides) ===")
    print(f"{'Slide':>5} | {'Slide Words':>11} | {'Note Words':>10} | {'Status'}")
    print("-" * 59)

    for idx, slide in enumerate(prs.slides, 1):
        body_chunks: list[str] = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    body_chunks.append(txt)
            elif shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        txt = cell.text.strip()
                        if txt:
                            body_chunks.append(txt)
        body_words = _count_words(" ".join(body_chunks))

        note_text = ""
        if slide.has_notes_slide:
            note_text = slide.notes_slide.notes_text_frame.text.strip()
        note_words = _count_words(note_text)
        total_note_words += note_words

        flags: list[str] = []
        if body_words > max_slide_words:
            flags.append(f"DENSE({body_words}w)")
            warnings.append(f"Slide {idx}: {body_words} visible words exceeds target ({max_slide_words})")
        if note_words < min_note_words:
            flags.append(f"SHORT_NOTES({note_words}w)")
            errors.append(f"Slide {idx}: Speaker Notes have only {note_words} words (min {min_note_words})")
        if note_text and note_text[-1] not in ".!?\"'”’":
            flags.append("TRUNCATED_NOTE")
            errors.append(f"Slide {idx}: Speaker Note does not end with terminal punctuation ({note_text[-12:]!r})")

        status = "OK" if not flags else ", ".join(flags)
        print(f"{idx:>5} | {body_words:>11} | {note_words:>10} | {status}")

    est_min = total_note_words / 135.0
    print("-" * 59)
    print(f"Total Speaker Notes: {total_note_words} words (~{est_min:.1f} min at 135 wpm)")

    if warnings:
        print("\nWarnings:")
        for w in warnings:
            print(f"  [WARN] {w}")
    if errors:
        print("\nErrors:")
        for e in errors:
            print(f"  [FAIL] {e}")
        return False, errors

    print("\n[PASS] All Speaker Notes verified complete and untruncated.")
    return True, []


def render_windows_powerpoint(pptx_path: Path, out_dir: Path, width: int = 1600, height: int = 900) -> bool:
    """Export slides natively via Microsoft PowerPoint COM on Windows."""
    ps_script = (
        "$ErrorActionPreference = 'Stop'; "
        "$ppt = New-Object -ComObject PowerPoint.Application; "
        f"$pres = $ppt.Presentations.Open('{str(pptx_path.resolve())}', $true, $false, $false); "
        "try { "
        "for ($i = 1; $i -le $pres.Slides.Count; $i++) { "
        f"$out = Join-Path '{str(out_dir.resolve())}' ('Slide_' + $i.ToString('D2') + '.png'); "
        f"$pres.Slides.Item($i).Export($out, 'PNG', {width}, {height}); "
        "} "
        "} finally { $pres.Close(); $ppt.Quit(); }"
    )
    proc = subprocess.run(["powershell", "-NoProfile", "-Command", ps_script], capture_output=True, text=True)
    return proc.returncode == 0


def render_libreoffice(pptx_path: Path, out_dir: Path, dpi: int = 180) -> bool:
    """Fallback cross-platform renderer using LibreOffice -> PDF -> PNG."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False
    pdf_proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        capture_output=True,
        text=True,
    )
    if pdf_proc.returncode != 0:
        return False
    pdf_path = out_dir / (pptx_path.stem + ".pdf")
    if not pdf_path.exists():
        return False

    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        p = subprocess.run(
            [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(out_dir / "Slide")],
            capture_output=True,
            text=True,
        )
        return p.returncode == 0

    try:
        import pypdfium2 as pdfium  # type: ignore

        doc = pdfium.PdfDocument(str(pdf_path))
        scale = dpi / 72.0
        for idx in range(len(doc)):
            page = doc[idx]
            pil_img = page.render(scale=scale).to_pil()
            pil_img.save(out_dir / f"Slide_{idx + 1:02d}.png")
        return True
    except ImportError:
        return False


def render_slides(pptx_path: Path, out_dir: Path, width: int = 1600, height: int = 900) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    ok = False
    if platform.system() == "Windows":
        ok = render_windows_powerpoint(pptx_path, out_dir, width=width, height=height)
    if not ok:
        ok = render_libreoffice(pptx_path, out_dir)
    if not ok:
        raise RuntimeError(
            "Unable to render slides to PNG. Install Microsoft PowerPoint (Windows) "
            "or LibreOffice + pdftoppm/pypdfium2 (macOS/Linux)."
        )
    return sorted(out_dir.glob("Slide*.png"))


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit and render academic PowerPoint slides for visual QA.")
    parser.add_argument("pptx", type=Path, help="Path to .pptx deck")
    parser.add_argument("--out-dir", type=Path, default=Path("./rendered_slides"), help="Output directory for PNGs")
    parser.add_argument("--min-note-words", type=int, default=70, help="Minimum words per slide Speaker Note")
    parser.add_argument("--max-slide-words", type=int, default=125, help="Warning threshold for total visible words/slide")
    parser.add_argument("--audit-only", action="store_true", help="Skip PNG rendering and only audit text/notes")
    args = parser.parse_args()

    passed, _ = audit_deck(args.pptx, min_note_words=args.min_note_words, max_slide_words=args.max_slide_words)

    if not args.audit_only:
        pngs = render_slides(args.pptx, args.out_dir)
        print(f"Rendered {len(pngs)} slide PNGs to {args.out_dir.resolve()}")

    if not passed:
        sys.exit(1)


if __name__ == "__main__":
    main()
