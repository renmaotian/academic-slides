# Figures, Cartoons & Icon Preparation Guide

Visual quality makes or breaks an academic presentation. Never drop raw,
uncropped screenshots, mismatched rainbow plots, or white-box icons onto tinted
slides.

---

## 1. Extracting & Cleaning Source Figures (Papers, Patents, Grants)

1. **Extract at high resolution (≥300 DPI):**
   - For `.docx` manuscripts or patent specifications, extract embedded media
     directly (`python scripts/image_prep.py extract-docx input.docx out_dir`) to
     preserve lossless original PNGs/JPEGs rather than screenshotting Word.
   - For `.pdf` papers, render pages at 300 DPI (`pypdfium2` or `PyMuPDF`) and
     tight-crop individual panels.
2. **Remove visual noise before embedding:**
   - Crop out redundant patent/journal headers like `"FIG. 4"` or `"Figure 2."`
     when your slide title and bottom label already identify the figure.
   - Crop out stray panel letters (`a`, `b`) if you are only showing a single
     sub-panel out of context.
   - Check for non-target-language text or low-contrast bitmap titles in older
     figures; crop and re-typeset crisp titles in the deck's exact palette
     (`scripts/image_prep.py relabel-top`).
3. **Never stretch images:** Always compute target `(width, height)` preserving
   exact native aspect ratio inside the bounding frame (handled automatically by
   `slide_kit.add_pic`).

---

## 2. Custom Analogy Cartoons & Explanatory Diagrams

When explaining a tricky technical idea (e.g., why plasmids evade k-mer models,
how an internal spike-in quantifies cell load, or why a core marker beats
variable antigen loci), generate a **fresh, clean editorial vector diagram**
rather than reusing crowded paper schematics.

### Prompting Formula for Clean Slide Illustrations
Always specify:
- **Style:** *"Clean modern flat vector scientific editorial illustration,
  crisp dark charcoal outlines, generous white space, pure solid white
  background `#FFFFFF`."*
- **Palette constraint:** Match the deck's 2-color institutional palette (plus
  dark ink and at most one warm warning tint when contrasting failure vs.
  success).
- **Minimal or zero text inside the image:** AI image generators can misspell
  long prose; keep in-image labels to 0–3 short words (or leave clean zones and
  add crisp vector text labels in `python-pptx`).
- **Clear visual contrast:** Split-panel (`Problem / Old Way` on left vs.
  `Solution / New Way` on right) or a single unmistakable real-world analogy
  (e.g., camouflaged delivery van, security-thread banknote scanner, stealth
  pace runner, precision lock-and-key).
- **Verify every generated image visually** via `read_file` before placing it
  into the deck; regenerate immediately if text is garbled or details are
  scientifically inaccurate.

---

## 3. Making Icons Truly Transparent (Without Ruining White Details)

Image generators typically output `.jpg` icons on solid white backgrounds. Naive
global white-to-transparent thresholding (`R,G,B > 240 → alpha = 0`) ruins
internal white features such as plates, bowls, eyeballs, or specular highlights.

**Always use exterior border flood-fill transparency** (`scripts/image_prep.py transparent-icon`):
1. Start a BFS/DFS flood-fill **only from the outer border pixels** whose RGB
   values are near-white (`> 238`).
2. Set `alpha = 0` exclusively for border-connected exterior background pixels,
   leaving interior white objects 100% opaque.
3. Crop tightly to the non-transparent bounding box (`im.getbbox()`) so icons
   align cleanly beside headings or menu cards.

---

## 4. Restyling Quantitative Charts (`matplotlib`)

When re-plotting key benchmark numbers from a manuscript or patent:
- Set `dpi=300`, white background, clean sans-serif font, remove top and right
  spines (`ax.spines["top"].set_visible(False)`).
- Use the deck's **Color A** for baseline/reference bars and **Color B** for
  your method or winning threshold.
- Annotate exact values cleanly beside bars or points so the audience does not
  have to squint at gridlines.
- Always save with `plt.savefig(out, dpi=300, bbox_inches="tight", pad_inches=0.15)`
  so titles and axis labels never clip at the edge.
