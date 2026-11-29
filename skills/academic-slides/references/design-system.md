# Visual Design System for Academic Slides

A presentation slide is a **visual anchor**, not a printed manuscript. Use these
specifications to keep every slide airy, scannable, and cohesive.

---

## 1. Canvas & Grid (16:9 Widescreen)

- **Slide dimensions:** `13.333 × 7.5 in` (standard 16:9).
- **Outer margins:** `0.70 in` left and right (`content width = 11.93 in`).
- **Vertical bands:**
  - `0.00 – 0.055 in`: Dual-tone thin top progress bar.
  - `0.25 – 1.15 in`: Header zone (uppercase section breadcrumb + 22–23 pt bold
    title + hairline divider).
  - `1.34 – 6.28 in`: Main content canvas (`~4.94 in` usable height).
  - `6.42 – 6.96 in`: Optional single-line bottom takeaway / transition strip.
  - `7.12 – 7.38 in`: Minimal footer (speaker/event on left, `N / Total` on right).

---

## 2. The Restrained 2-Color Institutional Palette

> **Rule:** *"When everything is highlighted, nothing is highlighted."*

Every deck should select **exactly two harmonious brand tones** (ideally aligned
with the host university, department, or conference) plus neutral surfaces:

| Role | Coverage | Usage |
| :--- | :---: | :--- |
| **Pure White (`#FFFFFF`) & Pale Neutral (`#FAFAFC`)** | ~80% | Slide background, neutral cards, figure frames |
| **Primary Ink (`#1F2433` or tinted charcoal) & Slate (`#4B5563`)** | Text | High-contrast titles, keywords, secondary descriptors |
| **Color A — Institutional Primary** (soft tint bg + medium border + dark readable ink) | ~12% | Section breadcrumbs, `"Why ...?"` anchors, primary structure, table headers |
| **Color B — Complementary Accent** (soft tint bg + medium border + dark readable ink) | ~8% | **Reserved strictly for 1–2 focal elements per slide**: the winning benchmark row, the key insight bullet, the bottom take-home bar, or the headline stat |

### Built-in Presets in `scripts/slide_kit.py`
1. `purple_green` — Soft Lavender & Leaf Green (great for medical / life sciences, e.g., CUHK Medicine)
2. `navy_amber` — Deep Academic Navy & Warm Amber (engineering, CS, physics)
3. `crimson_slate` — Institutional Crimson & Cool Teal-Slate (clinical / biomedical)
4. `forest_gold` — Botanical Green & Muted Gold (ecology, earth & environmental sciences)
5. `indigo_coral` — Clean Indigo & Restrained Coral (AI, data science, social sciences)
6. Custom — Pass any two base hex colors + soft tints via `Theme(...)`.

---

## 3. Typography & Text Density

- **Font family:** Clean sans-serif available on the target OS (`Segoe UI` on
  Windows, `Calibri` / `Arial` / `Helvetica Neue` / `Inter` cross-platform). Use
  **one single font family** across the entire deck.
- **Type scale:**
  - Cover title: `32–36 pt` bold
  - Slide title: `21.5–23 pt` bold (aim for 1 crisp line; ≤10 words)
  - Section breadcrumb: `9.5–10.5 pt` bold uppercase
  - Card headers: `14–16 pt` bold
  - Keyword bullets: `12.5–14 pt` (**Bold Keyword** + lighter-gray concise phrase)
  - Stat card big numbers: `24–28 pt` bold
  - Bottom takeaway strip: `12 pt` bold
  - Footer & captions: `9–10 pt` muted
- **Word-budget guardrail:**
  - Target **25–55 body words** on standard content slides (excluding axis labels
    inside embedded figures).
  - Never write multi-sentence paragraphs on a slide. Convert prose into
    `Bold Keyword   concise 4–9 word phrase` pairs.
  - Keep bullet lists to **3–5 items** max.

---

## 4. Layout Archetypes (Rotate to Maintain Energy)

1. **Title Hero:** Soft primary-tinted background, left vertical dual-color
   ribbon, clean title/speaker on left, optional right accent panel with
   portrait & concise credentials badge.
2. **Three-Card Frame + Poll (Slide 2):** 3 equal horizontal cards (`Problem` →
   `Bottleneck` → `Why New Approach Needed`) + compact top/bottom audience poll.
3. **Visual Roadmap / Menu (Slide 3):** 4–5 numbered vertical or horizontal
   course/stage cards with transparent icons and 1-line scope tags.
4. **Why-Anchor + Split Visual (Context Slides):** Full-width `"Why [Topic]?"`
   pill banner at top (`y = 1.34`), followed by two balanced content panels
   (e.g., keyword summary + key paper figure or geographic map).
5. **Analogy + Bullets (Concept Slides):** Left concise keywords (`~44%` width)
   paired with a framed custom analogy cartoon (`~54%` width) and a bottom
   `Core Insight` bar.
6. **Figure + Stat Cards / Mini-Table (Results Slides):** Clean paper/chart
   figure on one side (`55–60%`), paired with 2–3 highlight stat cards or a
   compact 4-row comparison table (only the winning row highlighted in Color B!).
7. **Full-Width Reference Showcase:** When presenting a rich multi-panel table
   or patent/architecture map (e.g., 50-module grid), give the image full width
   (`11.93 in`) with a single punchy summary bar below—never cram tiny text
   beside a dense figure.
8. **Metrics + Network Closing Slide:** Top row of 4 KPI stat cards (papers,
   citations, funding, teaching) + bottom 2×2 collaborator network cards +
   bottom `Network Bridge` line.

---

## 5. Micro-Polish Rules

- **Eliminate orphan single words:** If a 1-line card description wraps a single
  word onto line 2 near the bottom border, tighten the phrasing by 1–2 words so
  sibling cards maintain matching visual height.
- **No accidental borders or heavy drop shadows:** Disable PowerPoint default
  shape shadows (`shp.shadow.inherit = False`), use subtle `0.8–1.3 pt` borders,
  and subtle rounded corners (`adjustment = 0.03`).
- **One takeaway per slide:** The bottom banner should summarize the single
  conceptual insight—or ask the transition question that naturally leads to the
  next slide.
