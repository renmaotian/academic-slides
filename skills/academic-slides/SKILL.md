---
name: academic-slides
description: >-
  End-to-end workflow and Python toolkit for designing concise, minimalist,
  visually verified academic presentation decks (.pptx) with complete timed
  Speaker Notes. Use when creating or revising research seminars, faculty job
  talks, conference talks, thesis defenses, grant pitches, or paper walkthroughs
  from manuscripts, CVs, figures, or outlines.
---

# Academic Presentation Slides

Build audience-first, conference- and faculty-seminar-ready PowerPoint decks
(`.pptx`) that pair **minimalist keyword-driven visuals** with **complete,
untruncated timed Speaker Notes**, **institutional 2-color theming**, custom
**analogy illustrations**, and **mandatory rendered-slide visual QA**.

## Core Philosophy

1. **Keywords on screen, story in speech.** Listeners cannot read dense
   paragraphs and listen at the same time. Put crisp keywords, figures, and one
   bold takeaway on the slide; put full spoken explanations in Speaker Notes.
2. **Restrained 2-color highlighting.** *"When everything is highlighted,
   nothing is highlighted."* Keep ~80% of every slide clean white or pale
   neutral, using one primary institutional tone and one complementary accent on
   at most 1–2 focal elements per slide.
3. **Zero-spoiler narrative flow.** Open with a relatable, shared domain
   problem (plus an optional 10-second audience poll) and introduce data/method
   challenges before revealing your solution or benchmark numbers.
4. **Rationalize every transition.** Order topics by conceptual bridge—not
   chronology—and anchor background slides with explicit `"Why [Topic]?"`
   rationales so non-specialists understand why each section matters.
5. **Preserve prior versions.** When iterating on an existing deck, never
   overwrite the previous file; diff/inspect manual user edits first and save
   incrementally (`_1.pptx`, `_2.pptx`, `_3.pptx`).
6. **Verify visually, never blindly.** Render every generated slide to PNG and
   visually inspect for clipping, overlap, orphan wrapping, or unreadable
   figures before handing the deck to the user.

---

## 6-Phase Workflow

### Phase 1 — Discovery & Source Synthesis
1. Read source materials (manuscripts, patents, CVs, grant plans, prior decks,
   or department/venue notes). Delegate broad multi-paper reading to a research
   subagent if source material is extensive.
2. Confirm key constraints (if not already given):
   - **Talk duration & target slide count** (rule of thumb: `~0.8–1.0` slides/min,
     e.g., 25–30 slides for a 30-min faculty seminar, 12–15 slides for a 15-min
     conference talk).
   - **Audience profile** (e.g., multidisciplinary medical/biology faculty,
     narrow domain specialists, funding panel).
   - **Institutional or venue color theme** (2 harmonious colors, e.g., light
     purple + light green, navy + amber, crimson + slate).
   - **Iterative edit preservation**: If revising an existing `.pptx`, extract
     its text and layout first so every manual edit the user made is preserved.

### Phase 2 — Storyline & Slide Blueprint
Read [references/narrative-playbook.md](./references/narrative-playbook.md) when
structuring the talk. Design a tight outline before writing any slide code:
- **Slide 1 (Title):** Clean institutional framing, talk title, speaker,
  affiliation, optional headshot/credentials card.
- **Slide 2 (Shared Challenge + Quick Poll):** Frame one real, common field
  problem, add a brief audience poll, and state the analytical/technical limit
  that motivates your approach—**do not spoil your results yet**.
- **Slide 3 (Memorable Outline / Roadmap):** Present a clear storyline map. For
  30+ minute talks, consider a light thematic metaphor (such as a *Five-Course
  Menu*: Appetizer, Soup, Main Course, Side Dishes, Dessert—paired with clean
  transparent icons) to give the audience a memorable mental anchor.
- **Foundational Context (`Why ...?`):** Add an explicit `"Why [Topic]?"` banner
  explaining why basic/environmental/background work is essential to the main
  application.
- **Core Technical Pillars:** Dedicate clear mini-arcs per project (`Problem →
  Intuition/Analogy → Proof/Method → Key Benchmark → Impact & Bridge`). State
  conceptual takeaways (e.g., *why* a design choice won), not just raw accuracy
  numbers.
- **Future Directions / Clinical or Applied Translation:** Avoid disclosing final
  performance metrics on the problem-statement slide (use `"What Is Needed"`).
  Include clear explanatory comparisons for non-trivial design choices and core
  validation metrics.
- **Closing Trio (for Faculty Seminars / Job Talks):** Program Synergy →
  Track Record, Funding & Collaborator Network → Concise 3-Point Take-Home & Q&A.

### Phase 3 — Visual Asset Preparation
Read [references/figure-and-cartoon-guide.md](./references/figure-and-cartoon-guide.md)
for detailed recipes. Prepare all visuals before generating the `.pptx`:
- **Extract source figures** from PDFs/DOCX using [scripts/image_prep.py](./scripts/image_prep.py)
  at ≥300 DPI. Clean stray journal headers, figure prefixes (`FIG. 4`), or
  non-target-language artifacts.
- **Generate original analogy cartoons & explanatory diagrams** via image
  generation (flat clean vector style, white background, minimal text labels) to
  explain complex mechanisms intuitively.
- **Process icons to transparent PNGs** using exterior border flood-fill
  (`scripts/image_prep.py transparent-icon`), which removes outer white
  backgrounds while preserving white details *inside* the illustration (plates,
  highlights, badges).
- **Restyle quantitative charts** in `matplotlib` at 300 DPI using the deck's
  exact 2-color palette and `bbox_inches="tight"` so titles/labels never clip.

### Phase 4 — Programmatic Slide Construction (`python-pptx`)
Read [references/design-system.md](./references/design-system.md) for layout
metrics and visual hierarchy rules. Use [scripts/slide_kit.py](./scripts/slide_kit.py)
to build a clean 16:9 (`13.333 × 7.5 in`) deck:
- Consistent top progress bar, uppercase breadcrumb, bold title, divider line,
  minimal footer, and slide counter (`N / Total`).
- Keyword lists (`Bold Keyword` + concise phrase; ≤5 items/slide; avoid full
  multi-clause prose sentences).
- Aspect-ratio-preserving image framing (`add_pic`) so figures never stretch.
- Clean visual rhythm: alternate between 2-column visual+keyword slides,
  comparison cards, stat-card strips, full-width high-detail figures, and
  workflow diagrams.

### Phase 5 — Full Timed Speaker Notes & Presenter Guide
Read [references/speaker-notes-guide.md](./references/speaker-notes-guide.md).
- Embed complete, natural, **untruncated** spoken scripts inside every slide's
  PowerPoint Notes pane, prefixed with cumulative timestamps (`[MM:SS - MM:SS]`).
- Target `~100–160` words per 1-minute slide (`~130–145` words/min speaking pace).
- Run the built-in validator in `slide_kit.py` (`validate_speaker_notes`) to
  assert every slide meets minimum word length and ends cleanly with terminal
  punctuation (`.`, `!`, or `?`).
- Optionally generate a companion `Presenter_Guide.md` summarizing the timing
  table, audience polls, and key transition lines.

### Phase 6 — Render & Visual QA Gate (Mandatory)
Run [scripts/render_and_qa.py](./scripts/render_and_qa.py) to export every slide
to high-resolution PNG and run automated density/notes checks:

```bash
python scripts/render_and_qa.py path/to/deck.pptx --out-dir ./rendered_slides
```

Inspect the rendered PNGs visually and verify:
- [ ] Zero text clipping, box overflow, or figure-text collision.
- [ ] No awkward single-word orphan wraps near card borders.
- [ ] Consistent 2-color palette discipline (no rainbow clutter).
- [ ] All charts, trees, tables, and patent/paper figures are crisp and legible.
- [ ] Every icon blends seamlessly with no white bounding-box artifacts.
- [ ] Every slide has complete, untruncated Speaker Notes and accurate `N / Total` numbering.

Fix any defects in the generator script, re-run, and re-inspect affected slides
until spotless.
