# Academic Presentation Slides — AI Agent Skill (`academic-slides`)

A reusable, cross-agent **AI Skill** and Python toolkit for building **minimalist, visually verified academic presentation decks (`.pptx`)** with **complete timed Speaker Notes**.

Designed for faculty job talks, research seminars, conference presentations, thesis defenses, grant pitches, and paper walkthroughs across **Google Antigravity**, **Claude Code**, **OpenAI Codex**, **Cursor**, and **Gemini CLI**.

---

## Why This Skill?

Most AI-generated slide decks fail real academic rooms for predictable reasons: walls of prose, garish rainbow colors, spoiled storylines, stretched or noisy paper figures, missing/truncated speaker notes, and clipped text nobody checked.

`academic-slides` encodes six proven design and engineering principles:

1. **Keywords on Screen, Story in Speech** — Concise bold-keyword anchors and crisp visuals on slides; full, conversational, timed scripts (`~135 wpm`) embedded in every slide's PowerPoint Speaker Notes.
2. **Restrained 2-Color Institutional Theming** — *"When everything is highlighted, nothing is highlighted."* ~80% clean white/neutral canvas + 1 primary institutional tone + 1 complementary highlight accent reserved for 1–2 focal elements per slide.
3. **Zero-Spoiler Narrative Arc** — Opens with a shared field problem + quick audience poll and analytical bottlenecks *before* disclosing results; frames future-platform gap slides around `"What Is Needed"` rather than prematurely spoiling metrics.
4. **Rationalized Transitions & Thematic Memorability** — Supports explicit `"Why [Topic]?"` banners, conceptual bridge ordering, and optional light-hearted outline metaphors (e.g., a *Five-Course Tasting Menu* with clean transparent icons).
5. **Publication-Grade Visual Prep** — Lossless `.docx` figure extraction, exterior border flood-fill transparent icon cleanup (preserving white details *inside* illustrations!), panel relabeling, and custom analogy cartoon prompting.
6. **Mandatory Visual & Notes QA Gate** — Programmatically verifies every slide has untruncated Speaker Notes and renders every slide to high-resolution PNG for slide-by-slide visual inspection.

---

## Repository Structure

```text
academic-slides/
├── README.md                                  # Overview & multi-platform installation guide
├── LICENSE                                    # MIT License
├── plugin.json                                # Antigravity plugin manifest
├── requirements.txt                           # Python dependencies
└── skills/
    └── academic-slides/
        ├── SKILL.md                           # Master 6-phase workflow for AI agents
        ├── references/
        │   ├── design-system.md               # 16:9 grid, 2-color palette, typography & layouts
        │   ├── narrative-playbook.md          # Storyline, polls, Why-anchors & closing trio
        │   ├── figure-and-cartoon-guide.md    # Figure extraction, icons, cartoons & charts
        │   └── speaker-notes-guide.md         # Timed scripts, pacing & validation rules
        └── scripts/
            ├── slide_kit.py                   # Reusable python-pptx engine (5 themes + custom)
            ├── image_prep.py                  # Icon transparency, DOCX extraction, crop & relabel
            └── render_and_qa.py               # Automated audit + PNG renderer (Win/macOS/Linux)
```

---

## Installation Guide

### Prerequisites (Python Toolkit)

Install the lightweight Python packages used by the helper scripts:

```bash
pip install python-pptx Pillow numpy matplotlib
```

For automated slide-to-PNG visual QA (`render_and_qa.py`):
- **Windows:** Uses **Microsoft PowerPoint** natively via COM (no extra install needed), or falls back to LibreOffice.
- **macOS / Linux:** Install **LibreOffice** (`soffice`) plus `pdftoppm` (`poppler-utils`) or `pip install pypdfium2`.

---

### Option 1 — Universal One-Line Install (`npx skills`)

Compatible with Antigravity, Claude Code, Codex, Cursor, Gemini CLI, and other [Agent Skills](https://agentskills.io)-compatible tools:

```bash
npx skills add renmaotian/academic-slides
```

---

### Option 2 — Google Antigravity

#### A. Install as a Global Plugin (Recommended — loads automatically everywhere)

```bash
git clone https://github.com/renmaotian/academic-slides.git ~/.gemini/config/plugins/academic-slides
```

*Windows PowerShell:*
```powershell
git clone https://github.com/renmaotian/academic-slides.git "$env:USERPROFILE\.gemini\config\plugins\academic-slides"
```

#### B. Install as a Standalone Skill (Workspace or Global)

- **Single project:** Copy `skills/academic-slides/` into `<your-project>/.agents/skills/academic-slides/`.
- **Global (all projects):** Copy `skills/academic-slides/` into `~/.gemini/config/skills/academic-slides/`.

---

### Option 3 — Claude Code

Copy `skills/academic-slides/` into your global or project Claude skills folder:

```bash
# Global (all projects)
git clone https://github.com/renmaotian/academic-slides.git /tmp/academic-slides
mkdir -p ~/.claude/skills
cp -r /tmp/academic-slides/skills/academic-slides ~/.claude/skills/academic-slides

# Or project-scoped
mkdir -p .claude/skills
cp -r /tmp/academic-slides/skills/academic-slides .claude/skills/academic-slides
```

---

### Option 4 — OpenAI Codex / Cursor / Gemini CLI

Copy `skills/academic-slides/` into your agent's skill discovery folder:

| Agent | Global Path | Project Path |
| :--- | :--- | :--- |
| **OpenAI Codex** | `~/.codex/skills/academic-slides/` | `.agents/skills/academic-slides/` |
| **Cursor** | `~/.cursor/skills/academic-slides/` | `.cursor/skills/academic-slides/` (or `.agents/skills/`) |
| **Gemini CLI** | `~/.gemini/skills/academic-slides/` | `.agents/skills/academic-slides/` |

---

### Option 5 — Manual Download (No `git` Required)

1. Click **Code → Download ZIP** on this GitHub repository and unzip it.
2. Copy the `skills/academic-slides` folder into your agent's skills directory from the table above (or copy the whole unzipped folder into `~/.gemini/config/plugins/academic-slides` for Antigravity).
3. Start a new chat session — the agent will automatically discover `academic-slides`.

---

## Quick Start Usage

Once installed, simply prompt your AI agent naturally:

- *"Use the academic-slides skill to build a 30-minute faculty job-talk seminar (28 slides) from my CV, two manuscripts, and research statement. Use a light purple and light green theme, keep slides concise with keywords, and include complete timed Speaker Notes."*
- *"Revise `seminar_v1.pptx` into `seminar_v2.pptx` without overwriting v1: convert prose paragraphs into concise keywords, add a quick audience poll on Slide 2, and visually inspect every rendered slide."*
- *"Create a 15-minute conference talk (14 slides) from `paper.pdf` using a navy-and-amber palette, custom analogy cartoons, and full Speaker Notes."*

---

## Standalone Python Toolkit Examples

### 1. Build a Deck with `slide_kit.py`

Built-in 2-color institutional themes: `purple_green`, `navy_amber`, `crimson_slate`, `forest_gold`, `indigo_coral` (or pass custom hex colors via `Theme(...)`).

```python
from slide_kit import SlideDeck, THEMES

deck = SlideDeck(
    footer_text="Dr. Jane Doe  ·  Faculty Seminar 2026",
    theme=THEMES["purple_green"],
)

deck.add_title_slide(
    kicker="DEPARTMENT OF MICROBIOLOGY  ·  INVITED SEMINAR",
    title="Genomics and AI for Infectious Disease Diagnostics",
    speaker="Jane Doe, Ph.D.",
    affiliation="Example Institute",
    notes="[0:00 - 0:45] Thank you all for inviting me today... (complete script).",
)

s2 = deck.add_content_slide(
    breadcrumb="01 · Appetizer  |  Background",
    title="Why Environmental Microbes Matter for Clinical Disease",
    notes="[0:45 - 2:00] Why begin a clinical talk with environmental ecology? ...",
)
deck.add_why_anchor(s2, "Why Ecology?", "Environment ⇄ host transitions · Origins of clinical AMR")
deck.add_bottom_line(s2, "Take-Home", "Comparing environmental and host strains reveals pathogenesis.")

stats = deck.save("my_seminar.pptx", validate_notes=True, min_note_words=70)
print(stats)
```

### 2. Clean Icons & Extract Figures with `image_prep.py`

```bash
# Remove outer white background while preserving interior white shapes + tight crop
python skills/academic-slides/scripts/image_prep.py transparent-icon raw_icon.jpg icon_clean.png

# Extract lossless embedded images from a Word manuscript or patent
python skills/academic-slides/scripts/image_prep.py extract-docx manuscript.docx ./extracted_figs

# Crop noisy headers (e.g., 'FIG. 4') from a figure
python skills/academic-slides/scripts/image_prep.py crop fig4.png fig4_clean.png --top 42

# Prepend crisp color-matched panel labels above a multi-panel figure
python skills/academic-slides/scripts/image_prep.py relabel-top tree.png tree_labeled.png \
    --labels "A. 16S rRNA (Unresolved)|B. Core Genes (Resolved)" \
    --positions "38,620" --colors "#742C8A,#1E7A46"
```

### 3. Render & Audit a Deck with `render_and_qa.py`

```bash
# Audit visible word density, check Speaker Notes completeness, and export PNGs
python skills/academic-slides/scripts/render_and_qa.py my_seminar.pptx --out-dir ./rendered_slides

# Audit text & Speaker Notes only (no PowerPoint/LibreOffice required)
python skills/academic-slides/scripts/render_and_qa.py my_seminar.pptx --audit-only
```

---

## License

MIT License — see [LICENSE](./LICENSE).
