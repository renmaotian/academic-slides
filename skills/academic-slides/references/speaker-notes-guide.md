# Speaker Notes & Pacing Guide

Because slides are intentionally minimalist and keyword-driven, **the Speaker
Notes pane carries the full spoken narrative**. Incomplete or truncated notes
break the workflow—treat Speaker Notes as a first-class deliverable.

---

## 1. Non-Negotiable Quality Standards

1. **Every single slide** (including Title, Outline, and Thank You) MUST contain
   complete, natural, spoken prose in PowerPoint's `notes_slide`.
2. **Never truncate or use shorthand fragments** like `"Explain figure here..."`
   or `"Discuss results."` Write complete, conversational sentences the speaker
   can actually say out loud.
3. **Prefix every slide note with a cumulative time window** (`[MM:SS - MM:SS]`)
   summing cleanly to the exact target talk length (leaving 0–1 min buffer
   before Q&A).
4. **Match natural speaking cadence:**
   - Standard clear academic pace: **130–145 words per minute**.
   - 45-second slide → `~95–115` words.
   - 60-second slide → `~125–150` words.
   - 75-second flagship slide → `~155–185` words.

---

## 2. Anatomy of a High-Impact Slide Script

Structure each content slide's Speaker Notes in 3 seamless beats:
1. **Hook / Continuity (1 sentence):** Connect directly from the previous slide
   or answer the transition question just posed.
2. **Guided Visual Walkthrough (2–4 sentences):** Explicitly direct the
   audience's eyes (*"Look at the left panel..."*, *"Notice the green bar on the
   right..."*), define any metric or jargon in plain language, and deliver the
   analogy or mechanistic insight.
3. **Takeaway / Handoff (1 sentence):** Reinforce the bottom take-home message
   and cue the transition to the next slide.

---

## 3. Automated Verification Gate

Always run `slide_kit.validate_speaker_notes(prs, min_words=70)` before saving
(and `scripts/render_and_qa.py` afterward). The check verifies:
- Zero empty or missing notes slides.
- Every slide meets the minimum word floor (e.g., `≥ 70` words, or `≥ 90` for
  dense 30-min seminars).
- Every note ends with valid terminal punctuation (`.`, `!`, or `?`) to catch
  accidental string truncation.
- Total word count aligns with the target talk duration (`total_words / 135 ≈
  target_minutes`).

---

## 4. Optional Companion `Presenter_Guide.md`

Alongside the `.pptx`, provide a concise 1-page markdown cheat sheet containing:
- Full file manifest (preserving `_1`, `_2`, `_3` version history).
- Timing table grouped by act/course with slide ranges and timestamps.
- Exact cue lines for audience polls, `"Why ...?"` rationalizations, and major
  section transitions.
