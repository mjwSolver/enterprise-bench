# Presentation & Diagram Base Floor Specification (`presentation_base_floor.md`)

> **Scope:** Default visual, typographic, and layout invariants for consulting presentations and Diagram Engine V2 specs (offloaded from [`AGENTS.md`](../../AGENTS.md)).  
> **Overrides:** When a YAML spec sets `design_contract: <name>`, rules in [`contracts/<name>.md`](contracts/) extend/override these defaults. For Lecture Bench (`src/ppt_engine/lecture/`), [`src/ppt_engine/lecture/AGENTS.md`](../../src/ppt_engine/lecture/AGENTS.md) supersedes consulting defaults.

---

## 1. Authoring & Routing Gates
- **Pluggable Design Contract Router:** Slide/diagram specs may declare `design_contract: <name>` to load specialized ceiling rules from `docs/specs/contracts/<name>.md` (e.g. `executive_csuite`, `technical_architecture`, `strategic_tradeoff`). When omitted, the Base Floor invariants below govern layout and geometry.
- **Visualization Pattern Router:** For non-rectangular elements (wireline constellations, checkpoint gates, radial dials, chrome viewports), select approved patterns and cognitive trade-offs from [`VISUALIZATION_CATALOG.md`](VISUALIZATION_CATALOG.md).
- **Sketch/Image Confirmation Gate:** When provided an image or sketch, output a structural graph contract (Containers, Nodes + semantic colors, Connectors) *before* writing code or compiling.
- **Single-Slide Ceiling:** Visualization prompts are strictly capped at **exactly 1 slide** (or single standalone diagram). No unsolicited multi-slide pitch decks or flat raster screenshots—compile to native DrawingML vector shapes. Multi-slide deck specifications (`specs/*.yaml`) and explicit user deck requests are fully exempt.

---

## 2. Locked Typographic Ramp & Hard Floors
- **Slide Action Title:** 20–22 pt (hard floor **`>= 18.0 pt`**; never clamped down to 16.5 pt), Bold, `#0F172A` (Slate 900).
- **Slide Subtitle / Context (opt-in):** 11–12 pt, Regular, `#475569` (Slate 600).
- **Card / Container Header:** 13–14 pt, Bold, `#1E293B` (Slate 800).
- **Category Eyebrow / Tracker (opt-in):** 8.5–9.5 pt, Bold Uppercase (`tracking = 0.05em`), `#64748B` (Slate 500).
- **Body Bullet Lead-in:** 10.5–11 pt, Bold `#0F172A`, followed by regular weight body.
- **KPI Hero Number:** 32–36 pt, Bold, semantic color.
- **Footnote / Metadata (opt-in):** 8–8.5 pt, Regular, `#94A3B8` (Slate 400).
- **Global `8.0 pt` Minimum Font Floor:** No rendered text anywhere (captions, footnotes, diagram flow pills, node subtitles, badge labels) may drop below **`8.0 pt`** (`slide_validator.py` and `diagram_v2/auditor.py` fail `< 8.0 pt` as an error).

---

## 3. Core Geometry & Visual Invariants (The Base Floor)
- **Zero-Emoji Invariant:** Unicode emojis (`⚡`, `🖥️`, `⚠️`, etc.) and `icon_emoji` fields are strictly forbidden in slide specs, archetype renderers, and Diagram V2 specs (`LINT009_ZERO_EMOJI`, `PitchDeckBuilder`, and `diagram_v2/auditor.py` halt on any emoji). Use crisp SVG icons, numeric indices, or plain text instead.
- **Opt-In Metadata & Dynamic Header Anchoring:** `tracker`, `subtitle`, `notice`/`source`, `footnote`, `takeaway`, `tag`, `pin_label`/`is_current`, and card `top_stripe` are strictly opt-in. When omitted, archetypes must NOT synthesize fallback filler and must reclaim dead vertical/horizontal space dynamically via `resolve_content_top(header_bottom, ...)`.
- **Single Focal Anchor Invariant:** Every slide must possess exactly ONE visual focal point that draws executive eye-tracking within 2 seconds (1 primary accent container `#F0F9FF` with `#0284C7` border among neutral `#FFFFFF` peers, or 1 enlarged 36 pt callout). Never style all cards with identical visual weight.
- **Decoupled KPI Micro-Formatting:** Metric callouts must strictly separate value from descriptor: Top line eyebrow (9 pt uppercase slate), Middle line naked numeric delta (`+28%`, `$4.2M`) at 32–36 pt Bold, Bottom line timeframe/descriptor (9–10 pt regular muted text) below a 0.75 pt hairline.
- **Asymmetric Layout Routing (Anti-Uniformity):** Never default to homogeneous 3-column vertical cards unless presenting 3 truly parallel peer items. For comparisons, split canvas 40/60 or 35/65; for metrics, use left Hero Anchor column ($w \approx 3.2''$) with right body container ($w \approx 8.4''$); for sequences, use horizontal step ribbons.
- **Full-Width Canvas Header:** Action title and subtitle flow in a **single text box** ($w \ge 11.85''$, `space_before = Pt(10)` on subtitle).
- **Sharp Rectangles:** Sharp rectangles (`MSO_SHAPE.RECTANGLE`) for cards and top accent stripes. Zero top stripes on rounded cards.
- **Zero Drop Shadows:** Strip OpenXML drop shadows (`<a:outerShdw>`, `<a:effectLst/>`).
- **Zero Floating Card Badges (No Badge Crutches):** Never render floating corner/caption status pills (e.g. `PRIMARY`, `SECONDARY`, `PILLAR 01`) on cards, KPI blocks, or containers. Convey priority or state via card titles, left/top accent colors, or structured table `STATUS` columns.
- **Flat Open Canvas (Zero Nested Callout Boxes):** Never nest bordered callout boxes or inner vertical stripes inside card containers (`met_card` inside `card`). Hero stats ($32\text{--}36\text{ pt}$) float directly on the open canvas above a 0.75 pt hairline divider.
- **Contiguous Data Tables (`row_gap = 0.0`):** Table rows must sit completely flush. Zero gaps between alternating zebra fills; hairline dividers serve as the sole row boundary to eliminate double-line seam artifacts.
- **Calibrated 3-Tier Severity (Zero "Red Wave"):** Avoid uniform red panic states and flat monotone tables. Scale severity: Neutral Slate for unmapped keys/metadata $\to$ Amber for operational warnings $\to$ Crimson Red strictly for fatal technical blockers.
- **Max 2 Punchy Bullets (Anti-Academic Invariant):** Eliminate dense "research paper" text columns. Limit cards to 2 bullets maximum, each starting with bold lead phrases and $\ge 10.5\text{ pt}$ typography with generous vertical breathing room.
- **Pristine Color Hygiene:** Clean ice-blue (`#F0F9FF`/`#E0F2FE`) and crisp white surfaces; strictly eliminate muddy mint-green/yellowish tinges (`#F0FDF4`).
- **Centered-Block Alignment:** Container bullet lists are centered as a block (`block_cx == container.cx`) with left-aligned internal text lines.
- **Semantic Colors:** Red (`#DC2626` bottleneck/defect), Amber (`#D97706` boundary/wait), Blue (`#0284C7` active flow), Green (`#16A34A` target state).

---

## 4. Copy, Tone & Anti-Echo Invariants
- **Zero Echo Chambers (The Anti-Paraphrase Invariant):** Takeaway bars must NEVER repeat or paraphrase the action headline or subtitle. The headline asserts the *Finding*; the takeaway bar strictly delivers the *Decision Lever / Capital Equation / So-What*. If no distinct forward-looking decision exists, omit the takeaway bar entirely.
- **Zero Meta-Labeling:** Never use structural framework labels as slide copy (`DIMENSION 01`, `PHASE A`, `(Complication)`, `(Finding)`). Titles and row headers must state the active technical fact or operational reality directly.
- **Zero Card Subtitle Echoes:** Never add a card subtitle that merely previews or summarizes the bullet points sitting directly underneath it.
- **Direct Engineering Tone Default (Anti-Consultant/Junior-Engineer Tone):** Default slide copy, headlines, and narrative summaries to direct, cause-and-effect engineering language understandable to junior engineers. Strictly avoid high-flown management-consulting buzzwords and academic abstractions unless the spec explicitly sets `design_contract: executive_csuite` or the user explicitly commands executive framing. Explain the practical "why" directly.
- **Plain-English Narrative Slides (Zero Pseudo-Jargon Default):** On narrative, onboarding, and main-story slides, replace ML/SQL shorthand and pseudo-jargon (`CV`, `Future Holdout`, `GroupKFold`, `mean |SHAP|`, `from X`, `isolated ablation`, `NaN`, `SHA2 keys`, `fan out 760x`) with plain-English equivalents (*score on past data*, *score on newer patients*, *unseen-clinic test*, *top decision factor*, *from model inputs*, *separate side-test*, *blank/missing*, *anonymized IDs*, *multiply rows 760x*). Keep exact technical terms (`GroupKFold`, `TreeSHAP`, `ROC-AUC`, `SHA2`, raw schema/column names) only in dedicated Technical Appendix or architecture-spec slides.
- **Zero Unsolicited Sub-Captions:** Never invent boilerplate captions/subtitles (e.g. "Architecture Working Group"). If not provided by user, leave empty.
