# Live PowerPoint Co-Editing & Round-Trip Sync Protocol

> Back to [`SKILL.md`](../SKILL.md). Load this reference whenever a user manually edits a compiled `.pptx` in Microsoft PowerPoint during live rehearsal.

Never overwrite a manually edited `.pptx` from YAML until manual edits and slide order are reconciled back into the declarative YAML spec:

1. **Standby Freeze & Pre-Close Diff Gate:**
   - When the user enters manual edit mode (`"standby"`, `"let me edit"`), immediately freeze all writes to the target `.pptx` and all PowerPoint window closures — stage requested edits strictly in YAML until the user confirms `Cmd+S`.
   - Before running `close p saving no` (see `local-app-preview`), `uv run bench ppt build-deck`, or `uv run bench diagram v2 compile --target <target.pptx>` on any previously opened `.pptx`:
     1. Verify disk `mtime` via `stat -f "%Sm %N" "<target.pptx>"` to confirm the latest save hit disk (prompt for `Cmd+S` if stale).
     2. Compile the current YAML to a scratch baseline (`scratch/baseline.pptx`).
     3. Diff and reconcile all manual edits into YAML first.
2. **Slide-Order / Slide-Sorter Diff First:**
   - Always diff the **ordered list of slide headers (tracker + title)** (`[(i + 1, lead_text) for i, s in enumerate(prs.slides)]`) before comparing shapes by index. Users frequently drag-and-drop main or Appendix slides in PowerPoint's slide sorter; per-index shape diffs miss reordering or misreport shifted slides unless slide order is reconciled into YAML first.
3. **Whitespace-Preserving `repr()` Text Diffs (Including Tables & Groups):**
   - Never normalize whitespace with `' '.join(text.split())` when diffing a saved `.pptx` against a YAML baseline — collapsing whitespace silently hides intentional user edits such as line breaks (`\n`, `\x0b` soft returns) and blank spacer lines. Always traverse text frames, table cells, and grouped shapes recursively, and compare `repr(text)`.

```bash
# Zero-footprint round-trip diff (mtime + slide order + repr() whitespace-preserving text diff)
stat -f "%Sm %N" "<target.pptx>"
mkdir -p scratch && uv run bench ppt build-deck <spec.yaml> --output scratch/baseline.pptx
uv run python - <<'EOF'
import itertools
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

def collect_texts(shapes):
    out = []
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            out.extend(collect_texts(sh.shapes))
        elif sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        out.append(cell.text)
        elif sh.has_text_frame and sh.text_frame.text.strip():
            out.append(sh.text_frame.text)
    return out

def slide_index(path: str):
    prs = Presentation(path)
    seq = []
    for i, s in enumerate(prs.slides, 1):
        texts = collect_texts(s.shapes)
        lns = [ln.strip() for ln in texts[0].splitlines() if ln.strip()] if texts else []
        lead = " | ".join(lns[:2])[:90] if lns else "<blank>"
        seq.append((i, lead, texts))
    return seq

base = slide_index("scratch/baseline.pptx")
saved = slide_index("<target.pptx>")

# 1. Slide-order / slide-sorter check (halt before per-index text diff if order or count changed)
base_ord = [(i, l) for i, l, _ in base]
saved_ord = [(i, l) for i, l, _ in saved]
if base_ord != saved_ord:
    print("SLIDE ORDER / COUNT DIFF — reconcile slide order in YAML before shape diffing:")
    print("  YAML :", base_ord)
    print("  SAVED:", saved_ord)
    raise SystemExit(1)

# 2. Whitespace-preserving raw repr() text diff (tables, groups, and text boxes)
for (i, _, tb), (_, ls, ts) in zip(base, saved):
    if tb != ts:
        print(f"--- Slide {i}: {ls} ---")
        for b, s in itertools.zip_longest(tb, ts, fillvalue="<MISSING>"):
            if b != s:
                print("  YAML :", repr(b))
                print("  SAVED:", repr(s))
EOF
```
