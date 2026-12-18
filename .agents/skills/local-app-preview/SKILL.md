---
name: local-app-preview
description: >-
  Launches local desktop applications (Word, Excel, PowerPoint, Preview, Draw.io) on macOS ONLY upon explicit user command ("pop it", "show me", "open on desktop", "open in finder"). Enforces headless-first verification: NEVER launch or activate desktop apps autonomously, proactively, or during automated test/audit loops.
---

# Local Desktop Application Preview & Review Skill (`local-app-preview`)

> **Target Agent Role:** Review Coordinator / Solutions Consultant / Pair Programming Assistant  
> **Mission:** Provide on-demand desktop preview of generated deliverables in native macOS applications (Microsoft Office, Preview, Draw.io) strictly when requested by the user, while enforcing headless-first verification across all automated agent workflows.

---

## 🚨 MANDATORY INVARIANT: HEADLESS-FIRST VERIFICATION

> [!CRITICAL]
> **ZERO DISRUPTIVE WINDOW POPS DURING AUTONOMOUS WORKFLOWS**
> All agent visual verification, spatial clearance audits, and artifact quality checks must be 100% headless (using background CLI tools like `uv run bench diagram v2 audit`, headless SVG/PNG exports, and code inspection).
> 
> Agents must **NEVER** proactively launch desktop applications (`open -a`) or execute window-focusing AppleScript (`osascript -e 'tell application "<App>" to activate'`) during generation, verification, or sprint execution. Disrupting the user's active screen during meetings or deep work is strictly prohibited.

---

## 1. When to Use This Skill (Explicit Triggers ONLY)

Launch desktop applications **ONLY** when the user explicitly issues an intentional desktop review trigger:

1. **Intentional Casual Shorthand:**
   - `"pop it"`
   - `"show me"`
   - `"open on desktop"`
   - `"open in finder"`
2. **Explicit Format/App Requests:**
   - *"open that doc in Word"*
   - *"show me the spreadsheet in Excel"*
   - *"launch the deck in PowerPoint"*
   - *"open the diagram in Draw.io"*

### 🚫 Strictly Prohibited Actions:
- Auto-launching applications upon file creation or milestone completion.
- Proactively invoking `open` or `osascript activate` as part of "checking" visual quality.
- Stealing window focus from user applications during background tool runs.

---

## 2. Command Reference by Deliverable Format

Execute these commands in zsh via `run_command` **only after receiving an explicit user trigger**:

### 📄 Microsoft Word (`.docx`)
```bash
# Open in Microsoft Word (explicit trigger only):
open -a "Microsoft Word" "<path_to_file.docx>"

# Bring window to front only if user explicitly asked to focus/view it:
osascript -e 'tell application "Microsoft Word" to activate'
```

### 📊 Microsoft Excel (`.xlsx`)
```bash
# Open in Microsoft Excel (explicit trigger only):
open -a "Microsoft Excel" "<path_to_file.xlsx>"

# Bring window to front only if user explicitly asked to focus/view it:
osascript -e 'tell application "Microsoft Excel" to activate'
```

### 📽 Microsoft PowerPoint (`.pptx`)
```bash
# Open in Microsoft PowerPoint (explicit trigger only):
open -a "Microsoft PowerPoint" "<path_to_file.pptx>"

# Bring window to front only if user explicitly asked to focus/view it:
osascript -e 'tell application "Microsoft PowerPoint" to activate'
```

#### 🔄 Live PowerPoint Co-Editing & Refresh Protocol
Microsoft PowerPoint for Mac caches open presentations in memory and does **not** auto-reload disk changes. Follow these three rules strictly so user edits are never clobbered:
1. **Plain `"pop it"` / `"show me"` (Zero Dismissal When Unrecompiled):** When **no** disk recompile occurred since the file was opened, run `open -a "Microsoft PowerPoint" "<path_to_file.pptx>"` (and `activate` only if focus was requested) **without** `close p saving no` so unsaved in-memory edits are never wiped.
2. **Standby Freeze & Pre-Close Diff Gate:** When the user is editing in PowerPoint (`"standby"`, `"let me edit"`), freeze all `.pptx` writes and window closures until they confirm `Cmd+S`. Before running `close p saving no` for a recompile or explicit refresh, check disk `mtime` via `stat` (prompting for `Cmd+S` if stale) and complete the YAML round-trip diff (`enterprise-bench-ops` §8) so manual edits and slide-sorter moves are synced back into YAML first.
3. **Verified Window Dismissal (Recompile / Explicit Refresh Only):** When recompiling on disk or when the user explicitly requests closing/refreshing a cached window, dismiss the target presentation *only after* verifying edits are saved and synced to YAML, and confirm via `osascript` that it actually closed before rebuilding/reopening:
```bash
TARGET_NAME="$(basename "<path_to_file.pptx>")"
TARGET_STEM="${TARGET_NAME%.pptx}"
if pgrep -x "Microsoft PowerPoint" >/dev/null 2>&1; then
  osascript -e '
  on run argv
    set targetName to item 1 of argv
    set targetStem to item 2 of argv
    tell application "Microsoft PowerPoint"
      repeat with i from (count of presentations) to 1 by -1
        set p to presentation i
        set pName to name of p
        if pName is targetName or pName is targetStem then
          close p saving no
        end if
      end repeat
      delay 0.3
      set stillOpen to 0
      repeat with i from 1 to (count of presentations)
        set pName to name of presentation i
        if pName is targetName or pName is targetStem then
          set stillOpen to stillOpen + 1
        end if
      end repeat
      return stillOpen
    end tell
  end run' "$TARGET_NAME" "$TARGET_STEM"
else
  echo 0
fi
# Expected output: 0 (confirm cached presentation actually closed before rebuilding/reopening)
```
*(Note: `src.cli.utils.close_target_presentation` executes dismissal automatically in compilation pipelines—never invoke it while in Standby Freeze or before completing the Pre-Close Diff Gate).*

### 📐 Diagrams (`.drawio`, `.svg`, `.png`) & Images
```bash
# Open vector diagrams or images in macOS Preview:
open -a "Preview" "<path_to_file.png>"

# Open diagrams in Draw.io (if installed) or default viewer:
open "<path_to_file.drawio>"

# Reveal in macOS Finder:
open -R "<path_to_file>"
```

---

## 3. Best Practices & Safety Guardrails

1. **Verify File Existence:**
   Always confirm the target file exists before issuing an `open` command.
2. **Path Quoting:**
   Wrap all file paths in double quotes to handle paths with spaces or symbols.
3. **Headless Verification Gate:**
   Prior to offering desktop preview or answering queries about layout correctness, always perform headless verification:
   ```bash
   uv run bench diagram v2 audit <spec.yaml> --strict
   ```
4. **Respect User Focus:**
   Never invoke AppleScript activation in unattended loops or without explicit user direction.

---

## 4. Remote / Headless Linux Fallback

When running inside a remote Linux VM (`uname -s != Darwin`, where `open -a` and `osascript` do not exist):
- **Presentations (`.pptx`):** Render a headless contact sheet via `uv run bench ppt storyboard <deck.pptx> [--slides <slice>]` and inspect the output PNG with `view_file` (or copy to the artifact directory for inline preview).
- **Deliverables (`.docx`, `.xlsx`, `.pdf`, `.png`):** Surface the generated file to the user via `attach_project_resource` (`type="user/file"`) or a feature branch/PR instead of attempting a desktop app launch.

