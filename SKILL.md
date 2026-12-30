---
name: compare
description: >-
  Generate a single-file offline HTML visual + word-level diff report for PowerPoint (.pptx) versions,
  with 1-click top-bar switching between "vs Previous Round" and "vs Initial Version", red-box numbered
  overlays mapped 1-to-1 to red-delete/green-add diffs, automatic cross-page DP alignment, style/image-only
  pixel diff detection, and deleted-slide cards. Activate when the user invokes /compare or asks to
  visually compare PPTX revisions.
disable-slash-command: false
---

# PPTX Visual & Word-Level Version Compare Skill (`/compare`)

Compare 2 versions (`base` + `new`) or 3 versions (`base` + `prev` + `new`) of a PowerPoint (`.pptx`) deck and export a **single self-contained offline HTML review page**:

- **Dual-Baseline Toggle**: Switch instantly between **vs Previous Round (`对比上一轮`)** (default when 3 versions exist) and **vs Initial Version (`对比初版`)**. Automatically hides the switcher when only 2 versions exist.
- **Exact Red-Box Overlays (`变动1`, `变动2`, `新增k`, `删除k`)**: Overlaid at exact shape, table-cell, DrawingML-group, paragraph, and embedded-OLE coordinates, synchronized on hover & click with the bottom red-delete / green-add character diffs.
- **Automatic Cross-Page Alignment**: Order-preserving dynamic programming aligns arbitrary PPTX pairs with no external mapping required, classifying every slide into **Text Modified**, **Style / Image Only (pixel diff)**, **Added**, **Deleted (inline card)**, or **Unchanged**.
- **Compact Single-File Output**: Hash-deduplicated Base64 JPEG pool stores identical slides only once across all 3 versions; opens offline in any modern browser.

---

## Workflow

### Step 1: Identify Input PPTX Files (`base` / `prev` / `new`)

Resolve input decks in this priority order (never guess unrelated files):

1. **Explicit paths**: Use paths directly provided by the user after `/compare`.
2. **Current session context**: Reuse the version chain just generated or edited in the current conversation.
3. **Directory version chain**: Inspect the target folder and adjacent output folders for `_V1 / _V2 / _V3` or chronological revisions:
   - Earliest / original deck → `--base`
   - Second-latest deck → `--prev` (omit if only 2 versions exist)
   - Latest deck → `--new`
4. **Disambiguation gate**: If multiple unrelated decks exist or baseline roles are ambiguous, briefly confirm the candidate files with the user before running.

### Step 2: Run the Comparison Engine

Run [scripts/compare_pptx.py](./scripts/compare_pptx.py) with Python 3.10+ (`python-pptx`, `Pillow`, `numpy`, `PyMuPDF`, and LibreOffice installed):

```bash
# 3-version comparison (Base + Previous + New)
python scripts/compare_pptx.py \
  --base "<initial.pptx>" \
  --prev "<previous.pptx>" \
  --new "<latest.pptx>" \
  --json-summary "<tmp>/compare_summary.json"

# 2-version comparison (Base + New)
python scripts/compare_pptx.py \
  --base "<initial.pptx>" \
  --new "<latest.pptx>" \
  --json-summary "<tmp>/compare_summary.json"
```

#### Useful Optional Flags

| Flag | Description |
|---|---|
| `--output <path>` | Custom output HTML path. Defaults to `<new_dir>/<new_stem>_版本对比.html` (auto-increments `_2`, `_3` to avoid overwriting existing files) |
| `--base-label` / `--prev-label` / `--new-label` | Custom short version labels shown in headers and slide panes |
| `--plan <page_plan.json>` | Optional round-trip page plan for exact base mapping when slide count matches |
| `--extra-sources-json <path>` | Optional JSON array of supplemental baseline decks for multi-source fused presentations |
| `--pixel-threshold <float>` | Pixel-change threshold for `Style / Image Only` detection (default `0.0025`) |
| `--dpi <int>` | Render DPI (default `115`) |
| `--render-script <path>` | Optional external renderer script accepting `<pptx> --outdir <dir> --dpi <dpi>` (or set env `PPTX_COMPARE_RENDER_SCRIPT`) |
| `--cache-dir <dir>` | MD5-keyed PNG cache directory (defaults to system temp `pptx_compare_png_cache`) |

### Step 3: Verify Before Delivery

1. Confirm exit code `0` and non-empty HTML file at the printed `output` path.
2. Inspect `--json-summary`: verify card counts, modified pages, deleted pages, style-only pages, and zero missing image references.
3. Confirm existing comparison files were not overwritten.

### Step 4: Report Result

- Provide a clickable `file:///` link to the generated HTML report.
- List the exact files compared (`base` / `prev` / `new`) and concise change statistics for each active baseline.
