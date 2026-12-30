# pptx-compare-skill (`/compare`)

English | [简体中文](./README.md)

[![License: MIT](https://img.shields.io/badge/License-MIT-00999B.svg)](./LICENSE)
[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-3776AB.svg)](https://www.python.org/)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-%2Fcompare-C00000.svg)](./SKILL.md)

A **dual-baseline PowerPoint (`.pptx`) visual + word-level diff engine** built for **verifying AI-edited decks**, packaged as both an **AI Agent Skill (`/compare`)** and a **standalone Python CLI**. It exports a single self-contained offline HTML report with side-by-side slide images, exact numbered red-box overlays, red-delete / green-add character diffs, and 1-click baseline switching.

---

## Why This Exists (The Pain Points It Solves)

Using AI agents (Antigravity, Claude Code, Codex, etc.) to revise PowerPoint decks is fast — until you have to actually **trust and ship** the result:

1. **You don't know what the AI actually touched**: On a 30–50 slide deck, the agent says *"Done, updated those three sections"* — yet you have no quick way to verify whether it quietly altered other slides. Flipping back and forth between two PowerPoint windows takes longer than editing by hand.
2. **Silent wording drift & accidental style drift**: AI loves to "helpfully polish" exact dates, numbers, or phrasing you never asked to change — or silently alter font colors, bold emphasis, and layouts when rebuilding slides. Plain text diffs miss visual/color drift; visual screenshots miss subtle two-word rewrites.
3. **Multi-round revisions need two lenses at once**: By V3 or V4, you need to check **what changed since the previous round** (and whether any slide was accidentally deleted) *and* inspect the **cumulative delta from the initial draft** — without regenerating separate reports.
4. **Sharing diffs with teammates or reviewers is painful**: Sending two `.pptx` files and asking reviewers to spot differences doesn't work, while dumping review comments directly onto slides wrecks the layout.

**`/compare` closes the last mile between AI-edited slides and confident delivery:** run `/compare` right after an edit to get **one self-contained offline HTML file**. Open it in any browser, toggle between **vs Previous Round** and **vs Initial Version** in one click, scan numbered red boxes (`变动1 / 变动2`) synced with word-level red-delete / green-add diffs — plus automatic **Style / Image Only** pixel alerts and **Deleted Slide** cards. Review a 45-slide revision in 2 minutes flat.

---

## Key Features

- **1-Click Dual-Baseline Switching (`vs Previous Round` | `vs Initial Version`)**
  - Provide 3 decks (`--base`, `--prev`, `--new`) to switch seamlessly between the latest incremental diff (default view) and the cumulative diff against the initial version.
  - Provide 2 decks (`--base`, `--new`) and the switcher hides automatically.
  - Switching updates left-pane slide images, red boxes, deleted-slide cards, filter counts, jump rail colors, and character-level diffs instantaneously.
- **1-to-1 Numbered Red-Box Overlays (`变动1`, `变动2`, `新增k`, `删除k`)**
  - Extracts exact coordinates from PPTX XML across **merged-cell-aware tables (`cell.is_spanned`)**, **nested DrawingML groups (`grpSpPr/xfrm`)**, **multi-paragraph text frames (dynamic font-size & line-spacing layout)**, and **embedded OLE objects**.
  - Interactive hover/click highlighting between overlaid boxes and bottom track-changes rows, red-box visibility toggle, and zoom Lightbox with red boxes preserved.
- **Automatic Order-Preserving Cross-Page Alignment**
  - Uses Needleman-Wunsch order-preserving dynamic programming (combining text, title, and thumbnail similarity) to align arbitrary decks with inserted or deleted slides — no manual mapping required.
  - Emits inline **Deleted Slide** cards showing the removed slide on the left so accidental deletions never slip past review.
- **Pixel-Level "Style / Image Only" Detection**
  - Slides with zero text edits but visible color, screenshot, or layout changes are automatically flagged via downsampled RGB pixel diffing (`--pixel-threshold`, default `0.25%`).
- **Compact Single-File HTML + MD5 Render Cache**
  - SHA1-deduplicated Base64 JPEG pool stores identical slides only once across all 3 versions.
  - LibreOffice + PyMuPDF PNG outputs are cached by file MD5 for fast reruns.

---

## Prerequisites

- **Python 3.10+**
- **LibreOffice** (`soffice` / `libreoffice` on `PATH`, or set `LIBREOFFICE_PATH`, or pass `--render-script`)
- Install Python packages:

```bash
pip install -r requirements.txt
```

---

## Install as an AI Agent Skill (`/compare`)

### Antigravity CLI / App

```bash
# Workspace-scoped
git clone https://github.com/vvvvyyy/pptx-compare-skill.git .agents/skills/compare

# Or global across all projects
git clone https://github.com/vvvvyyy/pptx-compare-skill.git ~/.gemini/config/skills/compare
```

Run `/skills reload` in the CLI, then invoke `/compare` directly.

### Claude Code / Codex / Other `SKILL.md`-Compatible Agents

```bash
git clone https://github.com/vvvvyyy/pptx-compare-skill.git .claude/skills/compare
```

---

## Quickstart (5-Second Synthetic Demo)

```bash
# 1. Generate 3 synthetic demo PPTX decks covering text edits, color-only style change, added & deleted slides
python scripts/make_demo_decks.py --outdir demo

# 2. Generate the dual-baseline single-file offline HTML report
python scripts/compare_pptx.py \
  --base demo/roadmap_v1.pptx \
  --prev demo/roadmap_v2.pptx \
  --new  demo/roadmap_v3.pptx \
  --base-label "Initial V1" \
  --prev-label "Prev V2" \
  --new-label  "Latest V3"
```

Open `demo/roadmap_v3_版本对比.html` in any browser.

---

## License

[MIT License](./LICENSE) © 2026 [vvvvyyy](https://github.com/vvvvyyy)
