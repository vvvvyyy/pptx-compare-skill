# -*- coding: utf-8 -*-
"""Generate 3 synthetic sample PPTX files (v1 / v2 / v3) to demo & test compare_pptx.py.

Demonstrates every comparison category cleanly:
- Slide 1: Unchanged cover across V1 -> V2 -> V3
- Slide 2: Text & table edits across V1 -> V2 -> V3 (tests cell-level red boxes)
- Slide 3: Color/style-only change in V2 -> V3 (zero text change -> tests pixel '仅样式/图片变化')
- Slide 4 (V1/V2 only): Deleted in V3 (tests inline '已删除页' card)
- Slide 4 (V3 only): Newly added in V3 (tests '纯新增页' card)
"""

from __future__ import annotations

import argparse
import pathlib
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


def add_title_and_body(prs: Presentation, title: str, lines: list[str], title_rgb: tuple[int, int, int] = (0, 153, 155), bg_rgb: tuple[int, int, int] | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if bg_rgb is not None:
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(*bg_rgb)
    tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.45), Inches(12.0), Inches(0.9))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.size = Pt(28)
    r.font.bold = True
    r.font.color.rgb = RGBColor(*title_rgb)

    body = slide.shapes.add_textbox(Inches(0.6), Inches(1.55), Inches(12.0), Inches(5.0))
    tf = body.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = para.add_run()
        run.text = line
        run.font.size = Pt(18)
        run.font.color.rgb = RGBColor(30, 36, 41)
    return slide


def add_table_slide(prs: Presentation, title: str, rows: list[list[str]]):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.45), Inches(12.0), Inches(0.8))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = title
    r.font.size = Pt(26)
    r.font.bold = True
    r.font.color.rgb = RGBColor(0, 153, 155)

    tbl_shape = slide.shapes.add_table(len(rows), len(rows[0]), Inches(0.6), Inches(1.5), Inches(12.0), Inches(3.8))
    tbl = tbl_shape.table
    for r_i, row in enumerate(rows):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.text = val
            for para in cell.text_frame.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(15)
                    if r_i == 0:
                        run.font.bold = True
    return slide


def new_widescreen_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def build_demos(outdir: pathlib.Path):
    outdir.mkdir(parents=True, exist_ok=True)

    # V1 (Initial)
    p1 = new_widescreen_prs()
    add_title_and_body(p1, "Product Q3 Roadmap", ["Quarterly planning overview", "Team: Core Platform", "Status: Draft"])
    add_table_slide(p1, "Key Milestones", [
        ["Phase", "Target Date", "Owner", "Deliverable"],
        ["Alpha", "July 15", "Core Team", "Prototype API ready"],
        ["Beta", "August 10", "QA & Core", "External beta launch"],
        ["GA", "September 20", "Release Eng", "General availability"],
    ])
    add_title_and_body(p1, "Architecture Principles", [
        "1. Zero external runtime dependencies for generated reports.",
        "2. Deterministic parsing across Windows, macOS, and Linux.",
        "3. Fast incremental updates via content-hash caching.",
    ], title_rgb=(0, 153, 155), bg_rgb=(255, 255, 255))
    add_title_and_body(p1, "Deprecated Legacy Notes", [
        "Legacy export format will be retired before Q4.",
        "This slide is intentionally removed in V3 to demonstrate deleted-slide detection.",
    ])
    p1.save(str(outdir / "roadmap_v1.pptx"))

    # V2 (Previous round: table text refined)
    p2 = new_widescreen_prs()
    add_title_and_body(p2, "Product Q3 Roadmap", ["Quarterly planning overview", "Team: Core Platform", "Status: Draft"])
    add_table_slide(p2, "Key Milestones", [
        ["Phase", "Target Date", "Owner", "Deliverable"],
        ["Alpha", "July 18", "Core Team", "Prototype API + benchmark ready"],
        ["Beta", "August 15", "QA & Core", "External beta launch with telemetry"],
        ["GA", "September 20", "Release Eng", "General availability"],
    ])
    add_title_and_body(p2, "Architecture Principles", [
        "1. Zero external runtime dependencies for generated reports.",
        "2. Deterministic parsing across Windows, macOS, and Linux.",
        "3. Fast incremental updates via content-hash caching.",
    ], title_rgb=(0, 153, 155), bg_rgb=(255, 255, 255))
    add_title_and_body(p2, "Deprecated Legacy Notes", [
        "Legacy export format will be retired before Q4.",
        "This slide is intentionally removed in V3 to demonstrate deleted-slide detection.",
    ])
    p2.save(str(outdir / "roadmap_v2.pptx"))

    # V3 (Latest: table GA updated, slide 3 style/background changed with 0 text change, slide 4 deleted, new slide added)
    p3 = new_widescreen_prs()
    add_title_and_body(p3, "Product Q3 Roadmap", ["Quarterly planning overview", "Team: Core Platform", "Status: Draft"])
    add_table_slide(p3, "Key Milestones", [
        ["Phase", "Target Date", "Owner", "Deliverable"],
        ["Alpha", "July 18", "Core Team", "Prototype API + benchmark ready"],
        ["Beta", "August 15", "QA & Core", "External beta launch with telemetry"],
        ["GA", "September 25", "Release Eng", "General availability + migration guide"],
    ])
    add_title_and_body(p3, "Architecture Principles", [
        "1. Zero external runtime dependencies for generated reports.",
        "2. Deterministic parsing across Windows, macOS, and Linux.",
        "3. Fast incremental updates via content-hash caching.",
    ], title_rgb=(192, 0, 0), bg_rgb=(235, 245, 250))
    add_title_and_body(p3, "Rollout & Verification Plan", [
        "Newly added slide in V3 covering automated verification.",
        "• Synthetic end-to-end checks on every pull request.",
        "• Offline browser spot check for red-box alignment.",
    ])
    p3.save(str(outdir / "roadmap_v3.pptx"))

    print(f"Created 3 synthetic demo decks in {outdir}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--outdir", default="demo", help="Output directory for synthetic demo PPTXs")
    args = ap.parse_args()
    build_demos(pathlib.Path(args.outdir))
