# -*- coding: utf-8 -*-
"""Generate 3 clean synthetic sample PPTX files (v1 / v2 / v3) to demo & test compare_pptx.py.

Demonstrates every comparison category cleanly with zero real business data:
- Slide 1: Unchanged cover across V1 -> V2 -> V3
- Slide 2: Styled table & milestone edits across V1 -> V2 -> V3 (tests cell-level red boxes)
- Slide 3: Color/background style-only change in V2 -> V3 (zero text edit -> tests pixel '仅样式/图片变化')
- Slide 4 (V1/V2 only): Deleted in V3 (tests inline '已删除页' card)
- Slide 4 (V3 only): Newly added in V3 (tests '纯新增页' card)
"""

from __future__ import annotations

import argparse
import pathlib
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

FONT = "Microsoft YaHei"


def set_cell_fill(cell, rgb: tuple[int, int, int]):
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor(*rgb)


def add_header_chrome(slide, title: str, title_rgb: tuple[int, int, int] = (27, 36, 43), accent_rgb: tuple[int, int, int] = (0, 153, 155)):
    # Title
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.32), Inches(10.5), Inches(0.62))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.name = FONT
    r.font.size = Pt(24)
    r.font.bold = True
    r.font.color.rgb = RGBColor(*title_rgb)

    # Top accent divider line
    bar1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(0.96), Inches(3.2), Inches(0.035))
    bar1.fill.solid()
    bar1.fill.fore_color.rgb = RGBColor(*accent_rgb)
    bar1.line.fill.background()

    bar2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.8), Inches(0.96), Inches(9.0), Inches(0.02))
    bar2.fill.solid()
    bar2.fill.fore_color.rgb = RGBColor(210, 220, 226)
    bar2.line.fill.background()

    # Right demo watermark pill
    tag = slide.shapes.add_textbox(Inches(11.1), Inches(0.38), Inches(1.75), Inches(0.42))
    tp = tag.text_frame.paragraphs[0]
    tp.alignment = PP_ALIGN.RIGHT
    tr = tp.add_run()
    tr.text = "DEMO DECK"
    tr.font.name = FONT
    tr.font.size = Pt(12)
    tr.font.bold = True
    tr.font.color.rgb = RGBColor(148, 163, 184)


def add_bullets_slide(
    prs: Presentation,
    title: str,
    subtitle: str,
    lines: list[str],
    title_rgb: tuple[int, int, int] = (27, 36, 43),
    accent_rgb: tuple[int, int, int] = (0, 153, 155),
    bg_rgb: tuple[int, int, int] = (255, 255, 255),
    body_rgb: tuple[int, int, int] = (30, 36, 41),
):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(*bg_rgb)
    add_header_chrome(slide, title, title_rgb=title_rgb, accent_rgb=accent_rgb)

    sub_box = slide.shapes.add_textbox(Inches(0.55), Inches(1.18), Inches(12.2), Inches(0.55))
    sp = sub_box.text_frame.paragraphs[0]
    sr = sp.add_run()
    sr.text = subtitle
    sr.font.name = FONT
    sr.font.size = Pt(15)
    sr.font.bold = True
    sr.font.color.rgb = RGBColor(*accent_rgb)

    body = slide.shapes.add_textbox(Inches(0.55), Inches(1.85), Inches(12.2), Inches(4.8))
    tf = body.text_frame
    tf.word_wrap = True
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.space_after = Pt(14)
        run = para.add_run()
        run.text = line
        run.font.name = FONT
        run.font.size = Pt(17)
        run.font.color.rgb = RGBColor(*body_rgb)
    return slide


def add_table_slide(prs: Presentation, title: str, subtitle: str, rows: list[list[str]], footer: str):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(255, 255, 255)
    add_header_chrome(slide, title)

    sub = slide.shapes.add_textbox(Inches(0.55), Inches(1.14), Inches(12.2), Inches(0.45))
    sr = sub.text_frame.paragraphs[0].add_run()
    sr.text = subtitle
    sr.font.name = FONT
    sr.font.size = Pt(14)
    sr.font.color.rgb = RGBColor(71, 85, 105)

    tbl_shape = slide.shapes.add_table(len(rows), len(rows[0]), Inches(0.55), Inches(1.7), Inches(12.2), Inches(4.2))
    tbl = tbl_shape.table
    # Remove default blue banded style so table renders crisp teal header + white body
    tblPr = tbl._tbl.tblPr
    for attr in ("bandRow", "firstRow"):
        if attr in tblPr.attrib:
            del tblPr.attrib[attr]
    for ch in list(tblPr):
        if ch.tag.endswith("tableStyleId"):
            tblPr.remove(ch)

    col_ws = [Inches(1.8), Inches(2.2), Inches(2.2), Inches(6.0)]
    for ci, w in enumerate(col_ws):
        tbl.columns[ci].width = w

    for r_i, row in enumerate(rows):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text = val
            if r_i == 0:
                set_cell_fill(cell, (0, 153, 155))
            else:
                set_cell_fill(cell, (255, 255, 255) if r_i % 2 == 1 else (246, 250, 250))
            for para in cell.text_frame.paragraphs:
                para.alignment = PP_ALIGN.CENTER if (r_i == 0 or c_i < 3) else PP_ALIGN.LEFT
                for run in para.runs:
                    run.font.name = FONT
                    run.font.size = Pt(14.5 if r_i == 0 else 13.5)
                    run.font.bold = (r_i == 0 or c_i == 0)
                    run.font.color.rgb = RGBColor(255, 255, 255) if r_i == 0 else RGBColor(30, 36, 41)

    ft = slide.shapes.add_textbox(Inches(0.55), Inches(6.15), Inches(12.2), Inches(0.6))
    fr = ft.text_frame.paragraphs[0].add_run()
    fr.text = footer
    fr.font.name = FONT
    fr.font.size = Pt(13.5)
    fr.font.bold = True
    fr.font.color.rgb = RGBColor(192, 0, 0)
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
    add_bullets_slide(
        p1,
        "2026 Q3 产品研发路线图（示例汇报）",
        "跨版本演示样例 · 覆盖文字改动 / 样式变色 / 新增页 / 删除页 / 无改动页",
        [
            "• 演示目的：验证 /compare 双基线切换（对比上一轮 / 对比初版）与红框逐字联动。",
            "• 本页内容在 V1 → V2 → V3 保持完全一致，用于验证「无改动」页零误报。",
            "• 所有文字与数据均为虚构演示样例，不含任何真实业务信息。",
        ],
    )
    add_table_slide(
        p1,
        "一、核心里程碑与交付计划",
        "以下时间节点用于演示表格单元格级精准红框定位与红删绿增逐字对比：",
        [
            ["阶段", "计划日期", "负责团队", "核心交付物"],
            ["Alpha 内部版", "7月15日", "核心平台组", "完成基础解析引擎与本地演示原型"],
            ["Beta 公测版", "8月10日", "测试与平台组", "开放跨页自动对齐与红框定位能力"],
            ["GA 正式版", "9月20日", "发布工程组", "发布跨平台单文件离线 HTML 对比工具"],
        ],
        "备注：Beta 阶段仅支持双版本（初版 vs 新版）静态对比。",
    )
    add_bullets_slide(
        p1,
        "二、架构设计核心原则",
        "本页在 V2 → V3 中保持文字一字不改，仅调整配色与底色，用于演示「仅样式/图片变化」像素感知",
        [
            "1. 零运行期外部依赖：生成的 HTML 为单文件离线版，双击浏览器直接打开审阅。",
            "2. 跨平台确定性解析：同一份 PPTX 多次运行输出结果 100% 一致，无随机漏检。",
            "3. 哈希去重轻量化：相同页面图片自动复用，三版本对比单文件体积依然轻巧。",
        ],
        title_rgb=(27, 36, 43),
        accent_rgb=(0, 153, 155),
        bg_rgb=(255, 255, 255),
    )
    add_bullets_slide(
        p1,
        "三、旧版导出格式兼容说明（待下线）",
        "本页在 V3 中会被刻意删除，用于演示「已删除页」卡片保留机制，防止 AI 误删漏审",
        [
            "• 早期纯文本对比导出格式将于本季度末正式下线，统一迁移至单文件离线 HTML。",
            "• 保留此页至 V2，在 V3 清理删除后可在对比页中直接回看原页内容。",
        ],
    )
    p1.save(str(outdir / "roadmap_v1.pptx"))

    # V2 (Previous round: Alpha & Beta rows refined)
    p2 = new_widescreen_prs()
    add_bullets_slide(
        p2,
        "2026 Q3 产品研发路线图（示例汇报）",
        "跨版本演示样例 · 覆盖文字改动 / 样式变色 / 新增页 / 删除页 / 无改动页",
        [
            "• 演示目的：验证 /compare 双基线切换（对比上一轮 / 对比初版）与红框逐字联动。",
            "• 本页内容在 V1 → V2 → V3 保持完全一致，用于验证「无改动」页零误报。",
            "• 所有文字与数据均为虚构演示样例，不含任何真实业务信息。",
        ],
    )
    add_table_slide(
        p2,
        "一、核心里程碑与交付计划",
        "以下时间节点用于演示表格单元格级精准红框定位与红删绿增逐字对比：",
        [
            ["阶段", "计划日期", "负责团队", "核心交付物"],
            ["Alpha 内部版", "7月18日", "核心平台组", "完成基础解析引擎、表格单元格拆解与演示原型"],
            ["Beta 公测版", "8月15日", "测试与平台组", "开放跨页自动对齐、红框定位与像素变化感知"],
            ["GA 正式版", "9月20日", "发布工程组", "发布跨平台单文件离线 HTML 对比工具"],
        ],
        "备注：Beta 阶段新增三版本（初版 + 上一轮 + 新版）一键切换能力。",
    )
    add_bullets_slide(
        p2,
        "二、架构设计核心原则",
        "本页在 V2 → V3 中保持文字一字不改，仅调整配色与底色，用于演示「仅样式/图片变化」像素感知",
        [
            "1. 零运行期外部依赖：生成的 HTML 为单文件离线版，双击浏览器直接打开审阅。",
            "2. 跨平台确定性解析：同一份 PPTX 多次运行输出结果 100% 一致，无随机漏检。",
            "3. 哈希去重轻量化：相同页面图片自动复用，三版本对比单文件体积依然轻巧。",
        ],
        title_rgb=(27, 36, 43),
        accent_rgb=(0, 153, 155),
        bg_rgb=(255, 255, 255),
    )
    add_bullets_slide(
        p2,
        "三、旧版导出格式兼容说明（待下线）",
        "本页在 V3 中会被刻意删除，用于演示「已删除页」卡片保留机制，防止 AI 误删漏审",
        [
            "• 早期纯文本对比导出格式将于本季度末正式下线，统一迁移至单文件离线 HTML。",
            "• 保留此页至 V2，在 V3 清理删除后可在对比页中直接回看原页内容。",
        ],
    )
    p2.save(str(outdir / "roadmap_v2.pptx"))

    # V3 (Latest: GA row + footer updated, Slide 3 visual color/bg changed with 0 text edit, Slide 4 deleted, new Slide 4 added)
    p3 = new_widescreen_prs()
    add_bullets_slide(
        p3,
        "2026 Q3 产品研发路线图（示例汇报）",
        "跨版本演示样例 · 覆盖文字改动 / 样式变色 / 新增页 / 删除页 / 无改动页",
        [
            "• 演示目的：验证 /compare 双基线切换（对比上一轮 / 对比初版）与红框逐字联动。",
            "• 本页内容在 V1 → V2 → V3 保持完全一致，用于验证「无改动」页零误报。",
            "• 所有文字与数据均为虚构演示样例，不含任何真实业务信息。",
        ],
    )
    add_table_slide(
        p3,
        "一、核心里程碑与交付计划",
        "以下时间节点用于演示表格单元格级精准红框定位与红删绿增逐字对比：",
        [
            ["阶段", "计划日期", "负责团队", "核心交付物"],
            ["Alpha 内部版", "7月18日", "核心平台组", "完成基础解析引擎、表格单元格拆解与演示原型"],
            ["Beta 公测版", "8月15日", "测试与平台组", "开放跨页自动对齐、红框定位与像素变化感知"],
            ["GA 正式版", "9月25日", "发布工程组", "发布跨平台 /compare Agent Skill 与离线对比工具"],
        ],
        "备注：GA 正式版支持三版本一键切换、已删除页保留与像素级样式漂移检测。",
    )
    add_bullets_slide(
        p3,
        "二、架构设计核心原则",
        "本页在 V2 → V3 中保持文字一字不改，仅调整配色与底色，用于演示「仅样式/图片变化」像素感知",
        [
            "1. 零运行期外部依赖：生成的 HTML 为单文件离线版，双击浏览器直接打开审阅。",
            "2. 跨平台确定性解析：同一份 PPTX 多次运行输出结果 100% 一致，无随机漏检。",
            "3. 哈希去重轻量化：相同页面图片自动复用，三版本对比单文件体积依然轻巧。",
        ],
        title_rgb=(192, 0, 0),
        accent_rgb=(192, 0, 0),
        bg_rgb=(235, 245, 250),
        body_rgb=(30, 58, 95),
    )
    add_bullets_slide(
        p3,
        "三、上线验收与自动化回归清单（V3 新增）",
        "本页为 V3 纯新增页面，用于演示「纯新增页」卡片展示与跳转条高亮",
        [
            "1. 每次提交自动运行 3 版本合成用例，覆盖全部 5 类页面状态。",
            "2. 使用无头浏览器核验顶部切换栏、红框对齐与 Lightbox 放大交互。",
            "3. 默认不覆写既有对比 HTML，确保历史审阅记录完整留痕。",
        ],
    )
    p3.save(str(outdir / "roadmap_v3.pptx"))

    print(f"Created 3 clean Chinese synthetic demo decks in {outdir}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--outdir", default="demo", help="Output directory for synthetic demo PPTXs")
    args = ap.parse_args()
    build_demos(pathlib.Path(args.outdir))
