# -*- coding: utf-8 -*-
"""Universal Dual-Baseline PPTX Visual + Word-Level Diff HTML Generator (/compare skill).

Features:
1. Supports 3-version (初版 + 上一轮 + 新版) with instant top-bar baseline switching
   (defaults to '对比上一轮' when 3 versions exist; auto-degrades to '对比初版' when only 2 exist).
2. Order-preserving DP cross-page aligner works on ANY arbitrary PPTX pair without requiring page_plan.json
   (optionally honors --plan page_plan.json and --extra-sources-json for multi-source fused decks).
3. Emits inline '已删除页' cards (left = deleted old slide, right = deleted notice) so deletions are never missed.
4. Pixel-level visual diff detector classifies 0-text-change pages with real color/image/layout edits as '仅样式/图片变化'.
5. Fine-grained 1-to-1 red dashed boxes + numbered badges (变动1/新增2/删除3) across tables, DrawingML groups,
   multi-paragraph frames (dynamic font-size & line-spacing layout), embedded OLE objects, and same-coord pairing.
6. Hash-deduplicated Base64 JPEG pool keeps single-file offline HTML compact even with 3 versions.
"""

from __future__ import annotations

import argparse
import base64
import difflib
import hashlib
import html
import io
import json
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile
from typing import Any

import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

PY = sys.executable or "python"
PX = 9525.0
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


# ---------------------------------------------------------------------------
# Helpers: Hashing, Cross-Platform Rendering, Image Pooling, Pixel Diff
# ---------------------------------------------------------------------------

def file_md5(path: pathlib.Path) -> str:
    h = hashlib.md5()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def find_libreoffice_bin() -> str | None:
    env_bin = os.environ.get("LIBREOFFICE_PATH", "").strip()
    if env_bin and pathlib.Path(env_bin).exists():
        return env_bin
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    candidates = [
        pathlib.Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        pathlib.Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        pathlib.Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        pathlib.Path("/usr/bin/soffice"),
        pathlib.Path("/usr/bin/libreoffice"),
    ]
    for c in candidates:
        if c.exists():
            return str(c)
    return None


def render_pptx_builtin(pptx_path: pathlib.Path, out_dir: pathlib.Path, dpi: int) -> None:
    """Cross-platform built-in renderer: LibreOffice headless -> PDF -> PyMuPDF (fitz) PNGs."""
    try:
        import fitz  # PyMuPDF
    except ImportError as exc:
        raise RuntimeError("PyMuPDF (fitz) is required for built-in rendering: pip install pymupdf") from exc

    lo_bin = find_libreoffice_bin()
    if not lo_bin:
        raise RuntimeError(
            "LibreOffice not found. Install LibreOffice, set LIBREOFFICE_PATH, or pass --render-script."
        )

    with tempfile.TemporaryDirectory(prefix="pptx_cmp_lo_") as tmp_s:
        tmp_dir = pathlib.Path(tmp_s)
        profile_uri = (tmp_dir / "lo_profile").as_uri()
        cmd = [
            lo_bin,
            f"-env:UserInstallation={profile_uri}",
            "--headless",
            "--norestore",
            "--convert-to", "pdf",
            "--outdir", str(tmp_dir),
            str(pptx_path),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if res.returncode != 0:
            raise RuntimeError(f"LibreOffice conversion failed ({res.returncode}):\n{res.stdout}\n{res.stderr}")
        pdfs = list(tmp_dir.glob("*.pdf"))
        if not pdfs:
            raise RuntimeError(f"No PDF produced by LibreOffice for {pptx_path.name}")
        doc = fitz.open(str(pdfs[0]))
        try:
            scale = dpi / 72.0
            mat = fitz.Matrix(scale, scale)
            for idx, page in enumerate(doc, 1):
                pix = page.get_pixmap(matrix=mat, alpha=False)
                pix.save(str(out_dir / f"{pptx_path.stem}_p{idx:02d}.png"))
        finally:
            doc.close()


def ensure_rendered(
    pptx_path: pathlib.Path,
    cache_root: pathlib.Path,
    expected_count: int,
    dpi: int = 115,
    render_script: pathlib.Path | None = None,
) -> list[pathlib.Path]:
    sig = f"{file_md5(pptx_path)[:12]}_dpi{dpi}"
    out_dir = cache_root / sig
    existing = sorted(out_dir.glob("*.png"), key=extract_page_num_from_png) if out_dir.exists() else []
    if len(existing) == expected_count and expected_count > 0:
        print(f"[CACHE] {pptx_path.name} -> {len(existing)} PNGs ({out_dir.name})", flush=True)
        return existing

    out_dir.mkdir(parents=True, exist_ok=True)
    for f in out_dir.glob("*.png"):
        f.unlink()
    print(f"[RENDER] Rendering {pptx_path.name} ({expected_count} slides, {dpi} DPI)...", flush=True)
    if render_script is not None:
        res = subprocess.run(
            [PY, str(render_script), str(pptx_path), "--outdir", str(out_dir), "--dpi", str(dpi)],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        if res.returncode != 0:
            print(res.stdout)
            print(res.stderr, file=sys.stderr)
            sys.exit(res.returncode)
    else:
        render_pptx_builtin(pptx_path, out_dir, dpi)
    rendered = sorted(out_dir.glob("*.png"), key=extract_page_num_from_png)
    assert len(rendered) == expected_count, f"Rendered {len(rendered)} PNGs, expected {expected_count} for {pptx_path}"
    return rendered


def extract_page_num_from_png(p: pathlib.Path) -> int:
    m = re.search(r"_p(\d+)\.png$", p.name, re.I)
    if m:
        return int(m.group(1))
    nums = re.findall(r"(\d+)", p.stem)
    return int(nums[-1]) if nums else 0


class ImagePool:
    """Hash-deduplicated JPEG Base64 image pool so identical slides across versions are stored only once."""

    def __init__(self, max_w: int = 1120, quality: int = 82):
        self.max_w = max_w
        self.quality = quality
        self._hash_to_id: dict[str, str] = {}
        self.pool: dict[str, str] = {}
        self._path_to_id: dict[pathlib.Path, str] = {}
        self._thumb_cache: dict[pathlib.Path, np.ndarray] = {}
        self._diff_thumb_cache: dict[pathlib.Path, np.ndarray] = {}

    def add_png(self, png_path: pathlib.Path) -> str:
        if png_path in self._path_to_id:
            return self._path_to_id[png_path]
        with Image.open(png_path) as im:
            rgb = im.convert("RGB")
            # Pre-cache small thumbnails for alignment & pixel diff
            self._thumb_cache[png_path] = np.asarray(rgb.resize((64, 36), Image.Resampling.BILINEAR), dtype=np.float32)
            self._diff_thumb_cache[png_path] = np.asarray(rgb.resize((480, 270), Image.Resampling.BILINEAR), dtype=np.int16)
            if rgb.width > self.max_w:
                h = int(round(rgb.height * (self.max_w / rgb.width)))
                rgb = rgb.resize((self.max_w, h), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            rgb.save(buf, format="JPEG", quality=self.quality, optimize=True)
            raw = buf.getvalue()
        digest = hashlib.sha1(raw).hexdigest()[:14]
        if digest not in self._hash_to_id:
            img_id = f"i{len(self._hash_to_id)}"
            self._hash_to_id[digest] = img_id
            self.pool[img_id] = "data:image/jpeg;base64," + base64.b64encode(raw).decode("ascii")
        img_id = self._hash_to_id[digest]
        self._path_to_id[png_path] = img_id
        return img_id

    def get_align_thumb(self, png_path: pathlib.Path) -> np.ndarray:
        if png_path not in self._thumb_cache:
            self.add_png(png_path)
        return self._thumb_cache[png_path]

    def pixel_diff_ratio(self, png_a: pathlib.Path, png_b: pathlib.Path) -> float:
        """Fraction of pixels whose max RGB channel diff > 16 on 480x270 thumbnail (catches font/bg color & image edits)."""
        if png_a not in self._diff_thumb_cache:
            self.add_png(png_a)
        if png_b not in self._diff_thumb_cache:
            self.add_png(png_b)
        a = self._diff_thumb_cache[png_a]
        b = self._diff_thumb_cache[png_b]
        diff = np.abs(a - b).max(axis=2)
        return float((diff > 16).mean())


# ---------------------------------------------------------------------------
# Fine-Grained PPTX Shape / Cell / Paragraph / OLE Extraction
# ---------------------------------------------------------------------------

def clean_text(s: str) -> str:
    return (
        s.replace("\u200b", "")
        .replace("\uf0e0", "→")
        .replace("\x0b", "\n")
        .replace("\r\n", "\n")
        .strip()
    )


def norm_cmp(s: str) -> str:
    return "".join(s.split())


def get_group_transform(grp_shape) -> tuple[int, int, int, int, int, int, int, int]:
    xfrm = grp_shape._element.find(f".//{A_NS}xfrm")
    if xfrm is None:
        return (grp_shape.left, grp_shape.top, grp_shape.width, grp_shape.height, 0, 0, grp_shape.width or 1, grp_shape.height or 1)
    off = xfrm.find(f"{A_NS}off")
    ext = xfrm.find(f"{A_NS}ext")
    chOff = xfrm.find(f"{A_NS}chOff")
    chExt = xfrm.find(f"{A_NS}chExt")
    ox = int(off.get("x", 0)) if off is not None else grp_shape.left
    oy = int(off.get("y", 0)) if oy_el_present(off) else grp_shape.top
    ex = int(ext.get("cx", 1)) if ext is not None else (grp_shape.width or 1)
    ey = int(ext.get("cy", 1)) if ext is not None else (grp_shape.height or 1)
    cox = int(chOff.get("x", 0)) if chOff is not None else 0
    coy = int(chOff.get("y", 0)) if chOff is not None else 0
    cex = int(chExt.get("cx", ex)) if chExt is not None else ex
    cey = int(chExt.get("cy", ey)) if chExt is not None else ey
    return (ox, oy, ex, ey, cox, coy, cex or 1, cey or 1)


def oy_el_present(el) -> bool:
    return el is not None


def map_box(box_emu: tuple[float, float, float, float], xform_stack: list[tuple]) -> tuple[float, float, float, float]:
    x, y, w, h = box_emu
    for ox, oy, ex, ey, cox, coy, cex, cey in reversed(xform_stack):
        sx = ex / cex
        sy = ey / cey
        x = ox + (x - cox) * sx
        y = oy + (y - coy) * sy
        w = w * sx
        h = h * sy
    return (round(x / PX, 1), round(y / PX, 1), round(w / PX, 1), round(h / PX, 1))


def estimate_para_font_pt(p_obj, default_pt: float = 16.0) -> float:
    sizes = [r.font.size.pt for r in p_obj.runs if r.font.size]
    if sizes:
        return max(sizes)
    if p_obj.font.size:
        return p_obj.font.size.pt
    return default_pt


def extract_fine_blocks(slide, slide_w: float, slide_h: float) -> list[dict[str, Any]]:
    """Extract fine-grained logical text blocks with exact slide pixel coordinates (x, y, w, h)."""
    items: list[dict[str, Any]] = []

    def walk(shapes, xstack):
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                gt = get_group_transform(sh)
                walk(sh.shapes, xstack + [gt])
            elif sh.shape_type == MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT:
                bx = map_box((sh.left, sh.top, sh.width, sh.height), xstack)
                items.append({
                    "kind": "ole",
                    "text": "【嵌入附件对象】",
                    "box": bx,
                    "key": None,
                })
            elif sh.has_table:
                tbl = sh.table
                col_ws = [c.width for c in tbl.columns]
                row_hs = [r.height for r in tbl.rows]
                sum_w = sum(col_ws) or 1
                sum_h = sum(row_hs) or 1
                sx = sh.width / sum_w
                sy = sh.height / sum_h
                cy = sh.top
                for r_i, row in enumerate(tbl.rows):
                    rh = row_hs[r_i] * sy
                    cx = sh.left
                    for c_i, cell in enumerate(row.cells):
                        cw = col_ws[c_i] * sx
                        # Skip non-origin spanned cells deterministically (avoids lxml proxy id() reuse bug)
                        if getattr(cell, "is_spanned", False):
                            cx += cw
                            continue
                        t = clean_text(cell.text)
                        if t:
                            span_w = cw
                            span_h = rh
                            try:
                                if getattr(cell, "span_width", 1) > 1:
                                    span_w = sum(col_ws[c_i:min(len(col_ws), c_i + cell.span_width)]) * sx
                                if getattr(cell, "span_height", 1) > 1:
                                    span_h = sum(row_hs[r_i:min(len(row_hs), r_i + cell.span_height)]) * sy
                            except Exception:
                                pass
                            bx = map_box((cx, cy, span_w, span_h), xstack)
                            items.append({
                                "kind": "cell",
                                "text": t,
                                "box": bx,
                                "key": f"tbl_{r_i}_{c_i}",
                            })
                        cx += cw
                    cy += rh
            elif sh.has_text_frame:
                full = clean_text(sh.text_frame.text)
                if not full:
                    continue
                bx = map_box((sh.left, sh.top, sh.width, sh.height), xstack)
                non_empty_ps = [clean_text(p.text) for p in sh.text_frame.paragraphs if clean_text(p.text)]
                # Dynamically split large multi-paragraph body frames into accurate line-aware paragraph boxes
                if len(non_empty_ps) >= 6 and bx[3] >= slide_h * 0.34:
                    mar_t = (sh.text_frame.margin_top / PX) if sh.text_frame.margin_top is not None else 4.8
                    mar_l = (sh.text_frame.margin_left / PX) if sh.text_frame.margin_left is not None else 9.6
                    mar_r = (sh.text_frame.margin_right / PX) if sh.text_frame.margin_right is not None else 9.6
                    avail_w = max(120.0, bx[2] - mar_l - mar_r)
                    # Determine median font size in frame
                    all_pts = [estimate_para_font_pt(p, 0.0) for p in sh.text_frame.paragraphs]
                    valid_pts = [v for v in all_pts if v > 0]
                    base_pt = sorted(valid_pts)[len(valid_pts) // 2] if valid_pts else 16.0
                    cur_y = bx[1] + max(14.0, mar_t + base_pt * 0.88)
                    for p_obj in sh.text_frame.paragraphs:
                        p_txt = clean_text(p_obj.text)
                        pt = estimate_para_font_pt(p_obj, base_pt)
                        ls = p_obj.line_spacing if isinstance(p_obj.line_spacing, (int, float)) and 0.8 <= p_obj.line_spacing <= 3.0 else 1.5
                        step = round((pt * 1.606) * ls, 1)  # 16pt * 1.606 * 1.5 = 38.5px (YaHei metric)
                        sb = (p_obj.space_before.pt * 1.333) if p_obj.space_before else 0.0
                        sa = (p_obj.space_after.pt * 1.333) if p_obj.space_after else 0.0
                        if not p_txt:
                            cur_y += step + 1.0
                            continue
                        cur_y += sb
                        # Estimate visual character width (CJK ~ 1.05 * pt * 1.333, ASCII ~ 0.56)
                        cjk_w = pt * 1.333 * 1.03
                        vis_w = sum(cjk_w if ord(ch) > 127 else cjk_w * 0.54 for ch in p_txt)
                        n_lines = max(1, int((vis_w + avail_w * 0.06) // avail_w) + 1)
                        is_hdr = p_txt.startswith(("一、", "二、", "三、", "四、", "五、", "六、"))
                        ph = max(22.0, n_lines * step - 4.0)
                        items.append({
                            "kind": "para",
                            "text": p_txt,
                            "box": (bx[0], round(cur_y, 1), bx[2], round(ph, 1)),
                            "key": None,
                        })
                        cur_y += n_lines * step + sa + (2.0 if is_hdr else 0.0)
                else:
                    items.append({
                        "kind": "tf",
                        "text": full,
                        "box": bx,
                        "key": None,
                    })

    walk(slide.shapes, [])
    items.sort(key=lambda it: (round(it["box"][1] / 14.0), it["box"][0]))
    return items


def slide_signature(slide, items: list[dict[str, Any]], slide_h: float) -> dict[str, str]:
    """Build title + full body signature for cross-page DP alignment."""
    title_parts = []
    for it in items:
        if it["box"][1] <= slide_h * 0.16 and it["kind"] in ("tf", "para") and len(it["text"]) <= 60:
            title_parts.append(it["text"])
    if not title_parts and items:
        title_parts.append(items[0]["text"][:60])
    title = norm_cmp(" ".join(title_parts))
    body = norm_cmp(" ".join(it["text"] for it in items if it["kind"] != "ole"))
    return {"title": title, "body": body}


# ---------------------------------------------------------------------------
# Cross-Page Alignment (Order-Preserving DP + Optional page_plan)
# ---------------------------------------------------------------------------

def align_decks_dp(
    old_sigs: list[dict[str, str]],
    new_sigs: list[dict[str, str]],
    old_thumbs: list[np.ndarray],
    new_thumbs: list[np.ndarray],
    locked_new_indices: set[int] | None = None,
) -> list[tuple[int | None, int | None]]:
    """Order-preserving DP alignment returning ordered list of (old_idx_0based | None, new_idx_0based | None).
    `locked_new_indices` are new slide indices already assigned to an external source (skip matching them to old).
    """
    locked = locked_new_indices or set()
    m = len(old_sigs)
    n = len(new_sigs)
    sim = np.zeros((m, n), dtype=np.float32)

    for i in range(m):
        ob = old_sigs[i]["body"]
        ot = old_sigs[i]["title"]
        oth = old_thumbs[i]
        for j in range(n):
            if j in locked:
                sim[i, j] = -1.0
                continue
            nb = new_sigs[j]["body"]
            nt = new_sigs[j]["title"]
            nth = new_thumbs[j]
            vis = max(0.0, 1.0 - float(np.mean(np.abs(oth - nth))) / 75.0)
            pos_bonus = 0.025 * (1.0 - abs((i / max(1, m)) - (j / max(1, n))))
            if ob and nb and ob == nb:
                sim[i, j] = 1.0 + 0.12 * vis + pos_bonus
                continue
            if len(ob) >= 20 and len(nb) >= 20:
                t_ratio = difflib.SequenceMatcher(None, ob[:1400], nb[:1400], autojunk=False).ratio()
                hdr_ratio = difflib.SequenceMatcher(None, ot[:60], nt[:60], autojunk=False).ratio() if (ot and nt) else t_ratio
                score = 0.72 * t_ratio + 0.24 * hdr_ratio + 0.04 * vis + pos_bonus
            elif ob or nb:
                t_ratio = difflib.SequenceMatcher(None, ob[:400], nb[:400], autojunk=False).ratio() if (ob and nb) else 0.0
                score = 0.45 * t_ratio + 0.55 * vis + pos_bonus
            else:
                score = vis + pos_bonus
            sim[i, j] = score

    # Needleman-Wunsch order-preserving DP:
    # Pairing (i, j) gives reward = sim[i, j] - MIN_MATCH (only positive when sim >= MIN_MATCH)
    MIN_MATCH = 0.46
    dp = np.zeros((m + 1, n + 1), dtype=np.float32)
    bt = np.zeros((m + 1, n + 1), dtype=np.int8)  # 1=diag(match), 2=up(del old), 3=left(add new)

    for i in range(1, m + 1):
        bt[i, 0] = 2
    for j in range(1, n + 1):
        bt[0, j] = 3

    for i in range(1, m + 1):
        for j in range(1, n + 1):
            best = dp[i - 1, j]
            act = 2
            if dp[i, j - 1] > best:
                best = dp[i, j - 1]
                act = 3
            s_val = float(sim[i - 1, j - 1])
            if s_val >= MIN_MATCH:
                cand = dp[i - 1, j - 1] + (s_val - MIN_MATCH) + 0.05
                if cand > best:
                    best = cand
                    act = 1
            dp[i, j] = best
            bt[i, j] = act

    aligned: list[tuple[int | None, int | None]] = []
    i, j = m, n
    while i > 0 or j > 0:
        act = int(bt[i, j])
        if act == 1:
            aligned.append((i - 1, j - 1))
            i -= 1
            j -= 1
        elif act == 2:
            aligned.append((i - 1, None))
            i -= 1
        else:
            aligned.append((None, j - 1))
            j -= 1
    aligned.reverse()
    return aligned


# ---------------------------------------------------------------------------
# Intra-Slide Fine Block Diffing & Red Box Coordinate Mapping
# ---------------------------------------------------------------------------

def build_fine_diffs(orig_items: list[dict[str, Any]], new_items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Pair orig vs new blocks on a single slide and return ordered change items with orig_box & new_box."""
    used_new: set[int] = set()
    unmatched_orig: list[dict[str, Any]] = []

    # Step 1: exact normalized text match (prefer same table key / closest spatial box)
    for ob in orig_items:
        on = norm_cmp(ob["text"])
        candidates = [j for j, nb in enumerate(new_items) if j not in used_new and norm_cmp(nb["text"]) == on]
        if candidates:
            best_j = min(
                candidates,
                key=lambda j: (
                    0 if (ob["key"] and ob["key"] == new_items[j]["key"]) else 1,
                    abs(ob["box"][1] - new_items[j]["box"][1]) + abs(ob["box"][0] - new_items[j]["box"][0]),
                ),
            )
            used_new.add(best_j)
        else:
            unmatched_orig.append(ob)

    unmatched_new = [nb for j, nb in enumerate(new_items) if j not in used_new]
    pairs: list[dict[str, Any]] = []
    used_i: set[int] = set()
    used_j: set[int] = set()

    # Step 2a: exact same table cell key
    for i, ob in enumerate(unmatched_orig):
        if ob["key"]:
            for j, nb in enumerate(unmatched_new):
                if j not in used_j and nb["key"] == ob["key"]:
                    used_i.add(i)
                    used_j.add(j)
                    pairs.append({
                        "status": "changed",
                        "orig_text": ob["text"],
                        "new_text": nb["text"],
                        "orig_box": ob["box"],
                        "new_box": nb["box"],
                    })
                    break

    # Step 2b: exact same shape position (fixed-position text frames only; flowing `para` goes to Step 2c)
    for i, ob in enumerate(unmatched_orig):
        if i in used_i or ob["kind"] != "tf":
            continue
        best_j = -1
        best_dist = 1e9
        for j, nb in enumerate(unmatched_new):
            if j in used_j or nb["kind"] != "tf":
                continue
            dx = abs(ob["box"][0] - nb["box"][0])
            dy = abs(ob["box"][1] - nb["box"][1])
            dw = abs(ob["box"][2] - nb["box"][2])
            dh = abs(ob["box"][3] - nb["box"][3])
            if dx <= 28 and dy <= 24 and dw <= 110 and dh <= 40:
                d = dx + dy
                if d < best_dist:
                    best_dist = d
                    best_j = j
        if best_j >= 0:
            nb = unmatched_new[best_j]
            used_i.add(i)
            used_j.add(best_j)
            pairs.append({
                "status": "changed",
                "orig_text": ob["text"],
                "new_text": nb["text"],
                "orig_box": ob["box"],
                "new_box": nb["box"],
            })

    # Step 2c: greedy text similarity + spatial proximity pairing
    scored = []
    for i, ob in enumerate(unmatched_orig):
        if i in used_i or ob["kind"] == "ole":
            continue
        for j, nb in enumerate(unmatched_new):
            if j in used_j or nb["kind"] == "ole":
                continue
            sim = difflib.SequenceMatcher(None, ob["text"], nb["text"], autojunk=False).ratio()
            dist = abs(ob["box"][1] - nb["box"][1]) + abs(ob["box"][0] - nb["box"][0]) * 0.5
            prox = max(0.0, 1.0 - dist / 600.0)
            score = sim * 0.8 + prox * 0.2
            if sim >= 0.34 or (sim >= 0.22 and dist < 80):
                scored.append((score, i, j))
    scored.sort(reverse=True)
    for _, i, j in scored:
        if i in used_i or j in used_j:
            continue
        used_i.add(i)
        used_j.add(j)
        pairs.append({
            "status": "changed",
            "orig_text": unmatched_orig[i]["text"],
            "new_text": unmatched_new[j]["text"],
            "orig_box": unmatched_orig[i]["box"],
            "new_box": unmatched_new[j]["box"],
        })

    # Step 3: remaining unmatched -> deleted / added
    for i, ob in enumerate(unmatched_orig):
        if i not in used_i:
            pairs.append({
                "status": "deleted",
                "orig_text": ob["text"],
                "new_text": "",
                "orig_box": ob["box"],
                "new_box": None,
            })
    for j, nb in enumerate(unmatched_new):
        if j not in used_j:
            pairs.append({
                "status": "added",
                "orig_text": "",
                "new_text": nb["text"],
                "orig_box": None,
                "new_box": nb["box"],
            })

    # Sort top-to-bottom, left-to-right so 变动1, 变动2, 变动3 flow naturally
    pairs.sort(key=lambda p: (round((p["new_box"] or p["orig_box"] or (0, 0, 0, 0))[1] / 18.0), (p["new_box"] or p["orig_box"] or (0, 0, 0, 0))[0]))
    return pairs


def render_inline_diff(old_text: str, new_text: str) -> str:
    sm = difflib.SequenceMatcher(None, old_text, new_text, autojunk=False)
    out = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            out.append(html.escape(old_text[i1:i2]))
        elif op == "delete":
            out.append(f"<del>{html.escape(old_text[i1:i2])}</del>")
        elif op == "insert":
            out.append(f"<ins>{html.escape(new_text[j1:j2])}</ins>")
        elif op == "replace":
            out.append(f"<del>{html.escape(old_text[i1:i2])}</del>")
            out.append(f"<ins>{html.escape(new_text[j1:j2])}</ins>")
    return "".join(out).replace("\n", "<br>")


def box_to_pct(box: tuple[float, float, float, float], slide_w: float, slide_h: float) -> list[float]:
    x, y, w, h = box
    x = max(0.0, min(slide_w - 16.0, x - 2.0))
    y = max(0.0, min(slide_h - 16.0, y - 2.0))
    w = max(24.0, min(slide_w - x, w + 4.0))
    h = max(20.0, min(slide_h - y, h + 4.0))
    return [
        round(x / slide_w * 100.0, 2),
        round(y / slide_h * 100.0, 2),
        round(w / slide_w * 100.0, 2),
        round(h / slide_h * 100.0, 2),
    ]


# ---------------------------------------------------------------------------
# Deck Bundle Loader & Baseline Comparison Builder
# ---------------------------------------------------------------------------

class DeckBundle:
    def __init__(
        self,
        path: pathlib.Path,
        label: str,
        cache_dir: pathlib.Path,
        img_pool: ImagePool,
        dpi: int,
        render_script: pathlib.Path | None = None,
    ):
        self.path = path.resolve()
        self.label = label
        self.prs = Presentation(str(self.path))
        self.slide_w = self.prs.slide_width / PX
        self.slide_h = self.prs.slide_height / PX
        self.pngs = ensure_rendered(self.path, cache_dir, len(self.prs.slides), dpi=dpi, render_script=render_script)
        self.img_ids = [img_pool.add_png(p) for p in self.pngs]
        self.thumbs = [img_pool.get_align_thumb(p) for p in self.pngs]
        self.items = [extract_fine_blocks(sl, self.slide_w, self.slide_h) for sl in self.prs.slides]
        self.sigs = [slide_signature(sl, its, self.slide_h) for sl, its in zip(self.prs.slides, self.items)]


def build_mode_data(
    mode_key: str,
    mode_title: str,
    old_deck: DeckBundle,
    new_deck: DeckBundle,
    img_pool: ImagePool,
    pixel_threshold: float,
    plan_pages: list[dict[str, Any]] | None = None,
    extra_sources: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Compare old_deck -> new_deck and build serializable mode payload for the HTML viewer."""
    extra_by_new: dict[int, dict[str, Any]] = {}
    if extra_sources:
        for es in extra_sources:
            bundle: DeckBundle = es["bundle"]
            for new_p_str, src_p in es["map"].items():
                new_idx = int(new_p_str) - 1
                src_idx = int(src_p) - 1
                if 0 <= new_idx < len(new_deck.prs.slides) and 0 <= src_idx < len(bundle.prs.slides):
                    extra_by_new[new_idx] = {
                        "bundle": bundle,
                        "src_idx": src_idx,
                        "mode": es.get("mode", "diff"),  # "diff" or "ref"
                        "note": es.get("notes", {}).get(str(new_idx + 1), ""),
                    }

    # Build alignment list: [(old_idx | None, new_idx | None)]
    aligned: list[tuple[int | None, int | None]] = []
    if plan_pages and len(plan_pages) == len(new_deck.prs.slides):
        used_old: set[int] = set()
        for new_idx, entry in enumerate(plan_pages):
            src_s = entry.get("source_slide")
            svg = entry.get("svg", "")
            if new_idx in extra_by_new or (isinstance(svg, str) and svg.startswith("p")):
                aligned.append((None, new_idx))
            elif isinstance(src_s, int) and 1 <= src_s <= len(old_deck.prs.slides):
                aligned.append((src_s - 1, new_idx))
                used_old.add(src_s - 1)
            else:
                aligned.append((None, new_idx))
        # Append any old slides omitted from plan as deleted cards near their relative order
        omitted = [i for i in range(len(old_deck.prs.slides)) if i not in used_old]
        for oi in reversed(omitted):
            # Insert right after the last aligned pair whose old_idx < oi
            pos = 0
            for k, (a_old, _) in enumerate(aligned):
                if a_old is not None and a_old < oi:
                    pos = k + 1
            aligned.insert(pos, (oi, None))
    else:
        aligned = align_decks_dp(
            old_deck.sigs,
            new_deck.sigs,
            old_deck.thumbs,
            new_deck.thumbs,
            locked_new_indices=set(extra_by_new.keys()),
        )

    counts = {"modified": 0, "style": 0, "extra": 0, "new": 0, "deleted": 0, "unchanged": 0}
    entries: list[dict[str, Any]] = []

    for seq, (old_idx, new_idx) in enumerate(aligned, 1):
        card_id = f"{mode_key}-c{seq:02d}"

        # Case 1: Deleted old slide (not present in new deck)
        if new_idx is None and old_idx is not None:
            kind = "deleted"
            counts[kind] += 1
            old_items = old_deck.items[old_idx]
            preview = [it["text"] for it in old_items[:10]]
            entries.append({
                "id": card_id,
                "pageLabel": f"原P{old_idx + 1:02d}",
                "dotLabel": f"-{old_idx + 1:02d}",
                "kind": kind,
                "origRef": f"{old_deck.label} P{old_idx + 1:02d}（本版已删除）",
                "leftLabel": f"{old_deck.label}（P{old_idx + 1:02d}）",
                "rightLabel": f"{new_deck.label}（已删除此页）",
                "leftImgId": old_deck.img_ids[old_idx],
                "rightImgId": "",
                "leftBoxes": [],
                "rightBoxes": [],
                "diffs": [],
                "note": f"该页原为「{old_deck.label}」第 {old_idx + 1} 页，在「{new_deck.label}」中已删除。",
                "preview": preview,
                "pixelPct": 0.0,
                "search": (" ".join(preview) + f" 已删除 原P{old_idx + 1:02d}").lower(),
            })
            continue

        assert new_idx is not None
        new_items = new_deck.items[new_idx]
        right_label = f"{new_deck.label}（P{new_idx + 1:02d}）"

        # Case 2: Matched to an explicit extra source (multi-source fusion)
        if new_idx in extra_by_new:
            ex = extra_by_new[new_idx]
            eb: DeckBundle = ex["bundle"]
            es_idx: int = ex["src_idx"]
            if ex["mode"] == "ref":
                kind = "new"
                counts[kind] += 1
                preview = [it["text"] for it in new_items[:12]]
                entries.append({
                    "id": card_id,
                    "pageLabel": f"P{new_idx + 1:02d}",
                    "dotLabel": f"{new_idx + 1:02d}",
                    "kind": kind,
                    "origRef": f"参考来源：{eb.label} P{es_idx + 1:02d}",
                    "leftLabel": f"参考来源（{eb.label} P{es_idx + 1:02d}）",
                    "rightLabel": right_label,
                    "leftImgId": eb.img_ids[es_idx],
                    "rightImgId": new_deck.img_ids[new_idx],
                    "leftBoxes": [],
                    "rightBoxes": [],
                    "diffs": [],
                    "note": ex["note"] or f"新增页面（参考来源：{eb.label} P{es_idx + 1:02d}）。",
                    "preview": preview,
                    "pixelPct": 0.0,
                    "search": (" ".join(preview) + f" P{new_idx + 1:02d} {eb.label}").lower(),
                })
                continue
            else:
                # Diff against extra source
                kind = "extra"
                counts[kind] += 1
                diff_pairs = build_fine_diffs(eb.items[es_idx], new_items)
                l_boxes, r_boxes, d_rows = pack_diffs(diff_pairs, eb.slide_w, eb.slide_h, new_deck.slide_w, new_deck.slide_h)
                entries.append({
                    "id": card_id,
                    "pageLabel": f"P{new_idx + 1:02d}",
                    "dotLabel": f"{new_idx + 1:02d}",
                    "kind": kind,
                    "origRef": f"{eb.label} P{es_idx + 1:02d}",
                    "leftLabel": f"{eb.label}（P{es_idx + 1:02d}）",
                    "rightLabel": right_label,
                    "leftImgId": eb.img_ids[es_idx],
                    "rightImgId": new_deck.img_ids[new_idx],
                    "leftBoxes": l_boxes,
                    "rightBoxes": r_boxes,
                    "diffs": d_rows,
                    "note": ex["note"] or f"融合自 {eb.label} P{es_idx + 1:02d}。",
                    "preview": [],
                    "pixelPct": 0.0,
                    "search": (" ".join(it["text"] for it in new_items) + f" P{new_idx + 1:02d} {eb.label}").lower(),
                })
                continue

        # Case 3: Pure new slide (unmatched in old deck)
        if old_idx is None:
            kind = "new"
            counts[kind] += 1
            preview = [it["text"] for it in new_items[:12]]
            entries.append({
                "id": card_id,
                "pageLabel": f"P{new_idx + 1:02d}",
                "dotLabel": f"{new_idx + 1:02d}",
                "kind": kind,
                "origRef": f"{old_deck.label}无此页（新增）",
                "leftLabel": f"{old_deck.label}无此页（新增）",
                "rightLabel": right_label,
                "leftImgId": "",
                "rightImgId": new_deck.img_ids[new_idx],
                "leftBoxes": [],
                "rightBoxes": [],
                "diffs": [],
                "note": f"相比「{old_deck.label}」为本版新增页面。",
                "preview": preview,
                "pixelPct": 0.0,
                "search": (" ".join(preview) + f" 新增 P{new_idx + 1:02d}").lower(),
            })
            continue

        # Case 4: Matched slide (old_idx <-> new_idx)
        old_items = old_deck.items[old_idx]
        diff_pairs = build_fine_diffs(old_items, new_items)
        px_ratio = img_pool.pixel_diff_ratio(old_deck.pngs[old_idx], new_deck.pngs[new_idx])

        if diff_pairs:
            kind = "modified"
            l_boxes, r_boxes, d_rows = pack_diffs(diff_pairs, old_deck.slide_w, old_deck.slide_h, new_deck.slide_w, new_deck.slide_h)
            note = ""
        elif px_ratio >= pixel_threshold:
            kind = "style"
            l_boxes, r_boxes, d_rows = [], [], []
            note = f"本页文字、表格与对象内容未改，但画面像素变化约 {px_ratio * 100:.1f}%（如字体颜色、截图、背景或排版位置调整），请直接对比上方左右高清图。"
        else:
            kind = "unchanged"
            l_boxes, r_boxes, d_rows = [], [], []
            note = ""

        counts[kind] += 1
        entries.append({
            "id": card_id,
            "pageLabel": f"P{new_idx + 1:02d}",
            "dotLabel": f"{new_idx + 1:02d}",
            "kind": kind,
            "origRef": f"{old_deck.label} P{old_idx + 1:02d}",
            "leftLabel": f"{old_deck.label}（P{old_idx + 1:02d}）",
            "rightLabel": right_label,
            "leftImgId": old_deck.img_ids[old_idx],
            "rightImgId": new_deck.img_ids[new_idx],
            "leftBoxes": l_boxes,
            "rightBoxes": r_boxes,
            "diffs": d_rows,
            "note": note,
            "preview": [],
            "pixelPct": round(px_ratio * 100.0, 2),
            "search": (" ".join(it["text"] for it in new_items) + " " + " ".join(it["text"] for it in old_items[:4]) + f" P{new_idx + 1:02d}").lower(),
        })

    return {
        "key": mode_key,
        "title": mode_title,
        "oldName": old_deck.path.name,
        "oldLabel": old_deck.label,
        "oldSlideCount": len(old_deck.prs.slides),
        "newName": new_deck.path.name,
        "newLabel": new_deck.label,
        "newSlideCount": len(new_deck.prs.slides),
        "counts": counts,
        "entries": entries,
    }


def pack_diffs(
    diff_pairs: list[dict[str, Any]],
    old_w: float,
    old_h: float,
    new_w: float,
    new_h: float,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    l_boxes: list[dict[str, Any]] = []
    r_boxes: list[dict[str, Any]] = []
    d_rows: list[dict[str, Any]] = []
    for idx, p in enumerate(diff_pairs, 1):
        st = p["status"]
        lbl = f"变动{idx}" if st == "changed" else (f"新增{idx}" if st == "added" else f"删除{idx}")
        badge_txt = f"变动 {idx}" if st == "changed" else (f"新增 {idx}" if st == "added" else f"删除 {idx}")
        if p["orig_box"]:
            l_boxes.append({"idx": idx, "lbl": lbl, "st": st, "pct": box_to_pct(p["orig_box"], old_w, old_h)})
        if p["new_box"]:
            r_boxes.append({"idx": idx, "lbl": lbl, "st": st, "pct": box_to_pct(p["new_box"], new_w, new_h)})
        if st == "changed":
            body_html = render_inline_diff(p["orig_text"], p["new_text"])
        elif st == "deleted":
            body_html = f'<del>{html.escape(p["orig_text"]).replace(chr(10), "<br>")}</del>'
        else:
            body_html = f'<ins>{html.escape(p["new_text"]).replace(chr(10), "<br>")}</ins>'
        d_rows.append({"idx": idx, "st": st, "badge": badge_txt, "html": body_html})
    return l_boxes, r_boxes, d_rows


# ---------------------------------------------------------------------------
# Single-File Dual-Baseline Interactive HTML Renderer
# ---------------------------------------------------------------------------

def render_html(payload: dict[str, Any], img_pool: dict[str, str], page_title: str) -> str:
    payload_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    pool_json = json.dumps(img_pool, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{html.escape(page_title)}</title>
<style>
  :root {{
    --teal: #00999B;
    --dark: #1E2429;
    --bg: #F3F6F8;
    --card: #FFFFFF;
    --border: #DCE3E8;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    font-family: "Microsoft YaHei", "微软雅黑", -apple-system, BlinkMacSystemFont, sans-serif;
    background: var(--bg);
    color: var(--dark);
    line-height: 1.55;
  }}
  .topbar {{
    position: sticky;
    top: 0;
    z-index: 100;
    background: #1B242B;
    color: #FFFFFF;
    padding: 11px 22px 10px;
    box-shadow: 0 3px 12px rgba(0,0,0,0.2);
  }}
  .top-row {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
  }}
  .title-wrap h1 {{
    margin: 0;
    font-size: 16.5px;
    font-weight: 700;
  }}
  .title-wrap .sub {{
    font-size: 12px;
    color: #A9BAC6;
    margin-top: 2px;
  }}
  /* Baseline switcher */
  .baseline-switch {{
    display: inline-flex;
    align-items: center;
    background: #0F171E;
    border: 1px solid #3C4D5C;
    border-radius: 8px;
    padding: 3px;
    gap: 4px;
  }}
  .base-tab {{
    border: none;
    background: transparent;
    color: #B9C8D4;
    padding: 5px 13px;
    border-radius: 6px;
    font-size: 12.5px;
    font-weight: 700;
    cursor: pointer;
    transition: all 0.14s ease;
    display: inline-flex;
    align-items: center;
    gap: 5px;
  }}
  .base-tab:hover {{ color: #FFFFFF; background: rgba(255,255,255,0.08); }}
  .base-tab.active {{
    background: var(--teal);
    color: #FFFFFF;
    box-shadow: 0 1px 6px rgba(0, 153, 155, 0.45);
  }}
  .base-tab .tab-cnt {{
    background: rgba(0,0,0,0.25);
    padding: 0 6px;
    border-radius: 10px;
    font-size: 11px;
  }}

  .controls-row {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 7px;
    margin-top: 9px;
  }}
  .quick-toggle {{
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background: #C00000;
    color: #FFF;
    padding: 4px 10px;
    border-radius: 6px;
    font-size: 12px;
    font-weight: 700;
    cursor: pointer;
    user-select: none;
  }}
  .box-toggle {{
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background: #2C3A47;
    border: 1px solid #536778;
    color: #FFF;
    padding: 4px 9px;
    border-radius: 6px;
    font-size: 12px;
    cursor: pointer;
    user-select: none;
  }}
  .quick-toggle input, .box-toggle input {{ width: 14px; height: 14px; cursor: pointer; }}
  .filter-btn {{
    border: 1px solid rgba(255,255,255,0.22);
    background: rgba(255,255,255,0.08);
    color: #E5EDF2;
    padding: 4px 10px;
    border-radius: 15px;
    font-size: 12px;
    cursor: pointer;
  }}
  .filter-btn:hover {{ background: rgba(255,255,255,0.18); }}
  .filter-btn.active {{
    background: var(--teal);
    border-color: var(--teal);
    color: #FFFFFF;
    font-weight: 700;
  }}
  .search-box {{
    margin-left: auto;
    padding: 4px 10px;
    border-radius: 6px;
    border: 1px solid #485866;
    background: #27333D;
    color: #FFFFFF;
    font-size: 12px;
    width: 190px;
  }}
  .search-box::placeholder {{ color: #90A4B2; }}

  .nav-rail {{
    display: flex;
    flex-wrap: wrap;
    gap: 4px;
    margin-top: 8px;
    padding-top: 7px;
    border-top: 1px solid rgba(255,255,255,0.1);
  }}
  .nav-dot {{
    display: inline-block;
    min-width: 24px;
    padding: 0 3px;
    height: 20px;
    line-height: 20px;
    text-align: center;
    border-radius: 4px;
    font-size: 11px;
    font-weight: 700;
    color: #FFF;
    text-decoration: none;
  }}
  .dot-modified {{ background: #C00000; }}
  .dot-style {{ background: #7C3AED; }}
  .dot-extra {{ background: #008082; }}
  .dot-new {{ background: #D97706; }}
  .dot-deleted {{ background: #7F1D1D; }}
  .dot-unchanged {{ background: #52616E; }}
  .nav-dot.hidden-dot {{ opacity: 0.14; pointer-events: none; }}

  .container {{
    max-width: 1580px;
    margin: 16px auto 48px;
    padding: 0 18px;
  }}
  .visible-banner {{
    font-size: 13px;
    color: #4A5568;
    margin-bottom: 12px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 8px;
  }}
  .slide-card {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    margin-bottom: 22px;
    overflow: hidden;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
    scroll-margin-top: 150px;
  }}
  .slide-card.card-deleted {{
    border-color: #FCA5A5;
  }}
  .card-head {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 8px;
    padding: 9px 16px;
    background: #F8FAFC;
    border-bottom: 1px solid var(--border);
  }}
  .head-left {{ display: flex; align-items: center; gap: 9px; flex-wrap: wrap; }}
  .page-num {{ font-size: 16px; font-weight: 800; color: #1B242B; }}
  .kind-tag {{
    padding: 2px 10px;
    border-radius: 12px;
    font-size: 12px;
    font-weight: 700;
    color: #FFFFFF;
  }}
  .tag-modified {{ background: #C00000; }}
  .tag-style {{ background: #7C3AED; }}
  .tag-extra {{ background: #008082; }}
  .tag-new {{ background: #D97706; }}
  .tag-deleted {{ background: #7F1D1D; }}
  .tag-unchanged {{ background: #64748B; }}
  .orig-ref {{ font-size: 13px; color: #52616E; }}
  .cnt-pill {{
    font-size: 12px;
    color: #B91C1C;
    background: #FEF2F2;
    border: 1px solid #FECACA;
    padding: 1px 8px;
    border-radius: 10px;
    font-weight: 600;
  }}
  .head-right {{ font-size: 12px; color: #7B8A97; }}

  .visual-compare {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 14px;
    padding: 14px 16px;
    background: #EEF2F5;
  }}
  .pane {{
    background: #FFFFFF;
    border: 1px solid #D5DEE4;
    border-radius: 6px;
    overflow: hidden;
    display: flex;
    flex-direction: column;
  }}
  .pane-label {{
    padding: 5px 10px;
    font-size: 12px;
    font-weight: 700;
    border-bottom: 1px solid #E5EBEF;
  }}
  .left-lbl {{ background: #F4F6F8; color: #475569; }}
  .right-lbl {{ background: #EAF7F7; color: #007A7C; }}
  .right-lbl.del-lbl {{ background: #FEF2F2; color: #991B1B; }}

  .img-stage {{
    position: relative;
    width: 100%;
    cursor: zoom-in;
    overflow: hidden;
  }}
  .slide-img {{
    width: 100%;
    height: auto;
    display: block;
  }}
  .overlay-layer {{
    position: absolute;
    inset: 0;
    pointer-events: none;
  }}
  body.hide-boxes .overlay-layer {{ display: none; }}
  .hl-box {{
    position: absolute;
    border: 2px dashed #DC2626;
    background: rgba(220, 38, 38, 0.08);
    border-radius: 3px;
    pointer-events: auto;
    cursor: pointer;
    transition: background 0.14s ease, box-shadow 0.14s ease;
  }}
  .hl-box.hl-ref {{
    border: 2px dashed rgba(220, 38, 38, 0.72);
    background: rgba(220, 38, 38, 0.05);
  }}
  .hl-box.hl-del {{
    border: 2px solid #B91C1C;
    background: rgba(185, 28, 28, 0.14);
  }}
  .hl-box:hover, .hl-box.active-hl {{
    border: 2.5px solid #DC2626;
    background: rgba(220, 38, 38, 0.22);
    box-shadow: 0 0 0 3px rgba(220, 38, 38, 0.26);
    z-index: 20;
  }}
  .hl-tag {{
    position: absolute;
    top: -17px;
    left: -2px;
    background: #DC2626;
    color: #FFFFFF;
    font-size: 10px;
    font-weight: 700;
    line-height: 15px;
    padding: 0 5px;
    border-radius: 3px 3px 3px 0;
    white-space: nowrap;
    box-shadow: 0 1px 3px rgba(0,0,0,0.22);
  }}
  .hl-tag.inside {{
    top: 1px;
    left: 1px;
    border-radius: 2px;
  }}
  .hl-box.hl-ref .hl-tag {{ background: rgba(185, 28, 28, 0.88); }}

  .empty-pane-box {{
    flex: 1;
    min-height: 260px;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    color: #94A3B8;
    font-size: 16px;
    font-weight: 700;
    background: repeating-linear-gradient(45deg, #F8FAFC, #F8FAFC 12px, #F1F5F9 12px, #F1F5F9 24px);
    text-align: center;
    padding: 20px;
  }}
  .empty-pane-box.del-box {{
    color: #B91C1C;
    background: repeating-linear-gradient(45deg, #FEF2F2, #FEF2F2 12px, #FEE2E2 12px, #FEE2E2 24px);
  }}
  .empty-pane-box span {{ font-size: 12.5px; font-weight: 400; margin-top: 6px; }}

  .text-diff-area {{
    padding: 12px 16px 15px;
    border-top: 1px solid var(--border);
  }}
  .diff-header {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 8px;
    font-size: 12.5px;
    font-weight: 700;
    color: #334155;
    margin-bottom: 9px;
  }}
  .legend del {{
    background: #FEE2E2;
    color: #B91C1C;
    text-decoration: line-through;
    padding: 1px 5px;
    border-radius: 3px;
  }}
  .legend ins {{
    background: #DCFCE7;
    color: #166534;
    text-decoration: none;
    font-weight: 700;
    padding: 1px 5px;
    border-radius: 3px;
  }}
  .diff-item {{
    display: flex;
    align-items: flex-start;
    gap: 10px;
    padding: 8px 11px;
    margin-bottom: 7px;
    background: #FAFBFD;
    border: 1px solid #E5EBEF;
    border-left: 3.5px solid #DC2626;
    border-radius: 5px;
    font-size: 13.5px;
    cursor: pointer;
    transition: background 0.14s ease, border-color 0.14s ease;
  }}
  .diff-item:hover, .diff-item.active-row {{
    background: #FFF5F5;
    border-color: #FCA5A5;
  }}
  .diff-badge {{
    flex: 0 0 auto;
    min-width: 58px;
    text-align: center;
    padding: 1px 7px;
    border-radius: 4px;
    font-size: 11.5px;
    font-weight: 700;
    background: #DC2626;
    color: #FFFFFF;
    margin-top: 2px;
  }}
  .diff-badge.del-b {{ background: #991B1B; }}
  .diff-badge.add-b {{ background: #15803D; }}
  .diff-body {{ flex: 1; word-break: break-word; }}
  .diff-body del {{
    background: #FEE2E2;
    color: #B91C1C;
    text-decoration: line-through;
    padding: 0 2px;
    border-radius: 2px;
  }}
  .diff-body ins {{
    background: #DCFCE7;
    color: #166534;
    text-decoration: none;
    font-weight: 700;
    padding: 0 2px;
    border-radius: 2px;
  }}
  .diff-clean {{
    font-size: 13px;
    color: #0F766E;
    background: #F0FDFA;
    border: 1px solid #CCFBF1;
    padding: 8px 12px;
    border-radius: 6px;
  }}
  .note-box {{
    font-size: 13px;
    color: #1E293B;
    background: #FFFBEB;
    border: 1px solid #FDE68A;
    padding: 8px 12px;
    border-radius: 6px;
    margin-bottom: 8px;
  }}
  .note-box.style-note {{
    background: #F5F3FF;
    border-color: #DDD6FE;
    color: #4C1D95;
  }}
  .note-box.del-note {{
    background: #FEF2F2;
    border-color: #FECACA;
    color: #7F1D1D;
  }}
  .diff-new-preview {{
    font-size: 12.5px;
    color: #475569;
    background: #F8FAFC;
    border: 1px solid #E2E8F0;
    border-radius: 6px;
    padding: 9px 12px;
  }}
  .diff-sub-label {{ font-weight: 700; color: #0F172A; margin-bottom: 4px; }}

  .lightbox {{
    display: none;
    position: fixed;
    inset: 0;
    z-index: 999;
    background: rgba(15, 23, 42, 0.92);
    align-items: center;
    justify-content: center;
    flex-direction: column;
    padding: 20px;
  }}
  .lightbox.open {{ display: flex; }}
  .lightbox-stage {{
    position: relative;
    max-width: 92vw;
    max-height: 84vh;
    display: inline-block;
  }}
  .lightbox-stage img {{
    max-width: 92vw;
    max-height: 84vh;
    display: block;
    border-radius: 6px;
    box-shadow: 0 12px 40px rgba(0,0,0,0.5);
  }}
  .lightbox-cap {{
    color: #E2E8F0;
    margin-top: 10px;
    font-size: 14px;
    font-weight: 600;
  }}
  @media (max-width: 980px) {{
    .visual-compare {{ grid-template-columns: 1fr; }}
  }}
</style>
</head>
<body>
<header class="topbar">
  <div class="top-row">
    <div class="title-wrap">
      <h1 id="pageTitle">{html.escape(page_title)}</h1>
      <div class="sub" id="subTitle"></div>
    </div>
    <div class="baseline-switch" id="baselineSwitch" style="display:none;"></div>
  </div>
  <div class="controls-row" id="controlsRow"></div>
  <div class="nav-rail" id="navRail"></div>
</header>

<main class="container">
  <div class="visible-banner">
    <span id="visibleCount"></span>
    <span>操作提示：顶部可一键切换对比基准；悬停或点击下方「变动N」可高亮上方对应红框，点击图片可带红框高清放大。</span>
  </div>
  <div id="cardsHost"></div>
</main>

<div class="lightbox" id="lightbox" onclick="closeZoom()">
  <div class="lightbox-stage" id="lightboxStage" onclick="event.stopPropagation()"></div>
  <div class="lightbox-cap" id="zoomCap"></div>
</div>

<script>
const IMG_POOL = {pool_json};
const DATA = {payload_json};

const KIND_META = {{
  modified: ['有文字改动', 'tag-modified'],
  style: ['仅样式/图片变化', 'tag-style'],
  extra: ['补充源融合', 'tag-extra'],
  new: ['纯新增页', 'tag-new'],
  deleted: ['已删除页', 'tag-deleted'],
  unchanged: ['无改动', 'tag-unchanged'],
}};

let activeMode = DATA.defaultMode;
let activeCat = 'all';
let onlyChanged = false;
let showBoxes = true;
let searchQuery = '';

function escHtml(s) {{
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}}

function renderBaselineSwitch() {{
  const keys = DATA.modeOrder;
  const host = document.getElementById('baselineSwitch');
  if (keys.length <= 1) {{
    host.style.display = 'none';
    return;
  }}
  host.style.display = 'inline-flex';
  host.innerHTML = keys.map(k => {{
    const m = DATA.modes[k];
    const chgCnt = m.counts.modified + m.counts.style + m.counts.new + m.counts.deleted + m.counts.extra;
    return `<button class="base-tab ${{k === activeMode ? 'active' : ''}}" onclick="switchMode('${{k}}')">${{escHtml(m.title)}} <span class="tab-cnt">${{chgCnt}}页变动</span></button>`;
  }}).join('');
}}

function renderControls(mode) {{
  const c = mode.counts;
  const total = mode.entries.length;
  const chgTotal = c.modified + c.style + c.new + c.deleted + c.extra;
  const btns = [
    ['all', `全部 (${{total}})`],
    ['modified', `有文字改动 (${{c.modified}})`],
  ];
  if (c.style > 0) btns.push(['style', `仅样式/图片变化 (${{c.style}})`]);
  if (c.extra > 0) btns.push(['extra', `补充源融合 (${{c.extra}})`]);
  if (c.new > 0) btns.push(['new', `纯新增 (${{c.new}})`]);
  if (c.deleted > 0) btns.push(['deleted', `已删除 (${{c.deleted}})`]);
  btns.push(['unchanged', `无改动 (${{c.unchanged}})`]);

  document.getElementById('controlsRow').innerHTML = `
    <label class="quick-toggle">
      <input type="checkbox" id="onlyChangedChk" ${{onlyChanged ? 'checked' : ''}} onchange="onOnlyChanged(this.checked)">
      只看有变动页（${{chgTotal}}页）
    </label>
    <label class="box-toggle">
      <input type="checkbox" id="boxChk" ${{showBoxes ? 'checked' : ''}} onchange="onToggleBoxes(this.checked)">
      显示红框标号
    </label>
    ${{btns.map(([cat, lbl]) => `<button class="filter-btn ${{(!onlyChanged && activeCat === cat) ? 'active' : ''}}" data-cat="${{cat}}" onclick="setCat('${{cat}}')">${{lbl}}</button>`).join('')}}
    <input type="text" id="searchInput" class="search-box" value="${{escHtml(searchQuery)}}" placeholder="搜索页码或关键词..." oninput="onSearch(this.value)">
  `;
}}

function buildOverlayHtml(boxes, cardId, side) {{
  return boxes.map(b => {{
    const [lp, tp, wp, hp] = b.pct;
    const cls = b.st === 'deleted' ? 'hl-box hl-del' : (side === 'left' ? 'hl-box hl-ref' : 'hl-box');
    const tagCls = tp < 4.5 ? 'hl-tag inside' : 'hl-tag';
    return `<div class="${{cls}}" data-card="${{cardId}}" data-idx="${{b.idx}}" style="left:${{lp}}%;top:${{tp}}%;width:${{wp}}%;height:${{hp}}%;" onclick="event.stopPropagation(); scrollToDiff('${{cardId}}', ${{b.idx}})" title="点击定位下方 ${{escHtml(b.lbl)}}"><span class="${{tagCls}}">${{escHtml(b.lbl)}}</span></div>`;
  }}).join('');
}}

function renderActiveMode() {{
  const mode = DATA.modes[activeMode];
  document.getElementById('subTitle').textContent =
    `当前基线：${{mode.title}} ｜ 左：${{mode.oldName}}（${{mode.oldSlideCount}}页） ⇄ 右：${{mode.newName}}（${{mode.newSlideCount}}页）`;
  renderBaselineSwitch();
  renderControls(mode);

  // Jump rail
  document.getElementById('navRail').innerHTML = mode.entries.map(e => {{
    const [kl] = KIND_META[e.kind];
    return `<a href="#${{e.id}}" class="nav-dot dot-${{e.kind}}" data-card="${{e.id}}" title="${{escHtml(e.pageLabel)}} ${{kl}}">${{escHtml(e.dotLabel)}}</a>`;
  }}).join('');

  // Slide cards
  document.getElementById('cardsHost').innerHTML = mode.entries.map(e => {{
    const [kLbl, kCls] = KIND_META[e.kind];
    const chgBadge = e.diffs.length > 0 ? `<span class="cnt-pill">共 ${{e.diffs.length}} 处变动（红框序号一一对应）</span>` : '';
    const leftPane = e.leftImgId
      ? `<div class="img-stage" onclick="openZoom(this, '${{escHtml(e.leftLabel).replace(/'/g, "\\\\'")}}')"><img src="${{IMG_POOL[e.leftImgId]}}" alt="${{escHtml(e.leftLabel)}}" class="slide-img" loading="lazy"><div class="overlay-layer">${{buildOverlayHtml(e.leftBoxes, e.id, 'left')}}</div></div>`
      : `<div class="empty-pane-box">${{escHtml(e.leftLabel)}}<br><span>（新增页面）</span></div>`;
    const rightPane = e.rightImgId
      ? `<div class="img-stage" onclick="openZoom(this, '${{escHtml(e.rightLabel).replace(/'/g, "\\\\'")}}')"><img src="${{IMG_POOL[e.rightImgId]}}" alt="${{escHtml(e.rightLabel)}}" class="slide-img" loading="lazy"><div class="overlay-layer">${{buildOverlayHtml(e.rightBoxes, e.id, 'right')}}</div></div>`
      : `<div class="empty-pane-box del-box">本版已删除此页<br><span>（左侧为旧版原页，供核对防误删）</span></div>`;

    let diffBody = '';
    if (e.kind === 'unchanged') {{
      diffBody = `<div class="diff-clean">✓ 与「${{escHtml(mode.oldLabel)}}」对应页完全一致，文字、对象与画面均无改动。</div>`;
    }} else if (e.kind === 'style') {{
      diffBody = `<div class="note-box style-note"><b>仅样式/图片变化：</b>${{escHtml(e.note)}}</div>`;
    }} else if (e.kind === 'deleted') {{
      const prevHtml = e.preview.length ? `<div class="diff-new-preview"><div class="diff-sub-label">被删除旧页主要内容：</div>${{e.preview.map(escHtml).join('<br>')}}</div>` : '';
      diffBody = `<div class="note-box del-note"><b>删除说明：</b>${{escHtml(e.note)}}</div>${{prevHtml}}`;
    }} else if (e.kind === 'new') {{
      const prevHtml = e.preview.length ? `<div class="diff-new-preview"><div class="diff-sub-label">新增页面主要内容：</div>${{e.preview.map(escHtml).join('<br>')}}</div>` : '';
      diffBody = `<div class="note-box"><b>新增说明：</b>${{escHtml(e.note)}}</div>${{prevHtml}}`;
    }} else if (e.diffs.length === 0) {{
      diffBody = `<div class="diff-clean">✓ 与参考源文字完全一致。</div>`;
    }} else {{
      diffBody = e.diffs.map(d => {{
        const bCls = d.st === 'deleted' ? 'diff-badge del-b' : (d.st === 'added' ? 'diff-badge add-b' : 'diff-badge');
        return `<div class="diff-item" id="${{e.id}}-diff-${{d.idx}}" onmouseenter="highlightBox('${{e.id}}', ${{d.idx}}, true)" onmouseleave="highlightBox('${{e.id}}', ${{d.idx}}, false)" onclick="pulseBox('${{e.id}}', ${{d.idx}})"><div class="${{bCls}}">${{escHtml(d.badge)}}</div><div class="diff-body">${{d.html}}</div></div>`;
      }}).join('');
    }}

    const showLegend = e.diffs.length > 0;
    return `
      <section class="slide-card ${{e.kind === 'deleted' ? 'card-deleted' : ''}}" id="${{e.id}}" data-kind="${{e.kind}}" data-search="${{escHtml(e.search)}}">
        <div class="card-head">
          <div class="head-left">
            <span class="page-num">${{escHtml(e.pageLabel)}}</span>
            <span class="kind-tag ${{kCls}}">${{kLbl}}</span>
            <span class="orig-ref">对照：${{escHtml(e.origRef)}}</span>
            ${{chgBadge}}
          </div>
          <div class="head-right">${{showLegend ? '悬停/点击下方“变动N”高亮上方对应红框 · 点击图片放大' : '点击图片高清放大'}}</div>
        </div>
        <div class="visual-compare">
          <div class="pane">
            <div class="pane-label left-lbl">${{escHtml(e.leftLabel)}}</div>
            ${{leftPane}}
          </div>
          <div class="pane">
            <div class="pane-label right-lbl ${{e.kind === 'deleted' ? 'del-lbl' : ''}}">${{escHtml(e.rightLabel)}}</div>
            ${{rightPane}}
          </div>
        </div>
        <div class="text-diff-area">
          ${{showLegend ? '<div class="diff-header"><span>红删绿增逐字对比（程序从 PPTX 实测直出）</span><span class="legend"><del>红底删除线 = 删除原字</del> &nbsp; <ins>绿底加粗 = 新增/改写</ins></span></div>' : ''}}
          ${{diffBody}}
        </div>
      </section>
    `;
  }}).join('');

  applyFilter();
}}

function switchMode(modeKey) {{
  if (modeKey === activeMode) return;
  activeMode = modeKey;
  activeCat = 'all';
  renderActiveMode();
  window.scrollTo({{ top: 0, behavior: 'smooth' }});
}}

function setCat(cat) {{
  activeCat = cat;
  onlyChanged = false;
  const chk = document.getElementById('onlyChangedChk');
  if (chk) chk.checked = false;
  document.querySelectorAll('.filter-btn').forEach(b => b.classList.toggle('active', b.dataset.cat === cat));
  applyFilter();
}}

function onOnlyChanged(checked) {{
  onlyChanged = checked;
  if (checked) {{
    activeCat = 'all';
    document.querySelectorAll('.filter-btn').forEach(b => b.classList.remove('active'));
  }} else {{
    document.querySelectorAll('.filter-btn').forEach(b => b.classList.toggle('active', b.dataset.cat === activeCat));
  }}
  applyFilter();
}}

function onToggleBoxes(checked) {{
  showBoxes = checked;
  document.body.classList.toggle('hide-boxes', !checked);
}}

function onSearch(val) {{
  searchQuery = val;
  applyFilter();
}}

function applyFilter() {{
  const q = searchQuery.trim().toLowerCase();
  const cards = document.querySelectorAll('.slide-card');
  const dots = document.querySelectorAll('.nav-dot');
  let shown = 0;
  cards.forEach((c, idx) => {{
    const k = c.dataset.kind;
    let ok = true;
    if (onlyChanged) {{
      ok = (k !== 'unchanged');
    }} else if (activeCat !== 'all') {{
      ok = (k === activeCat);
    }}
    if (ok && q) {{
      ok = c.dataset.search.includes(q);
    }}
    c.style.display = ok ? '' : 'none';
    if (dots[idx]) dots[idx].classList.toggle('hidden-dot', !ok);
    if (ok) shown++;
  }});
  document.getElementById('visibleCount').textContent = `当前显示：${{shown}} / ${{cards.length}} 张页面卡片`;
}}

function highlightBox(cardId, idx, on) {{
  document.querySelectorAll(`.hl-box[data-card="${{cardId}}"][data-idx="${{idx}}"]`).forEach(el => {{
    el.classList.toggle('active-hl', on);
  }});
}}

function pulseBox(cardId, idx) {{
  document.querySelectorAll('.hl-box.active-hl').forEach(el => el.classList.remove('active-hl'));
  document.querySelectorAll('.diff-item.active-row').forEach(el => el.classList.remove('active-row'));
  const row = document.getElementById(`${{cardId}}-diff-${{idx}}`);
  if (row) row.classList.add('active-row');
  highlightBox(cardId, idx, true);
}}

function scrollToDiff(cardId, idx) {{
  pulseBox(cardId, idx);
  const row = document.getElementById(`${{cardId}}-diff-${{idx}}`);
  if (row) row.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
}}

function openZoom(stageEl, cap) {{
  const host = document.getElementById('lightboxStage');
  host.innerHTML = stageEl.innerHTML;
  document.getElementById('zoomCap').textContent = cap + '（点击空白处或按 ESC 关闭）';
  document.getElementById('lightbox').classList.add('open');
}}

function closeZoom() {{
  document.getElementById('lightbox').classList.remove('open');
}}

document.addEventListener('keydown', e => {{ if (e.key === 'Escape') closeZoom(); }});
renderActiveMode();
</script>
</body>
</html>
"""


# ---------------------------------------------------------------------------
# Output Path Guard & Main CLI
# ---------------------------------------------------------------------------

def resolve_non_overwriting_path(desired: pathlib.Path, overwrite: bool = False) -> pathlib.Path:
    if overwrite or not desired.exists():
        return desired
    stem = desired.stem
    suffix = desired.suffix
    idx = 2
    while True:
        cand = desired.with_name(f"{stem}_{idx}{suffix}")
        if not cand.exists():
            return cand
        idx += 1


def infer_short_label(path: pathlib.Path, fallback: str) -> str:
    m = re.search(r"_(V\d+(?:\.\d+)?)\b", path.stem, re.I)
    if m:
        return f"{fallback} {m.group(1).upper()}"
    return fallback


def parse_args() -> argparse.Namespace:
    ap = argparse.ArgumentParser(description="Generate single-file offline dual-baseline PPTX diff HTML.")
    ap.add_argument("--base", required=True, help="初版 PPTX 路径")
    ap.add_argument("--prev", default="", help="上一轮 PPTX 路径（可选；省略或与初版相同时自动降级为双版本）")
    ap.add_argument("--new", required=True, help="最新版 PPTX 路径")
    ap.add_argument("--base-label", default="", help="初版显示名称")
    ap.add_argument("--prev-label", default="", help="上一轮显示名称")
    ap.add_argument("--new-label", default="", help="最新版显示名称")
    ap.add_argument("--title", default="", help="HTML 页面标题")
    ap.add_argument("--plan", default="", help="可选：ppt-master page_plan.json（仅用于与初版映射）")
    ap.add_argument("--extra-sources-json", default="", help="可选：多源初版补充映射 JSON 文件")
    ap.add_argument("--output", default="", help="输出 HTML 路径（默认落在最新版同目录）")
    ap.add_argument("--overwrite", action="store_true", help="允许覆写目标 HTML（默认自动顺延 _2 避免覆写）")
    ap.add_argument("--cache-dir", default="", help="PNG 渲染缓存目录")
    ap.add_argument("--render-script", default="", help="可选：外部 PPTX->PNG 渲染脚本路径（接受 <pptx> --outdir <dir> --dpi <dpi>）")
    ap.add_argument("--dpi", type=int, default=115, help="渲染 DPI（默认 115）")
    ap.add_argument("--max-width", type=int, default=1120, help="嵌入图片最大宽度 px（默认 1120）")
    ap.add_argument("--jpeg-quality", type=int, default=82, help="JPEG 压缩质量（默认 82）")
    ap.add_argument("--pixel-threshold", type=float, default=0.0025, help="仅样式/图片变化像素阈值（默认 0.0025，即 0.25%）")
    ap.add_argument("--json-summary", default="", help="输出结构化自检摘要 JSON 路径")
    return ap.parse_args()


def main():
    args = parse_args()
    base_path = pathlib.Path(args.base).resolve()
    new_path = pathlib.Path(args.new).resolve()
    prev_path = pathlib.Path(args.prev).resolve() if args.prev else None

    assert base_path.exists(), f"Base PPTX not found: {base_path}"
    assert new_path.exists(), f"New PPTX not found: {new_path}"
    if prev_path:
        assert prev_path.exists(), f"Prev PPTX not found: {prev_path}"
        if prev_path == base_path or file_md5(prev_path) == file_md5(base_path):
            print("[INFO] --prev is identical to --base; auto-degrading to 2-version mode.", flush=True)
            prev_path = None

    cache_dir = pathlib.Path(args.cache_dir) if args.cache_dir else (pathlib.Path(tempfile.gettempdir()) / "pptx_compare_png_cache")
    cache_dir.mkdir(parents=True, exist_ok=True)
    img_pool = ImagePool(max_w=args.max_width, quality=args.jpeg_quality)

    rs_arg = args.render_script or os.environ.get("PPTX_COMPARE_RENDER_SCRIPT", "").strip()
    render_script = pathlib.Path(rs_arg).resolve() if rs_arg else None
    if render_script is not None:
        assert render_script.exists(), f"Render script not found: {render_script}"

    base_label = args.base_label or "初版"
    prev_label = args.prev_label or (infer_short_label(prev_path, "上一轮") if prev_path else "上一轮")
    new_label = args.new_label or infer_short_label(new_path, "新版")

    new_deck = DeckBundle(new_path, new_label, cache_dir, img_pool, args.dpi, render_script=render_script)
    base_deck = DeckBundle(base_path, base_label, cache_dir, img_pool, args.dpi, render_script=render_script)
    prev_deck = DeckBundle(prev_path, prev_label, cache_dir, img_pool, args.dpi, render_script=render_script) if prev_path else None

    plan_pages = None
    if args.plan:
        plan_p = pathlib.Path(args.plan)
        assert plan_p.exists(), f"Plan file not found: {plan_p}"
        plan_pages = json.loads(plan_p.read_text(encoding="utf-8")).get("pages")

    extra_sources = []
    if args.extra_sources_json:
        es_p = pathlib.Path(args.extra_sources_json)
        assert es_p.exists(), f"Extra sources JSON not found: {es_p}"
        for raw_es in json.loads(es_p.read_text(encoding="utf-8")):
            ep = pathlib.Path(raw_es["path"]).resolve()
            assert ep.exists(), f"Extra source PPTX not found: {ep}"
            extra_sources.append({
                "bundle": DeckBundle(ep, raw_es.get("label", ep.stem), cache_dir, img_pool, args.dpi, render_script=render_script),
                "map": raw_es.get("map", {}),
                "mode": raw_es.get("mode", "diff"),
                "notes": raw_es.get("notes", {}),
            })

    modes: dict[str, Any] = {}
    mode_order: list[str] = []

    if prev_deck is not None:
        modes["prev"] = build_mode_data(
            mode_key="prev",
            mode_title=f"对比上一轮（{prev_deck.label}）",
            old_deck=prev_deck,
            new_deck=new_deck,
            img_pool=img_pool,
            pixel_threshold=args.pixel_threshold,
            plan_pages=None,  # Always auto-align vs prev so inserted/deleted slides are caught faithfully
            extra_sources=None,
        )
        mode_order.append("prev")

    modes["base"] = build_mode_data(
        mode_key="base",
        mode_title=f"对比初版（{base_deck.label}）",
        old_deck=base_deck,
        new_deck=new_deck,
        img_pool=img_pool,
        pixel_threshold=args.pixel_threshold,
        plan_pages=plan_pages,
        extra_sources=extra_sources or None,
    )
    mode_order.append("base")

    default_mode = "prev" if "prev" in modes else "base"
    page_title = args.title or f"{new_path.stem} — 版本左右分屏红框逐字对比"

    payload = {
        "defaultMode": default_mode,
        "modeOrder": mode_order,
        "modes": modes,
    }
    html_str = render_html(payload, img_pool.pool, page_title)

    desired_out = pathlib.Path(args.output) if args.output else (new_path.parent / f"{new_path.stem}_版本对比.html")
    out_path = resolve_non_overwriting_path(desired_out, overwrite=args.overwrite)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(html_str, encoding="utf-8")

    # Verify all referenced imgIds exist in IMG_POOL
    missing_imgs = []
    for mk, mdata in modes.items():
        for e in mdata["entries"]:
            for k in ("leftImgId", "rightImgId"):
                iid = e[k]
                if iid and iid not in img_pool.pool:
                    missing_imgs.append((mk, e["id"], iid))
    assert not missing_imgs, f"Missing images in pool: {missing_imgs}"

    summary = {
        "output": str(out_path),
        "size_mb": round(out_path.stat().st_size / 1048576.0, 2),
        "unique_images_embedded": len(img_pool.pool),
        "default_mode": default_mode,
        "base": str(base_path),
        "prev": str(prev_path) if prev_path else None,
        "new": str(new_path),
        "modes": {
            mk: {
                "title": md["title"],
                "cards": len(md["entries"]),
                "counts": md["counts"],
                "deleted_pages": [e["pageLabel"] for e in md["entries"] if e["kind"] == "deleted"],
                "style_only_pages": [f"{e['pageLabel']}({e['pixelPct']}%)" for e in md["entries"] if e["kind"] == "style"],
                "modified_pages": [f"{e['pageLabel']}({len(e['diffs'])}处)" for e in md["entries"] if e["kind"] == "modified"],
            }
            for mk, md in modes.items()
        },
    }
    if args.json_summary:
        sp = pathlib.Path(args.json_summary)
        sp.parent.mkdir(parents=True, exist_ok=True)
        sp.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(summary, ensure_ascii=False, indent=2), flush=True)


if __name__ == "__main__":
    main()
