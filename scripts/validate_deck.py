#!/usr/bin/env python3
"""Mechanical deck QA: out-of-bounds shapes, likely text overflow, empty slides,
residual placeholder text, and (with slides.json) data slides missing a source.
Usage: validate_deck.py deck.pptx [slides.json]"""
import json
import sys
from pptx import Presentation
from pptx.util import Emu

EMU_IN = 914400
PLACEHOLDERS = ("lorem", "placeholder", "todo", "xxx", "点击添加", "单击此处")

def est_lines(text, width_in, size_pt):
    if not text.strip():
        return 0
    lines = 0
    for para in text.split("\n"):
        w = sum(size_pt / 72 * (0.95 if ord(c) > 0x2E7F else 0.55) for c in para)
        lines += max(1, -(-int(w * 100) // max(int(width_in * 100), 1)))
    return lines

DATA_TYPES = ("hero_cards", "chart_insight", "table", "bigstat", "progress", "funnel")

def check_sources(slides_json):
    with open(slides_json, encoding="utf-8") as f:
        data = json.load(f)
    issues = []
    if not data.get("sources"):
        issues.append("slides.json: no top-level 'sources' (record source file/period/caliber)")
    for i, s in enumerate(data.get("slides", []), 1):
        if s.get("type") in DATA_TYPES and not (s.get("footer") or s.get("source")):
            issues.append(f"p{i}: data slide ({s.get('type')}) missing footer/source provenance")
    return issues

def main(path, slides_json=None):
    prs = Presentation(path)
    W, H = prs.slide_width / EMU_IN, prs.slide_height / EMU_IN
    issues = []
    for i, slide in enumerate(prs.slides, 1):
        texts = []
        for sh in slide.shapes:
            try:
                x, y = sh.left / EMU_IN, sh.top / EMU_IN
                w, h = sh.width / EMU_IN, sh.height / EMU_IN
            except Exception:
                continue
            # decorative shapes bleed off-edge by design; only flag TEXT out of bounds
            if sh.has_text_frame and sh.text_frame.text.strip():
                if x < -0.05 or y < -0.05 or x + w > W + 0.15 or y + h > H + 0.15:
                    issues.append(f"p{i}: text out of bounds '{sh.text_frame.text[:20]}' ({x:.1f},{y:.1f},{w:.1f}x{h:.1f})")
            if not sh.has_text_frame:
                continue
            for para in sh.text_frame.paragraphs:
                t = "".join(r.text for r in para.runs)
                if not t.strip():
                    continue
                texts.append(t)
                size = max([(r.font.size.pt if r.font.size else 18) for r in para.runs] or [18])
                lines = est_lines(t, w, size)
                need = lines * size / 72 * 1.3
                if need > h + 0.35 and h > 0.2:
                    issues.append(f"p{i}: possible overflow '{t[:24]}…' needs ~{need:.1f}in box {h:.1f}in")
                low = t.lower()
                for ph in PLACEHOLDERS:
                    if ph in low:
                        issues.append(f"p{i}: residual placeholder '{t[:30]}'")
        if not texts:
            issues.append(f"p{i}: no text (empty slide?)")
    if slides_json:
        issues += check_sources(slides_json)
    if issues:
        print(f"{len(issues)} issue(s):")
        for s in issues:
            print(" -", s)
        return 1
    print(f"OK: {len(prs.slides.__iter__.__self__._sldIdLst)} slides, no mechanical issues")
    return 0

if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None))
