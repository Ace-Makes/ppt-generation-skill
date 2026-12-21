#!/usr/bin/env python3
"""Mechanical deck QA: out-of-bounds shapes, likely text overflow, empty slides,
residual placeholder text, and (with slides.json) data slides missing a source.
Usage: validate_deck.py deck.pptx [slides.json]"""
import json
import sys
from pptx import Presentation
from pptx.util import Emu

EMU_IN = 914400
PLACEHOLDERS = ("lorem", "placeholder", "todo", "xxx", "点击添加", "单击此处",
                "thank you", "t h a n k", "待填写", "示例文本")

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

CN_NUM = {"一":1,"二":2,"两":2,"三":3,"四":4,"五":5,"六":6,"七":7,"八":8,"九":9,"十":10}
COUNT_FIELD = {"kpi":"cards","hero_cards":"cards","flow":"steps","stairs":"steps",
               "bullets":"points","toc":"items","bento":"cells","matrix":"cells",
               "timeline":"items","pyramid":"layers","funnel":"stages",
               "table":"rows","progress":"rows","chart_insight":"categories","chart":"categories"}

def _cn_to_int(tok):
    if tok.isdigit():
        return int(tok)
    if tok == "十":
        return 10
    if tok.startswith("十") and len(tok) == 2:
        return 10 + CN_NUM.get(tok[1], 0)
    if tok.endswith("十") and len(tok) == 2:
        return CN_NUM.get(tok[0], 0) * 10
    return CN_NUM.get(tok)

def check_consistency(data):
    """内容一致性：标题条目数 vs 实际条目、占比合计、donut 标注占比 vs 计算占比。"""
    import re
    issues = []
    for i, s in enumerate(data.get("slides", []), 1):
        title = s.get("title", "")
        field = COUNT_FIELD.get(s.get("type"))
        if field and isinstance(s.get(field), list):
            m = re.search(r"([一二两三四五六七八九十\d]+)\s*(项|步|个|部分|条|类|种|象限|大)", title)
            if m:
                claimed = _cn_to_int(m.group(1))
                actual = len(s[field])
                if claimed and claimed != actual:
                    issues.append(f"p{i}: title claims {claimed}{m.group(2)} but slide has {actual} {field} ('{title[:30]}')")
        if s.get("type") == "table":
            headers = s.get("headers", [])
            for j, htxt in enumerate(headers):
                if any(k in str(htxt) for k in ("占比", "比例", "份额")):
                    total = 0.0; seen = 0
                    for row in s.get("rows", []):
                        if row and str(row[0]).strip() in ("合计", "总计", "总和"):
                            continue
                        if j < len(row):
                            mm = re.search(r"([\d.]+)\s*%", str(row[j]))
                            if mm:
                                total += float(mm.group(1)); seen += 1
                    if seen >= 2 and abs(total - 100) > 1.5:
                        issues.append(f"p{i}: 占比列合计 {total:.1f}% != 100%")
        if s.get("type") == "chart_insight" and s.get("chart") == "donut":
            vals = (s.get("series") or [{}])[0].get("values", [])
            cats = s.get("categories", [])
            total = sum(vals) or 1
            texts = [title] + list(s.get("insights", []))
            for cat, v in zip(cats, vals):
                real = v / total * 100
                for txt in texts:
                    if cat in txt:
                        mm = re.search(r"([\d.]+)\s*%", txt)
                        if mm and abs(float(mm.group(1)) - real) > 1.5:
                            issues.append(f"p{i}: '{cat}' 标注 {mm.group(1)}% 与计算 {real:.1f}% 不符")
                        break
    return issues

def check_source_rendered(prs, data):
    """source 字段写了但页脚没画出来时警告（规则与实现脱节检测）。"""
    issues = []
    slides = list(prs.slides)
    for i, s in enumerate(data.get("slides", []), 1):
        src = s.get("source")
        if not src or i > len(slides):
            continue
        texts = " ".join(sh.text_frame.text for sh in slides[i-1].shapes
                         if sh.has_text_frame)
        if str(src) not in texts and "数据来源" not in texts:
            issues.append(f"p{i}: source '{src}' in slides.json but not rendered on slide")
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
                import re as _re
                if _re.fullmatch(r"要点\s*\d+", t.strip()):
                    issues.append(f"p{i}: placeholder heading '{t.strip()}' (要点缺小标题)")
        if not texts:
            issues.append(f"p{i}: no text (empty slide?)")
    if slides_json:
        issues += check_sources(slides_json)
        with open(slides_json, encoding="utf-8") as f:
            _data = json.load(f)
        issues += check_consistency(_data)
        issues += check_source_rendered(prs, _data)
    if issues:
        print(f"{len(issues)} issue(s):")
        for s in issues:
            print(" -", s)
        return 1
    print(f"OK: {len(prs.slides.__iter__.__self__._sldIdLst)} slides, no mechanical issues")
    return 0

if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None))
