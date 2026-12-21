#!/usr/bin/env python3
"""视觉质检（借鉴 pptx-lint 思路）：形状出界、文字框重叠、字号过小、空页、
原生图表警告、占位字、文字溢出估算（按字号/框宽估行数 vs 框高）。
用法: visual_qa.py deck.pptx [slides.json]（带 json 时另查内容一致性与出处渲染）"""
import sys, re
from pptx import Presentation
from pptx.util import Emu

PLACEHOLDER_RE = [
    (re.compile(r"^要点\s*\d+$"), "占位标题，要点缺小标题"),
    (re.compile(r"TODO|XXX|Lorem|placeholder", re.I), "残留占位字"),
    (re.compile(r"THANK\s*YOU|T H A N K", re.I), "英文占位结尾"),
    (re.compile(r"点击添加|单击此处|待填写|示例文本"), "残留占位字"),
]

def est_overflow(text, width_in, height_in, size_pt):
    """估算文字实际高度是否超出框高（CJK 按 0.95em、ASCII 按 0.55em）。"""
    if not text.strip() or width_in <= 0:
        return 0
    lines = 0
    for para in text.split("\n"):
        w = sum(size_pt / 72 * (0.95 if ord(c) > 0x2E7F else 0.55) for c in para)
        lines += max(1, -(-int(w * 100) // max(int(width_in * 100), 1)))
    need = lines * size_pt / 72 * 1.3
    return need - height_in

prs = Presentation(sys.argv[1])
W, H = prs.slide_width, prs.slide_height
issues = []
for i, slide in enumerate(prs.slides, 1):
    boxes = []
    has_text = False
    for sh in slide.shapes:
        if sh.shape_type == 3:  # chart
            issues.append(f'第{i}页: 含原生图表，WPS/手机端柱子可能不渲染，建议换 kpi 卡片或 bars 条形')
        try:
            l, t, w, h = sh.left, sh.top, sh.width, sh.height
        except Exception:
            continue
        if l is None:
            continue
        if l < -Emu(91440) or t < -Emu(91440) or l+w > W+Emu(91440) or t+h > H+Emu(91440):
            if sh.has_text_frame and sh.text_frame.text.strip():
                issues.append(f'第{i}页: 文字框出界「{sh.text_frame.text.strip()[:20]}」')
        if sh.has_text_frame and sh.text_frame.text.strip():
            has_text = True
            txt = sh.text_frame.text.strip()
            for rx, why in PLACEHOLDER_RE:
                if rx.search(txt):
                    issues.append(f'第{i}页: {why}「{txt[:24]}」')
                    break
            if not txt.isdigit():  # 大页码水印不算重叠
                boxes.append((l, t, l+w, t+h, txt[:16]))
            # 溢出估算：逐段取最大字号
            w_in, h_in = w / 914400, h / 914400
            for para in sh.text_frame.paragraphs:
                pt = "".join(r.text for r in para.runs)
                if not pt.strip():
                    continue
                size = max([(r.font.size.pt if r.font.size else 18) for r in para.runs] or [18])
                if size < 10:
                    issues.append(f'第{i}页: 字号过小 {size}pt「{pt[:16]}」')
                over = est_overflow(pt, w_in * 0.96, h_in, size)
                if over > 0.22 and h_in > 0.2:
                    issues.append(f'第{i}页: 文字可能溢出框高约{over:.2f}英寸「{pt[:20]}」({size}pt, 框{w_in:.1f}x{h_in:.1f}英寸)')
    if not has_text:
        issues.append(f'第{i}页: 空页（无文字）')
    for a in range(len(boxes)):
        for b in range(a+1, len(boxes)):
            x1,y1,x2,y2,ta = boxes[a]; X1,Y1,X2,Y2,tb = boxes[b]
            ix = min(x2,X2)-max(x1,X1); iy = min(y2,Y2)-max(y1,Y1)
            if ix > Emu(274320) and iy > Emu(182880):
                contained = (x1<=X1 and y1<=Y1 and x2>=X2 and y2>=Y2) or (X1<=x1 and Y1<=y1 and X2>=x2 and Y2>=y2)
                if not contained:
                    issues.append(f'第{i}页: 文字框重叠「{ta}」与「{tb}」')
if len(sys.argv) > 2:  # 带 slides.json：内容一致性 + 出处渲染
    import json, os
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import validate_deck as vd
    with open(sys.argv[2], encoding="utf-8") as f:
        data = json.load(f)
    issues += vd.check_consistency(data)
    issues += vd.check_source_rendered(prs, data)
if issues:
    print('\n'.join(issues)); print(f'共 {len(issues)} 处问题')
else:
    print('OK: 视觉质检无问题')
