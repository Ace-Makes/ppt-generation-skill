#!/usr/bin/env python3
"""视觉质检：查形状出界、文字框重叠、字号过小、空页、原生图表（手机端可能不渲染）。
用法: visual_qa.py deck.pptx"""
import sys
from pptx import Presentation
from pptx.util import Emu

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
        if l is None: continue
        if l < -Emu(91440) or t < -Emu(91440) or l+w > W+Emu(91440) or t+h > H+Emu(91440):
            # 装饰形状允许出血，只报带文字的
            if sh.has_text_frame and sh.text_frame.text.strip():
                issues.append(f'第{i}页: 文字框出界「{sh.text_frame.text.strip()[:20]}」')
        if sh.has_text_frame and sh.text_frame.text.strip():
            has_text = True
            txt = sh.text_frame.text.strip()
            if not txt.isdigit():  # 大页码水印不算重叠
                boxes.append((l, t, l+w, t+h, txt[:16]))
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if r.font.size and r.font.size.pt < 10:
                        issues.append(f'第{i}页: 字号过小 {r.font.size.pt}pt「{r.text[:16]}」')
    if not has_text:
        issues.append(f'第{i}页: 空页（无文字）')
    for a in range(len(boxes)):
        for b in range(a+1, len(boxes)):
            x1,y1,x2,y2,ta = boxes[a]; X1,Y1,X2,Y2,tb = boxes[b]
            ix = min(x2,X2)-max(x1,X1); iy = min(y2,Y2)-max(y1,Y1)
            if ix > Emu(274320) and iy > Emu(182880):  # 重叠 >0.3x0.2 英寸
                # 一框完全包含另一框多为卡片+文字的设计，跳过
                contained = (x1<=X1 and y1<=Y1 and x2>=X2 and y2>=Y2) or (X1<=x1 and Y1<=y1 and X2>=x2 and Y2>=y2)
                if not contained:
                    issues.append(f'第{i}页: 文字框重叠「{ta}」与「{tb}」')
if issues:
    print('\n'.join(issues)); print(f'共 {len(issues)} 处问题')
else:
    print('OK: 视觉质检无问题')
