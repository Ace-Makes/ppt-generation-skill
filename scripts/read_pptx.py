#!/usr/bin/env python3
"""美化已有 PPT 第一步：提取每页文字/表格/图表数据，输出结构清单供重做版式。
用法: read_pptx.py 原稿.pptx [--out outline.json]"""
import sys, json
from pptx import Presentation

prs = Presentation(sys.argv[1])
out = sys.argv[sys.argv.index('--out')+1] if '--out' in sys.argv else None
slides = []
for i, slide in enumerate(prs.slides, 1):
    texts, tables, charts = [], [], 0
    for sh in slide.shapes:
        if sh.has_table:
            tables.append([[c.text for c in row.cells] for row in sh.table.rows])
        elif sh.shape_type == 3:
            charts += 1
            try:
                for s in sh.chart.series:
                    texts.append(f'[图表:{s.name}] ' + ','.join(str(v) for v in s.values))
            except Exception:
                texts.append('[图表:数据读取失败，人工核对]')
        elif sh.has_text_frame and sh.text_frame.text.strip():
            texts.append(sh.text_frame.text.strip())
    slides.append({'page': i, 'texts': texts, 'tables': tables, 'charts': charts})
result = {'file': sys.argv[1], 'pages': len(slides), 'slides': slides}
print(json.dumps(result, ensure_ascii=False, indent=2)[:4000])
if out:
    json.dump(result, open(out, 'w'), ensure_ascii=False, indent=2)
    print('saved', out)
