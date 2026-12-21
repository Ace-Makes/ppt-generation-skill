#!/usr/bin/env python3
"""参考图提取风格：从一张 PPT 截图/参考图提取主色板，输出可直接用的 theme 建议。
用法: extract_style.py 参考图.png [--out style.json]
输出: bg/ink/accent/gold/muted 候选色 + 明暗判断 + 建议主题与版式种子。"""
import sys, json, colorsys
from PIL import Image

def main():
    path = sys.argv[1]
    out = sys.argv[sys.argv.index('--out')+1] if '--out' in sys.argv else None
    im = Image.open(path).convert('RGB').resize((240, 135))
    q = im.quantize(colors=12, method=Image.MEDIANCUT).convert('RGB')
    counts = sorted(q.getcolors(240*135), reverse=True)
    palette = [c for _, c in counts[:10]]
    def lum(c): return (0.299*c[0]+0.587*c[1]+0.114*c[2])/255
    def sat(c):
        r,g,b = [x/255 for x in c]; return colorsys.rgb_to_hsv(r,g,b)[1]
    def hx(c): return '#%02X%02X%02X' % c
    bg = palette[0]
    dark = lum(bg) < 0.4
    ink = min(palette, key=lum) if not dark else max(palette, key=lum)
    colorful = sorted(palette, key=sat, reverse=True)
    accent = colorful[0]
    gold = colorful[1] if len(colorful) > 1 else accent
    muted = sorted(palette, key=lambda c: abs(lum(c)-0.55))[0]
    result = {
        'source': path, 'dark_background': dark,
        'palette': [hx(c) for c in palette],
        'suggested_theme': {'bg': hx(bg), 'ink': hx(ink), 'accent': hx(accent),
                            'gold': hx(gold), 'muted': hx(muted)},
        'advice': ('深色底：慎用，部门汇报优先亮色，可取 accent 配亮色主题' if dark
                   else '亮色底：可直接按 suggested_theme 建自定义主题，或选最接近的内置主题'),
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if out:
        json.dump(result, open(out, 'w'), ensure_ascii=False, indent=2)

if __name__ == '__main__':
    main()
