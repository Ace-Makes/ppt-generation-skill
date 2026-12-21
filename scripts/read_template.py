#!/usr/bin/env python3
"""Read a user PPTX template: extract theme colors, fonts, slide size, layouts.
Outputs JSON usable to build a matching custom theme.
Usage: read_template.py template.pptx"""
import json, sys, zipfile
from pptx import Presentation
from lxml import etree

NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}

def theme_colors(path):
    colors = {}
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("ppt/theme/")]
        if not names:
            return colors
        root = etree.fromstring(z.read(names[0]))
        scheme = root.find(".//a:clrScheme", NS)
        if scheme is not None:
            for child in scheme:
                tag = etree.QName(child).localname
                srgb = child.find("a:srgbClr", NS)
                sysc = child.find("a:sysClr", NS)
                if srgb is not None:
                    colors[tag] = "#" + srgb.get("val")
                elif sysc is not None and sysc.get("lastClr"):
                    colors[tag] = "#" + sysc.get("lastClr")
        fonts = {}
        fs = root.find(".//a:fontScheme", NS)
        if fs is not None:
            for part in ("majorFont", "minorFont"):
                el = fs.find(f"a:{part}", NS)
                if el is not None:
                    latin = el.find("a:latin", NS)
                    ea = el.find("a:ea", NS)
                    fonts[part] = {
                        "latin": latin.get("typeface") if latin is not None else None,
                        "ea": ea.get("typeface") if ea is not None else None,
                    }
        return colors, fonts

def main(path):
    prs = Presentation(path)
    colors, fonts = theme_colors(path)
    layouts = []
    for i, layout in enumerate(prs.slide_layouts):
        ph = [f"{p.placeholder_format.type}" for p in layout.placeholders]
        layouts.append({"index": i, "name": layout.name, "placeholders": ph})
    out = {
        "slide_size_in": [round(prs.slide_width / 914400, 2), round(prs.slide_height / 914400, 2)],
        "theme_colors": colors,
        "theme_fonts": fonts,
        "layouts": layouts,
        "slide_count": len(prs.slides._sldIdLst),
        "suggested_theme": {
            "accent": colors.get("accent1"), "gold": colors.get("accent2"),
            "ink": colors.get("dk1"), "bg": colors.get("lt1"),
        },
    }
    print(json.dumps(out, ensure_ascii=False, indent=1))

if __name__ == "__main__":
    if len(sys.argv) < 2 or sys.argv[1] in ("-h","--help"):
        print("用法: read_template.py 模板.pptx"); sys.exit(0)
    main(sys.argv[1])
