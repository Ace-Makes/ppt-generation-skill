#!/usr/bin/env python3
"""Deck utilities:
  audience in.pptx out.pptx   strip speaker notes + hidden slides (audience copy)
  merge a.pptx b.pptx out.pptx append slides of b into a (basic, via XML copy)
  split in.pptx N out.pptx     keep first N slides
  check in.pptx                report slide count, hidden, notes, broken rels
"""
import copy, sys
from pptx import Presentation

def audience(src, dst):
    prs = Presentation(src)
    # remove hidden slides
    for sldId in list(prs.slides._sldIdLst):
        slide = prs.part.related_part(sldId.rId)
        # slide element show attr
        sld = prs.slides.get(sldId.id) if hasattr(prs.slides, "get") else None
    keep = []
    for i, slide in enumerate(prs.slides):
        if slide._element.get("show") == "0":
            continue
        keep.append(i)
    # delete hidden from the end
    lst = prs.slides._sldIdLst
    for i in sorted(set(range(len(lst))) - set(keep), reverse=True):
        rId = lst[i].rId
        prs.part.drop_rel(rId)
        del lst[i]
    # strip notes
    for slide in prs.slides:
        if slide.has_notes_slide:
            ns = slide.notes_slide
            ns.notes_text_frame.text = ""
    prs.save(dst)
    print(f"audience copy saved {dst}: {len(keep)} slides, notes stripped")

def merge(a, b, dst):
    prs = Presentation(a)
    src = Presentation(b)
    blank = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]
    for slide in src.slides:
        new = prs.slides.add_slide(blank)
        # remove default placeholders
        for shp in list(new.shapes):
            sp = shp._element
            sp.getparent().remove(sp)
        for shp in slide.shapes:
            new.shapes._spTree.insert_element_before(copy.deepcopy(shp._element), "p:extLst")
    prs.save(dst)
    print(f"merged saved {dst}: {len(prs.slides._sldIdLst)} slides (images/charts may need check)")

def split(src, n, dst):
    prs = Presentation(src)
    lst = prs.slides._sldIdLst
    for i in range(len(lst) - 1, n - 1, -1):
        rId = lst[i].rId
        prs.part.drop_rel(rId)
        del lst[i]
    prs.save(dst)
    print(f"split saved {dst}: first {n} slides")

def check(src):
    prs = Presentation(src)
    hidden = sum(1 for s in prs.slides if s._element.get("show") == "0")
    notes = sum(1 for s in prs.slides if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip())
    print(f"{src}: {len(prs.slides._sldIdLst)} slides, {hidden} hidden, {notes} with notes, "
          f"size {prs.slide_width/914400:.2f}x{prs.slide_height/914400:.2f}in")

if __name__ == "__main__":
    cmd = sys.argv[1]
    if cmd == "audience": audience(sys.argv[2], sys.argv[3])
    elif cmd == "merge": merge(sys.argv[2], sys.argv[3], sys.argv[4])
    elif cmd == "split": split(sys.argv[2], int(sys.argv[3]), sys.argv[4])
    elif cmd == "check": check(sys.argv[2])
    else: print(__doc__)
