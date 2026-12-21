#!/usr/bin/env python3
"""Prepare background images: center-crop to 16:9 and bake in lightening
so text stays readable (alpha overlays are unreliable in some renderers).
Usage: prep_image.py in.jpg out.jpg [--blend 0.62] [--crop-only]"""
import sys
from PIL import Image

def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    blend = 0.62
    if "--blend" in sys.argv:
        blend = float(sys.argv[sys.argv.index("--blend") + 1])
    crop_only = "--crop-only" in sys.argv
    im = Image.open(args[0]).convert("RGB")
    w, h = im.size
    target = 16 / 9
    if w / h > target:
        nw = int(h * target); x = (w - nw) // 2
        im = im.crop((x, 0, x + nw, h))
    else:
        nh = int(w / target); y = (h - nh) // 2
        im = im.crop((0, y, w, y + nh))
    if not crop_only:
        white = Image.new("RGB", im.size, (255, 251, 242))
        im = Image.blend(im, white, blend)
    im.save(args[1], quality=88)
    print(f"saved {args[1]} {im.size} blend={0 if crop_only else blend}")

if __name__ == "__main__":
    if len(sys.argv) < 2 or sys.argv[1] in ("-h","--help"):
        print("用法: prep_image.py 输入图 输出图 [blend]"); sys.exit(0)
    main()
