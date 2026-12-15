"""Draw the HWP Universal Tool icon: build/icon.png (512) and build/icon.ico (16-256).
python tools/make-icon.py [path to a bold TTF, e.g. Pretendard-Bold.ttf]"""
import os
import sys
from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')
OUT = os.path.join(ROOT, 'build')
FONT = sys.argv[1] if len(sys.argv) > 1 else None

S = 1024
img = Image.new('RGBA', (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
# rounded square background
d.rounded_rectangle((40, 40, S - 40, S - 40), radius=210, fill=(37, 99, 235, 255))
# document with folded corner
x0, y0, x1, y1, fold = 270, 170, 754, 854, 150
d.polygon([(x0, y0), (x1 - fold, y0), (x1, y0 + fold), (x1, y1), (x0, y1)], fill=(255, 255, 255, 255))
d.polygon([(x1 - fold, y0), (x1 - fold, y0 + fold), (x1, y0 + fold)], fill=(191, 211, 255, 255))
# text lines
for i, w in enumerate((330, 380, 300)):
    yy = 330 + i * 70
    d.rounded_rectangle((x0 + 70, yy, x0 + 70 + w, yy + 26), radius=13, fill=(203, 213, 230, 255))
# HWP label band
d.rounded_rectangle((x0 - 60, 560, x1 + 60, 760), radius=48, fill=(13, 148, 136, 255))
font = ImageFont.truetype(FONT, 150) if FONT and os.path.exists(FONT) else ImageFont.load_default()
LABEL = 'HWP'
tb = d.textbbox((0, 0), LABEL, font=font)
tw, th = tb[2] - tb[0], tb[3] - tb[1]
d.text(((S - tw) / 2 - tb[0], 660 - th / 2 - tb[1]), LABEL, font=font, fill=(255, 255, 255, 255))

os.makedirs(OUT, exist_ok=True)
img.resize((512, 512), Image.LANCZOS).save(os.path.join(OUT, 'icon.png'))
img.resize((256, 256), Image.LANCZOS).save(os.path.join(OUT, 'icon.ico'), sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print('icon written to', OUT)
