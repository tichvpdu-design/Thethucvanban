"""Ve bieu tuong phan mem: o vuong bo goc do, ngoi sao vang, chu VB."""
import math, sys
from PIL import Image, ImageDraw, ImageFont

def star(cx, cy, r1, r2):
    pts = []
    for i in range(10):
        a = -math.pi / 2 + i * math.pi / 5
        r = r1 if i % 2 == 0 else r2
        pts.append((cx + r * math.cos(a), cy + r * math.sin(a)))
    return pts

S = 1024
im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(im)
d.rounded_rectangle((40, 40, S - 40, S - 40), radius=200, fill="#C00000")
d.rounded_rectangle((40, 640, S - 40, S - 40), radius=200, fill="#1F4E79")
d.rectangle((40, 640, S - 40, 760), fill="#1F4E79")
d.polygon(star(S / 2, 330, 250, 100), fill="#FFC000")
font = None
for f in ("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",):
    try:
        font = ImageFont.truetype(f, 230)
    except OSError:
        pass
t = "VB"
w = d.textlength(t, font=font)
d.text(((S - w) / 2, 700), t, font=font, fill="white")
out = sys.argv[1]
im.save(out, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
im.resize((256, 256), Image.LANCZOS).save(out.replace(".ico", ".png"))
print("OK", out)
