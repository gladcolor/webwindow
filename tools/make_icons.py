"""Generate SlideFrame icons into docs/assets."""
import sys
from pathlib import Path
from PIL import Image, ImageDraw

out = Path(sys.argv[1] if len(sys.argv) > 1 else "docs/assets")
out.mkdir(parents=True, exist_ok=True)
S = 1024
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)
d.rounded_rectangle([40, 40, S - 40, S - 40], radius=200, fill=(14, 116, 144))       # teal tile
d.rounded_rectangle([170, 230, S - 170, S - 230], radius=60, fill=(255, 255, 255))   # browser window
d.rectangle([170, 290, S - 170, 380], fill=(207, 236, 243))                          # title bar
for i, c in enumerate([(239, 68, 68), (245, 158, 11), (34, 197, 94)]):
    x = 235 + i * 75
    d.ellipse([x - 22, 313, x + 22, 357], fill=c)
d.polygon([(320, 470), (320, 720), (420, 620)], fill=(14, 116, 144))                 # resize arrows
d.polygon([(704, 470), (704, 720), (604, 595)], fill=(14, 116, 144))
d.rectangle([420, 570, 604, 620], fill=(14, 116, 144))
for n in (16, 32, 64, 80, 128, 300):
    img.resize((n, n), Image.LANCZOS).save(out / f"icon-{n}.png")
print("ok", sorted(p.name for p in out.glob("icon-*.png")))
