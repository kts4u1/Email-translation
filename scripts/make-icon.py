# desktop/App/app.ico 를 만든다 (실행 파일 아이콘: 남색 둥근 사각형에 "DN")
# 사용: python3 scripts/make-icon.py  (Pillow 필요)
import os
from PIL import Image, ImageDraw, ImageFont

FONT = '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
OUT = os.path.join(os.path.dirname(__file__), '..', 'desktop', 'App', 'app.ico')

def frame(size):
    scale = 4
    s = size * scale
    img = Image.new('RGBA', (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([0, 0, s - 1, s - 1], radius=s // 4, fill=(0x20, 0x38, 0x64, 255))
    font = ImageFont.truetype(FONT, int(s * 0.44))
    box = d.textbbox((0, 0), 'DN', font=font)
    w, h = box[2] - box[0], box[3] - box[1]
    d.text(((s - w) / 2 - box[0], (s - h) / 2 - box[1]), 'DN', font=font, fill='white')
    return img.resize((size, size), Image.LANCZOS)

big = frame(256)
big.save(OUT, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (256, 256)],
         append_images=[frame(n) for n in (16, 24, 32, 48, 64)])
print('saved', os.path.normpath(OUT))
