"""生成程序图标 app.ico (管道+检查井 图形)"""
import os
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "app.ico")

S = 256
img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
d = ImageDraw.Draw(img)

# 背景: 深蓝圆角
d.rounded_rectangle([4, 4, S - 4, S - 4], radius=42,
                     fill=(23, 54, 93, 255))

# 管身 (水平圆管)
d.rounded_rectangle([26, 132, S - 26, 196], radius=30,
                     fill=(196, 214, 235, 255),
                     outline=(255, 255, 255, 255), width=4)
# 管内流线
d.line([(48, 164), (S - 48, 164)], fill=(70, 120, 170, 255), width=9)

# 检查井 (竖向方井 + 井盖)
d.rounded_rectangle([92, 52, 164, 150], radius=8,
                     fill=(150, 178, 205, 255),
                     outline=(255, 255, 255, 255), width=4)
d.ellipse([86, 36, 170, 66], fill=(236, 242, 250, 255),
          outline=(255, 255, 255, 255), width=4)
# 井盖十字
d.line([(104, 51), (152, 51)], fill=(120, 140, 165, 255), width=5)

# 井身竖纹
for x in (108, 128, 148):
    d.line([(x, 70), (x, 140)], fill=(112, 145, 178, 255), width=5)

img.save(OUT, format="ICO",
          sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64),
                 (128, 128), (256, 256)])
print("icon written:", OUT, os.path.getsize(OUT), "bytes")
