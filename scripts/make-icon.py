from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

root = Path(__file__).resolve().parents[1]
assets = root / "assets"
assets.mkdir(exist_ok=True)
size = 256
image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
draw = ImageDraw.Draw(image)
draw.rounded_rectangle((8, 8, 248, 248), radius=42, fill="#173C34")
draw.rounded_rectangle((23, 23, 233, 233), radius=31, outline="#E8D8C4", width=3)
draw.rectangle((48, 49, 70, 55), fill="#D87957")
font_path = Path(r"C:\Windows\Fonts\simsun.ttc")
font = ImageFont.truetype(str(font_path), 142) if font_path.exists() else ImageFont.load_default()
text = "简"
box = draw.textbbox((0, 0), text, font=font)
x = (size - (box[2] - box[0])) / 2 - box[0]
y = (size - (box[3] - box[1])) / 2 - box[1] + 4
draw.text((x, y), text, font=font, fill="#F1DFC9")
image.save(assets / "icon.png")
image.save(assets / "icon.ico", sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
print(assets / "icon.png")
