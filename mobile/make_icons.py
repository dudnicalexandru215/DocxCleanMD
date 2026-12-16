"""Iconurile aplicației Android din assets/icon.png (același icon ca la PC).

Rulare: python mobile/make_icons.py  (are nevoie de Pillow)"""
import os

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(HERE, "android", "app", "src", "main", "res")
SRC = os.path.join(HERE, "..", "assets", "icon.png")
# dimensiuni în pixeli pentru fiecare densitate: icon clasic 48dp, strat adaptiv 108dp
DENSITIES = {"mdpi": 1, "hdpi": 1.5, "xhdpi": 2, "xxhdpi": 3, "xxxhdpi": 4}
# în iconul adaptiv doar cercul central de 72dp din 108dp e sigur vizibil
SAFE_ZONE = 72 / 108


def main():
    icon = Image.open(SRC).convert("RGBA")
    background = icon.getpixel((icon.width // 2, 2))   # culoarea fundalului iconului
    for name, scale in DENSITIES.items():
        folder = os.path.join(RES, f"mipmap-{name}")
        legacy = icon.resize((round(48 * scale),) * 2, Image.LANCZOS)
        legacy.save(os.path.join(folder, "ic_launcher.png"))
        legacy.save(os.path.join(folder, "ic_launcher_round.png"))
        size = round(108 * scale)
        inner = round(size * SAFE_ZONE)
        layer = Image.new("RGBA", (size, size), (0, 0, 0, 0))
        layer.paste(icon.resize((inner, inner), Image.LANCZOS), ((size - inner) // 2,) * 2)
        layer.save(os.path.join(folder, "ic_launcher_foreground.png"))
    with open(os.path.join(RES, "values", "ic_launcher_background.xml"), "w", encoding="utf-8") as f:
        f.write('<?xml version="1.0" encoding="utf-8"?>\n<resources>\n'
                f'    <color name="ic_launcher_background">#{background[0]:02X}{background[1]:02X}{background[2]:02X}</color>\n'
                '</resources>\n')
    print("iconuri gata, fundal", background[:3])


if __name__ == "__main__":
    main()
