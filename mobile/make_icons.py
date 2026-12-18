"""Iconurile și ecranul de pornire ale aplicației Android din assets/icon.png
(același icon ca la PC).

Rulare: python mobile/make_icons.py  (are nevoie de Pillow)"""
import os

from PIL import Image, ImageDraw, ImageFont

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(HERE, "android", "app", "src", "main", "res")
SRC = os.path.join(HERE, "..", "assets", "icon.png")
# dimensiuni în pixeli pentru fiecare densitate: icon clasic 48dp, strat adaptiv 108dp
DENSITIES = {"mdpi": 1, "hdpi": 1.5, "xhdpi": 2, "xxhdpi": 3, "xxxhdpi": 4}
# în iconul adaptiv doar cercul central de 72dp din 108dp e sigur vizibil
SAFE_ZONE = 72 / 108
FONT = os.path.join(HERE, "..", "assets", "fonts", "IBMPlexSans-SemiBold.ttf")
# aceleași culori ca la PC (docxclean/ui/theme.py): fundal și text, tema luminoasă
SPLASH_BG = (0xF4, 0xF5, 0xF2)
SPLASH_TEXT = (0x1A, 0x1E, 0x1B)
# ecranul de pornire în dp (Capacitor: 320x480 portret, 480x320 peisaj)
SPLASH_DP = {"port": (320, 480), "land": (480, 320)}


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
    make_splash(icon)
    print("iconuri si ecran de pornire gata, fundal icon", background[:3])


# în assets/icon.png pătratul rotunjit stă pe un fundal închis cu umbră;
# pe ecranul luminos de pornire se ia doar pătratul (coordonate în 1024 px)
ICON_BOX = (152, 152, 872, 872)
ICON_RADIUS = 130


def _rounded_square(icon):
    k = icon.width / 1024
    box = tuple(round(v * k) for v in ICON_BOX)
    square = icon.crop(box)
    mask = Image.new("L", square.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, *square.size), round(ICON_RADIUS * k), fill=255)
    square.putalpha(mask)
    return square


def make_splash(icon):
    """Iconul în centru și numele dedesubt, pe fundalul aplicației: în locul
    logoului Capacitor pus implicit."""
    for orient, (w_dp, h_dp) in SPLASH_DP.items():
        for name, scale in DENSITIES.items():
            w, h = round(w_dp * scale), round(h_dp * scale)
            img = Image.new("RGB", (w, h), SPLASH_BG)
            side = round(96 * scale)
            mark = _rounded_square(icon).resize((side, side), Image.LANCZOS)
            top = (h - side) // 2 - round(16 * scale)
            img.paste(mark, ((w - side) // 2, top), mark)
            draw = ImageDraw.Draw(img)
            font = ImageFont.truetype(FONT, round(20 * scale))
            text = "DocxClean MD"
            tw = draw.textlength(text, font=font)
            draw.text(((w - tw) / 2, top + side + round(12 * scale)), text, font=font,
                      fill=SPLASH_TEXT)
            folder = os.path.join(RES, f"drawable-{orient}-{name}")
            os.makedirs(folder, exist_ok=True)
            img.save(os.path.join(folder, "splash.png"))
            if orient == "land" and name == "mdpi":
                img.save(os.path.join(RES, "drawable", "splash.png"))


if __name__ == "__main__":
    main()
