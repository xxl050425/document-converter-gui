from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter


ROOT = Path(__file__).resolve().parent
PNG_PATH = ROOT / "document_converter.png"
ICO_PATH = ROOT / "document_converter.ico"


def rounded_rect_mask(size: int, radius: int) -> Image.Image:
    mask = Image.new("L", (size, size), 0)
    draw = ImageDraw.Draw(mask)
    draw.rounded_rectangle((0, 0, size - 1, size - 1), radius=radius, fill=255)
    return mask


def make_gradient(size: int, top: tuple, bottom: tuple) -> Image.Image:
    image = Image.new("RGBA", (size, size))
    px = image.load()
    for y in range(size):
        t = y / max(size - 1, 1)
        color = tuple(int(top[i] + (bottom[i] - top[i]) * t) for i in range(3)) + (255,)
        for x in range(size):
            px[x, y] = color
    return image


def main() -> None:
    size = 1024
    image = Image.new("RGBA", (size, size), (0, 0, 0, 0))

    bg = make_gradient(size, (16, 119, 121), (16, 67, 92))
    glow = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    glow_draw = ImageDraw.Draw(glow)
    glow_draw.ellipse((110, 84, 930, 904), fill=(29, 212, 178, 54))
    glow_draw.ellipse((280, 120, 980, 820), fill=(255, 113, 67, 70))
    glow = glow.filter(ImageFilter.GaussianBlur(72))
    bg.alpha_composite(glow)
    bg.putalpha(rounded_rect_mask(size, 228))
    image.alpha_composite(bg)

    shadow = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    shadow_draw = ImageDraw.Draw(shadow)
    shadow_draw.rounded_rectangle((180, 170, 844, 854), radius=140, fill=(0, 0, 0, 85))
    shadow_draw.rounded_rectangle((260, 120, 890, 760), radius=110, fill=(0, 0, 0, 60))
    shadow = shadow.filter(ImageFilter.GaussianBlur(30))
    image.alpha_composite(shadow)

    card = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    card_draw = ImageDraw.Draw(card)
    card_draw.rounded_rectangle((188, 178, 812, 840), radius=138, fill=(241, 255, 252, 255))
    card_draw.rounded_rectangle((250, 126, 876, 742), radius=114, fill=(255, 255, 255, 255))
    fold = [(746, 126), (876, 126), (876, 254)]
    card_draw.polygon(fold, fill=(208, 252, 245, 255))
    card_draw.line((758, 126, 876, 244), fill=(113, 205, 190, 255), width=10)
    image.alpha_composite(card)

    accents = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    accents_draw = ImageDraw.Draw(accents)
    lines = [
        ((336, 292, 670, 292), (71, 198, 178, 255), 28),
        ((336, 366, 610, 366), (130, 219, 205, 255), 24),
        ((336, 438, 576, 438), (179, 235, 226, 255), 20),
    ]
    for coords, color, width in lines:
        accents_draw.rounded_rectangle(coords, radius=width // 2, fill=color)

    ribbon_left = [(210, 624), (338, 500), (494, 638), (348, 764)]
    ribbon_right = [(812, 352), (682, 480), (528, 344), (674, 216)]
    accents_draw.polygon(ribbon_left, fill=(245, 110, 62, 255))
    accents_draw.polygon(ribbon_right, fill=(44, 201, 173, 255))
    accents_draw.polygon([(494, 638), (564, 580), (420, 452), (338, 500)], fill=(255, 172, 70, 255))
    accents_draw.polygon([(528, 344), (456, 406), (600, 532), (682, 480)], fill=(119, 236, 220, 255))
    accents_draw.ellipse((451, 430, 574, 554), fill=(255, 255, 255, 255))
    accents_draw.ellipse((474, 454, 550, 530), fill=(26, 118, 123, 255))
    image.alpha_composite(accents)

    outline = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    outline_draw = ImageDraw.Draw(outline)
    outline_draw.rounded_rectangle((9, 9, size - 10, size - 10), radius=228, outline=(255, 255, 255, 46), width=18)
    image.alpha_composite(outline)

    image.save(PNG_PATH)
    image.save(
        ICO_PATH,
        sizes=[(256, 256), (128, 128), (96, 96), (64, 64), (48, 48), (32, 32), (16, 16)],
    )
    print(PNG_PATH)
    print(ICO_PATH)


if __name__ == "__main__":
    main()
