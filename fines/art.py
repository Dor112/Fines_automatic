"""Local, resolution-independent drawings for the Windows client and its executable."""

from math import cos, pi, sin
from PIL import Image, ImageDraw, ImageFilter

BLUE = "#164cc6"


def symbol(name, size, color=BLUE):
    scale = size * 4 / 24
    image = Image.new("RGBA", (size * 4, size * 4))
    draw = ImageDraw.Draw(image)
    width = max(1, round(scale * 1.95))

    def coords(points):
        return tuple(round(n * scale) for n in points)

    def line(*points):
        pts = coords(points)
        draw.line(pts, fill=color, width=width, joint="curve")
        for x, y in (pts[:2], pts[-2:]):
            r = (width - 1) / 2
            draw.ellipse((x - r, y - r, x + r, y + r), fill=color)

    def circle(radius):
        draw.ellipse(coords((12-radius, 12-radius, 12+radius, 12+radius)), outline=color, width=width)

    if name in ("document", "verified"):
        line(14, 2, 5, 2, 4, 3, 4, 21, 5, 22, 19, 22, 20, 21, 20, 8, 14, 2, 14, 8, 20, 8)
        if name == "verified":
            line(8, 15, 11, 18, 16, 12.5)
        else:
            line(8, 12, 16, 12)
            line(8, 16, 14, 16)
            line(8, 8, 10, 8)
    elif name == "mail":
        draw.rounded_rectangle(coords((1.5, 4, 22.5, 20)), round(3*scale), outline=color, width=width)
        line(2.5, 6, 12, 13, 21.5, 6)
    elif name == "open":
        line(2, 10, 2, 20, 3.5, 21.5, 20.5, 21.5, 22, 20, 22, 10, 12, 2.5, 2, 10)
        line(2, 10, 12, 16, 22, 10)
    elif name == "settings":
        pts = []
        for n in range(8):
            for off, radius in ((-0.5, 8), (-0.23, 8.4), (-0.18, 10.5), (0.18, 10.5), (0.23, 8.4)):
                a = (n + off) * pi / 4
                pts.extend((12+radius*cos(a), 12+radius*sin(a)))
        line(*pts, *pts[:2])
        circle(3.4)
    elif name in ("check", "play", "pause", "warning"):
        circle(10.8)
        if name == "play":
            line(10, 8, 16, 12, 10, 16, 10, 8)
        elif name == "pause":
            line(10, 9, 10, 15)
            line(14, 9, 14, 15)
        elif name == "check":
            line(7.5, 12, 11, 15.5, 17, 9)
        else:
            line(12, 7, 12, 13)
            line(12, 17, 12, 17.1)
    elif name == "terminal":
        line(3, 5, 10, 12, 3, 19)
        line(13, 19, 21, 19)
    elif name == "activity":
        line(1.5, 12, 6, 12, 10, 3, 14, 21, 18, 12, 22.5, 12)
    else:
        raise ValueError(name)
    return image.resize((size, size), Image.Resampling.LANCZOS)


def app_icon(size):
    image = Image.new("RGBA", (size, size))
    ImageDraw.Draw(image).rounded_rectangle((0, 0, size - 1, size - 1), size // 4, fill=BLUE)
    inset = size // 8
    image.alpha_composite(symbol("verified", size - inset * 2, "white"), (inset, inset))
    return image


def mail_illustration():
    factor = 3
    image = Image.new("RGBA", (220*factor, 210*factor))
    draw = ImageDraw.Draw(image)
    draw.ellipse((54, 12, 629, 587), fill="#ebf1ff")
    image.alpha_composite(symbol("open", 288), (198, 156))
    sheet = symbol("document", 144, "#c3d4fa").rotate(12, resample=Image.Resampling.BICUBIC, expand=True)
    image.alpha_composite(sheet, (9, 450))
    shadow = Image.new("RGBA", image.size)
    ImageDraw.Draw(shadow).rounded_rectangle((344, 162, 492, 310), 26, fill=(25, 59, 120, 45))
    image.alpha_composite(shadow.filter(ImageFilter.GaussianBlur(10)))
    draw.rounded_rectangle((344, 153, 492, 301), 26, fill="white", outline="#dfe7f2", width=3)
    image.alpha_composite(symbol("check", 93, "#19b86b"), (372, 181))
    return image.resize((220, 210), Image.Resampling.LANCZOS)

