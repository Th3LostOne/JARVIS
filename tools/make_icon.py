"""Draw assets/jarvis.ico: the Command Center's globe as an icon (tray, taskbar, notifications).

    py -3.10 tools/make_icon.py

Big sizes get the neurons and links; 48 px and under get a bolder ring and core, because
fine lines turn to mush in the tray.
"""
import math
import os

from PIL import Image, ImageChops, ImageDraw, ImageFilter

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets", "jarvis.ico")
SIZES = (16, 20, 24, 32, 40, 48, 64, 128, 256)
CYAN, PALE = (0, 216, 255), (190, 246, 255)
N = 1024                                    # drawn at this size, then scaled down


def _circle(d, x, y, r, **kw):
    d.ellipse([x - r, y - r, x + r, y + r], **kw)


def _disc() -> Image.Image:
    """Dark navy disc, a little lighter in the middle, with a thin rim."""
    img = Image.new("RGBA", (N, N), (0, 0, 0, 0))
    d, c = ImageDraw.Draw(img), N / 2
    for i in range(60):
        t = i / 59
        _circle(d, c, c, (N / 2 - 8) * (1 - t * 0.98),
                fill=(int(3 + 5 * t), int(14 + 62 * t ** 1.6), int(26 + 78 * t ** 1.6), 255))
    _circle(d, c, c, N / 2 - 8, outline=(18, 78, 104, 255), width=10)
    return img


def _glow(base: Image.Image, layer: Image.Image, blur: float, strength: float) -> Image.Image:
    halo = layer.filter(ImageFilter.GaussianBlur(blur))
    halo.putalpha(halo.getchannel("A").point(lambda a: min(255, int(a * strength))))
    halo.putalpha(ImageChops.multiply(halo.getchannel("A"), base.getchannel("A")))     # stays on the disc
    return Image.alpha_composite(Image.alpha_composite(base, halo), layer)


def draw(small: bool) -> Image.Image:
    img, c = _disc(), N / 2
    layer = Image.new("RGBA", (N, N), (*CYAN, 0))
    d = ImageDraw.Draw(layer)
    r, w = (392, 92) if small else (424, 34)
    for k in range(3):                      # the HUD's three arcs
        mid, half = 90 + k * 120, 42 if small else 39
        d.arc([c - r, c - r, c + r, c + r], mid - half, mid + half, fill=(*CYAN, 255), width=w)
    if small:
        _circle(d, c, c, 172, fill=(*PALE, 255))
        return _glow(img, layer, 40, 1.0)

    R = 318                                 # globe: a front neuron, two rings of them, links between
    ring = lambda n, rad, off: [(c + rad * math.cos(math.radians(off + i * 360 / n)),
                                 c + rad * math.sin(math.radians(off + i * 360 / n))) for i in range(n)]
    inner, outer = ring(5, R * 0.52, -90), ring(10, R * 0.93, -72)
    _circle(d, c, c, R, outline=(*CYAN, 120), width=10)
    for i, p in enumerate(inner):
        d.line([(c, c), p], fill=(*CYAN, 210), width=13)
        d.line([p, inner[(i + 1) % 5]], fill=(*CYAN, 170), width=11)
        for j in (2 * i - 1, 2 * i):
            d.line([p, outer[j % 10]], fill=(*CYAN, 140), width=9)
    for i, p in enumerate(outer):
        d.line([p, outer[(i + 1) % 10]], fill=(*CYAN, 95), width=8)
        _circle(d, *p, 19, fill=(*CYAN, 235))
    for p in inner:
        _circle(d, *p, 33, fill=(*CYAN, 255))
    _circle(d, c, c, 62, fill=(*PALE, 255))
    return _glow(img, layer, 26, 0.9)


def main(out: str = OUT) -> None:
    big, small = draw(False), draw(True)
    frames = [(small if s <= 48 else big).resize((s, s), Image.LANCZOS) for s in SIZES]
    frames[-1].save(out, format="ICO", sizes=[(s, s) for s in SIZES], append_images=frames[:-1])
    print(f"wrote {out}")


if __name__ == "__main__":
    main()
