"""Generate the application icon (``mkr/assets/clara.ico``).

Windows needs a multi-size .ico for the EXE, the shortcuts and the taskbar, so
the logo is drawn once at 1024 px and Pillow derives every smaller size with
Lanczos — cheaper than hand-drawing each scale and it stays crisp at 16 px.

    python tools/make_icon.py

The palette follows the app theme (deep purple card, white glass letter).
"""
from __future__ import annotations

import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "mkr" / "assets" / "clara.ico"
SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]

# Theme colours (see mkr/gui.py): deep purple card, lighter top edge.
TOP = (108, 60, 166)
BOTTOM = (58, 26, 96)
LETTER = (255, 255, 255)


def _rounded_gradient(size: int) -> Image.Image:
    """Rounded-square card with a vertical purple gradient."""
    canvas = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    gradient = Image.new("RGBA", (1, size))
    for y in range(size):
        ratio = y / max(size - 1, 1)
        gradient.putpixel(
            (0, y),
            (
                round(TOP[0] + (BOTTOM[0] - TOP[0]) * ratio),
                round(TOP[1] + (BOTTOM[1] - TOP[1]) * ratio),
                round(TOP[2] + (BOTTOM[2] - TOP[2]) * ratio),
                255,
            ),
        )
    gradient = gradient.resize((size, size))
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        (0, 0, size - 1, size - 1), radius=int(size * 0.22), fill=255
    )
    canvas.paste(gradient, (0, 0), mask)
    return canvas


def _font(size: int) -> ImageFont.FreeTypeFont:
    for name in ("arialbd.ttf", "seguisb.ttf", "segoeuib.ttf"):
        path = Path("C:/Windows/Fonts") / name
        if path.is_file():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default(size)


def render(size: int = 1024) -> Image.Image:
    image = _rounded_gradient(size)
    draw = ImageDraw.Draw(image)
    font = _font(int(size * 0.62))
    text = "C"
    box = draw.textbbox((0, 0), text, font=font)
    width, height = box[2] - box[0], box[3] - box[1]
    draw.text(
        ((size - width) / 2 - box[0], (size - height) / 2 - box[1]),
        text,
        font=font,
        fill=LETTER,
    )
    return image


def build(out: Path = OUT) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    master = render(1024)
    master.save(out, format="ICO", sizes=[(size, size) for size in SIZES])
    # A plain PNG next to the icon is handy for docs/issue reports.
    master.resize((256, 256), Image.LANCZOS).save(out.with_suffix(".png"))
    return out


if __name__ == "__main__":
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else OUT
    print(build(target))
