"""Draw Pitwall's application icon (pitwall.ico, plus a PNG preview).

A dark rounded tile with a bold white "P" over a checkered band: readable at 16 px,
distinct from Excel's green. The .ico is committed; rerun this only to change the design.

    uv run python src/windows/Pitwall.App/assets/make_icon.py
"""

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]
FONT_CANDIDATES = [
    Path("C:/Windows/Fonts/segoeuib.ttf"),
    Path("C:/Windows/Fonts/arialbd.ttf"),
]

BG = (22, 32, 42, 255)  # graphite
ACCENT = (225, 6, 0, 255)  # signal red
WHITE = (255, 255, 255, 255)
BLACK = (0, 0, 0, 255)


def font(size: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for path in FONT_CANDIDATES:
        if path.exists():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default()


def draw(size: int = 1024) -> Image.Image:
    """Paint on a full square, then cut the rounded tile out with an alpha mask."""
    pad, radius = size * 0.04, size * 0.2
    img = Image.new("RGBA", (size, size), BG)
    d = ImageDraw.Draw(img)

    # checkered band across the lower part, red accent line above it
    band_top, band_h, cells = size * 0.70, size * 0.12, 8
    cell = (size - 2 * pad) / cells
    for row in range(2):
        for col in range(cells):
            x0 = pad + col * cell
            y0 = band_top + row * band_h / 2
            d.rectangle(
                [x0, y0, x0 + cell, y0 + band_h / 2], fill=WHITE if (row + col) % 2 == 0 else BLACK
            )
    d.rectangle([0, band_top - size * 0.035, size, band_top - size * 0.005], fill=ACCENT)

    # the "P", centred in the space above the accent line
    f = font(int(size * 0.62))
    box = d.textbbox((0, 0), "P", font=f)
    w, h = box[2] - box[0], box[3] - box[1]
    x = (size - w) / 2 - box[0]
    y = (band_top - size * 0.035 - h) / 2 - box[1] + size * 0.02
    d.text((x, y), "P", font=f, fill=WHITE)

    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        [pad, pad, size - pad, size - pad], radius=radius, fill=255
    )
    img.putalpha(mask)
    return img


def main() -> None:
    master = draw()
    frames = [master.resize((s, s), Image.Resampling.LANCZOS) for s in SIZES]
    frames[-1].save(HERE / "pitwall.ico", sizes=[(s, s) for s in SIZES], append_images=frames[:-1])
    frames[-1].save(HERE / "pitwall.png")
    print("wrote", HERE / "pitwall.ico")


if __name__ == "__main__":
    main()
