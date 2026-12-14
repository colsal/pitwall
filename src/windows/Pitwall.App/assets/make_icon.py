"""Draw Pitwall's logo: the app icon (pitwall.ico, pitwall.png) and the images the repo shows.

"Wall of data": bricks on a charcoal tile stack into a rising bar chart, the top brick of each
column in acid lime. A pit wall that is also a chart. Each icon size is drawn on its own rather
than shrunk from the big one, so the small ones stay crisp:
  48 px and up: separate bricks on a base line;
  25 to 47 px: four chunkier columns;
  24 px and down: three solid lime bars (the shape that reads on a taskbar).

The outputs are committed; rerun this only to change the design.

    uv run python src/windows/Pitwall.App/assets/make_icon.py
"""

from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
REPO = HERE.parents[3]
IMAGES = REPO / "docs" / "images"
SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]
SUPERSAMPLE = 8

CHARCOAL = (30, 30, 36, 255)  # 1E1E24, the tile
BRICK = (74, 74, 85, 255)  # 4A4A55, the wall
LIME = (198, 244, 50, 255)  # C6F432, the data
WHITE = (255, 255, 255, 255)
GREY_TEXT = (160, 160, 172, 255)

FONTS = [Path("C:/Windows/Fonts/segoeuib.ttf"), Path("C:/Windows/Fonts/arialbd.ttf")]
FONTS_REGULAR = [Path("C:/Windows/Fonts/segoeui.ttf"), Path("C:/Windows/Fonts/arial.ttf")]

# Each design is a list of (x, y, w, h, colour) on a 96-unit square.
DETAILED = [
    (x, y, 14, 10, LIME if top else BRICK)
    for c in range(4)
    for r in range(c + 1)
    for x, y, top in [(14 + c * 18, 65 - r * 14, r == c)]
] + [(12, 78, 72, 3, BRICK)]
MEDIUM = [
    (x, y, 16, 13, LIME if top else BRICK)
    for c in range(4)
    for r in range(c + 1)
    for x, y, top in [(10 + c * 20, 69 - r * 17, r == c)]
]
SIMPLE = [(12, 62, 20, 20, LIME), (38, 42, 20, 40, LIME), (64, 20, 20, 62, LIME)]


def font(size: int, candidates: list[Path] = FONTS) -> ImageFont.FreeTypeFont:
    for path in candidates:
        if path.exists():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default(size)


def icon(size: int) -> Image.Image:
    """The tile at one pixel size, drawn big and scaled down once."""
    design = DETAILED if size >= 48 else MEDIUM if size > 24 else SIMPLE
    big = size * SUPERSAMPLE
    u = big / 96
    pad = 0 if size <= 24 else round(big * 0.03)
    img = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    d.rounded_rectangle(
        [pad, pad, big - 1 - pad, big - 1 - pad], radius=round(20 * u), fill=CHARCOAL
    )
    inner = (big - 2 * pad) / big  # keep the bricks inside the padded tile
    for x, y, w, h, colour in design:
        x0, y0 = pad + x * u * inner, pad + y * u * inner
        d.rounded_rectangle(
            [x0, y0, x0 + w * u * inner, y0 + h * u * inner],
            radius=round(u * (1 if design is DETAILED else 0)),
            fill=colour,
        )
    return img.resize((size, size), Image.Resampling.LANCZOS)


def wordmark(d: ImageDraw.ImageDraw, x: float, y: float, height: int) -> None:
    """'pit' in white, 'wall' in lime, then a small lime square, like a cursor."""
    f = font(height)
    d.text((x, y), "pit", font=f, fill=WHITE)
    x += d.textlength("pit", font=f)
    d.text((x, y), "wall", font=f, fill=LIME)
    x += d.textlength("wall", font=f) + height * 0.12
    base = y + f.getbbox("l")[3]
    side = height * 0.14
    d.rectangle([x, base - side, x + side, base], fill=LIME)


def social(width: int = 1280, height: int = 640) -> Image.Image:
    """GitHub's social preview: icon, wordmark and one line of what it is."""
    img = Image.new("RGBA", (width, height), CHARCOAL)
    d = ImageDraw.Draw(img)
    mark = icon(256)
    img.alpha_composite(mark, (150, (height - 256) // 2 - 20))
    wordmark(d, 460, 205, 150)
    d.text(
        (466, 400),
        "Live race strategy for IMSA, in Excel",
        font=font(44, FONTS_REGULAR),
        fill=GREY_TEXT,
    )
    return img


def main() -> None:
    frames = [icon(s) for s in SIZES]
    frames[-1].save(HERE / "pitwall.ico", sizes=[(s, s) for s in SIZES], append_images=frames[:-1])
    frames[-1].save(HERE / "pitwall.png")
    IMAGES.mkdir(parents=True, exist_ok=True)
    icon(512).save(IMAGES / "pitwall-logo.png")
    social().save(IMAGES / "pitwall-social.png")
    for path in (HERE / "pitwall.ico", IMAGES / "pitwall-logo.png", IMAGES / "pitwall-social.png"):
        print("wrote", path)


if __name__ == "__main__":
    main()
