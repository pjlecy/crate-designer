"""Generate multi-size Crate Designer Studio icon.ico and header icon.png."""
from __future__ import annotations

from collections import deque
from pathlib import Path
from PIL import Image, ImageDraw

ICON_SIZES = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]


def _extract_transparent_rgba(src_img: Image.Image) -> Image.Image:
    """Remove pure/near-white exterior via border-seeded flood-fill and smooth defringing."""
    img = src_img.convert("RGBA")
    w, h = img.size
    px = img.load()
    visited = bytearray(w * h)
    q: deque[tuple[int, int]] = deque()

    def is_bg(r: int, g: int, b: int) -> bool:
        return r >= 232 and g >= 232 and b >= 232 and (max(r, g, b) - min(r, g, b)) <= 18

    for x in range(w):
        q.append((x, 0))
        q.append((x, h - 1))
    for y in range(1, h - 1):
        q.append((0, y))
        q.append((w - 1, y))

    while q:
        x, y = q.popleft()
        idx = y * w + x
        if visited[idx]:
            continue
        r, g, b, _a = px[x, y]
        if not is_bg(r, g, b):
            continue
        visited[idx] = 1
        px[x, y] = (0, 0, 0, 0)
        if x > 0:
            q.append((x - 1, y))
        if x + 1 < w:
            q.append((x + 1, y))
        if y > 0:
            q.append((x, y - 1))
        if y + 1 < h:
            q.append((x, y + 1))

    # Defringe 2px boundary ring to remove white anti-alias halo on dark backgrounds
    for _pass in range(2):
        boundary: list[tuple[int, int]] = []
        for y in range(h):
            for x in range(w):
                if px[x, y][3] == 0:
                    continue
                for nx, ny in ((x - 1, y), (x + 1, y), (x, y - 1), (x, y + 1)):
                    if 0 <= nx < w and 0 <= ny < h and px[nx, ny][3] == 0:
                        boundary.append((x, y))
                        break
        for x, y in boundary:
            r, g, b, a = px[x, y]
            mn = min(r, g, b)
            chroma = max(r, g, b) - mn
            if mn >= 200 and chroma <= 28:
                # Un-premultiply partial white blend
                alpha = max(0, min(255, int((255 - mn) * 4.0)))
                if alpha <= 8:
                    px[x, y] = (0, 0, 0, 0)
                else:
                    af = alpha / 255.0
                    nr = max(0, min(255, int((r - 255 * (1.0 - af)) / af)))
                    ng = max(0, min(255, int((g - 255 * (1.0 - af)) / af)))
                    nb = max(0, min(255, int((b - 255 * (1.0 - af)) / af)))
                    px[x, y] = (nr, ng, nb, alpha)

    # Crop tightly to non-transparent bounding box and center in padded 512x512 square
    alpha_mask = img.getchannel("A").point(lambda v: 255 if v > 16 else 0)
    bbox = alpha_mask.getbbox()
    if bbox:
        img = img.crop(bbox)
    cw, ch = img.size
    canvas_sz = 512
    inner = int(canvas_sz * 0.92)
    scale = min(inner / max(1, cw), inner / max(1, ch))
    nw = max(1, int(round(cw * scale)))
    nh = max(1, int(round(ch * scale)))
    resized = img.resize((nw, nh), Image.Resampling.LANCZOS)
    out_sq = Image.new("RGBA", (canvas_sz, canvas_sz), (0, 0, 0, 0))
    out_sq.paste(resized, ((canvas_sz - nw) // 2, (canvas_sz - nh) // 2), resized)
    return out_sq


def _fallback_procedural_icon(size: int = 256) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle([8, 8, 248, 248], radius=44, fill=(24, 32, 42, 255), outline=(245, 158, 11, 255), width=8)
    top = [(128, 44), (206, 86), (128, 128), (50, 86)]
    left = [(50, 86), (128, 128), (128, 212), (50, 170)]
    right = [(206, 86), (206, 170), (128, 212), (128, 128)]
    draw.polygon(top, fill=(245, 158, 11, 255), outline=(20, 27, 36, 255))
    draw.polygon(left, fill=(217, 119, 6, 255), outline=(20, 27, 36, 255))
    draw.polygon(right, fill=(180, 83, 9, 255), outline=(20, 27, 36, 255))
    draw.line([(56, 94), (122, 204)], fill=(254, 243, 199, 220), width=6)
    draw.line([(200, 94), (134, 204)], fill=(254, 243, 199, 190), width=6)
    draw.rectangle([48, 198, 208, 214], fill=(226, 232, 240, 235))
    return img


def make_icon(out_path: str | Path, png_path: str | Path | None = None) -> Path:
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    master_path = Path(__file__).resolve().parent / "icon_master.png"
    if master_path.is_file():
        base = Image.open(master_path).convert("RGBA")
        if base.size != (256, 256):
            ico_src = base.resize((256, 256), Image.Resampling.LANCZOS)
        else:
            ico_src = base
    else:
        base = _fallback_procedural_icon(256)
        ico_src = base

    ico_src.save(out, format="ICO", sizes=ICON_SIZES)

    header_png = Path(png_path) if png_path else out.with_suffix(".png")
    base.resize((128, 128), Image.Resampling.LANCZOS).save(header_png, format="PNG")
    return out


if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    target = root / "crate_app" / "static" / "icon.ico"
    print("Wrote", make_icon(target, root / "crate_app" / "static" / "icon.png"))
