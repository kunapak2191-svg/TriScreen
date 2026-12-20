#!/usr/bin/env python3
"""
Rebuild app_icon.ico (multi-size 16..256) and app_icon.png (512x512).
Usage:
  python generate_icon.py                 # regenerate built-in 3-screen vector icon
  python generate_icon.py custom.png      # convert any square PNG into multi-size .ico
"""
import sys
from pathlib import Path
from PIL import Image, ImageDraw, ImageFilter

SIZES = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]


def convert_png_to_ico(src_png: Path, out_ico: Path = Path("app_icon.ico")) -> None:
    im = Image.open(src_png).convert("RGBA")
    w, h = im.size
    side = max(w, h)
    canvas = Image.new("RGBA", (side, side), (0, 0, 0, 0))
    canvas.paste(im, ((side - w) // 2, (side - h) // 2), im)
    canvas.resize((512, 512), Image.Resampling.LANCZOS).save("app_icon.png", format="PNG")
    canvas.resize((256, 256), Image.Resampling.LANCZOS).save(out_ico, format="ICO", sizes=SIZES)
    print(f"Created {out_ico} and app_icon.png from {src_png}")


def generate_default_icon(out_png: str = "app_icon.png", out_ico: str = "app_icon.ico") -> None:
    S = 1024
    pad = 56
    rect = (pad, pad, S - pad, S - pad)
    rad = 216

    squircle_mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(squircle_mask).rounded_rectangle(rect, radius=rad, fill=255)

    content = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    px = content.load()
    for y in range(S):
        t = y / (S - 1)
        for x in range(S):
            px[x, y] = (int(30 - 12 * t), int(37 - 15 * t), int(49 - 17 * t), 255)

    glow = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    gd = ImageDraw.Draw(glow)
    gd.ellipse((230, 195, 794, 650), fill=(0, 210, 255, 88))
    gd.ellipse((65, 365, 425, 705), fill=(48, 155, 255, 68))
    gd.ellipse((600, 365, 955, 705), fill=(18, 224, 130, 72))
    content = Image.alpha_composite(content, glow.filter(ImageFilter.GaussianBlur(52)))

    d = ImageDraw.Draw(content)
    d.rounded_rectangle((pad + 34, pad + 34, S - pad - 34, S - pad - 34), radius=rad - 28, outline=(74, 118, 146, 135), width=4)
    d.line((118, 738, 906, 738), fill=(80, 102, 126, 115), width=4)

    def draw_monitor(box, bezel_r, sp, border_col, c_top, c_bot):
        nonlocal content
        x1, y1, x2, y2 = box
        cx, w, h = (x1 + x2) // 2, x2 - x1, y2 - y1
        sh = Image.new("RGBA", (S, S), (0, 0, 0, 0))
        ImageDraw.Draw(sh).rounded_rectangle((x1 + 4, y1 + 14, x2 + 4, y2 + 18), radius=bezel_r, fill=(0, 0, 0, 165))
        content = Image.alpha_composite(content, sh.filter(ImageFilter.GaussianBlur(14)))
        dr = ImageDraw.Draw(content)
        nw, nh = int(w * 0.16), int(h * 0.13)
        dr.rectangle((cx - nw // 2, y2 - 4, cx + nw // 2, y2 + nh), fill=(48, 56, 70, 255))
        bw, bh = int(w * 0.42), int(h * 0.062)
        dr.rounded_rectangle((cx - bw // 2, y2 + nh - 6, cx + bw // 2, y2 + nh + bh), radius=10, fill=(64, 74, 92, 255), outline=(110, 130, 152, 180), width=2)
        dr.rounded_rectangle(box, radius=bezel_r, fill=(22, 28, 36, 255), outline=border_col, width=5)
        sx1, sy1, sx2, sy2 = x1 + sp, y1 + sp, x2 - sp, y2 - sp
        sw, shh = sx2 - sx1, sy2 - sy1
        sc = Image.new("RGBA", (sw, shh), (0, 0, 0, 0))
        spx = sc.load()
        for yy in range(shh):
            t = yy / max(1, shh - 1)
            rgb = tuple(int(c_top[i] + (c_bot[i] - c_top[i]) * t) for i in range(3)) + (255,)
            for xx in range(sw):
                spx[xx, yy] = rgb
        sm = Image.new("L", (sw, shh), 0)
        ImageDraw.Draw(sm).rounded_rectangle((0, 0, sw - 1, shh - 1), radius=max(8, bezel_r - 10), fill=255)
        content.paste(sc, (sx1, sy1), sm)
        return (sx1, sy1, sx2, sy2)

    sx1, sy1, sx2, sy2 = draw_monitor((274, 256, 750, 588), 26, 18, (88, 228, 255, 220), (12, 74, 102), (8, 42, 62))
    d = ImageDraw.Draw(content)
    d.rounded_rectangle((sx1 + 4, sy1 + 4, sx2 - 4, sy2 - 4), radius=14, outline=(56, 228, 255, 210), width=4)
    for i in range(3):
        ty1 = sy1 + 26 + i * 70
        d.rounded_rectangle((sx1 + 20, ty1, sx1 + 110, ty1 + 54), radius=8, fill=(72, 232, 255, 215) if i == 0 else (28, 128, 158, 155), outline=(155, 246, 255, 255) if i == 0 else (64, 185, 215, 165), width=3)
    fx1, fy1, fx2, fy2 = sx1 + 132, sy1 + 28, sx2 - 24, sy2 - 56
    for cx, cy, dx, dy in [(fx1, fy1, 1, 1), (fx2, fy1, -1, 1), (fx1, fy2, 1, -1), (fx2, fy2, -1, -1)]:
        d.line((cx, cy, cx + dx * 25, cy), fill=(108, 240, 255, 240), width=5)
        d.line((cx, cy, cx, cy + dy * 25), fill=(108, 240, 255, 240), width=5)
    d.rounded_rectangle((fx1 + 20, fy1 + 24, fx2 - 20, fy2 - 24), radius=14, fill=(75, 232, 255, 240))
    for i in range(4):
        dx = (fx1 + fx2) // 2 - 42 + i * 28
        d.ellipse((dx - 6, sy2 - 34, dx + 6, sy2 - 22), fill=(150, 248, 255, 255) if i == 0 else (65, 165, 195, 195))

    lx1, ly1, lx2, ly2 = draw_monitor((94, 420, 404, 648), 22, 14, (82, 180, 255, 225), (14, 40, 72), (8, 22, 42))
    d = ImageDraw.Draw(content)
    d.rounded_rectangle((lx1 + 3, ly1 + 3, lx2 - 3, ly2 - 3), radius=11, outline=(58, 168, 255, 205), width=4)
    for r in range(2):
        for c in range(3):
            qx1, qy1 = lx1 + 16 + c * 59, ly1 + 18 + r * 44
            amb = (r == 0 and c == 2) or (r == 1 and c == 1)
            d.rounded_rectangle((qx1, qy1, qx1 + 50, qy1 + 34), radius=6, fill=(245, 180, 56, 230) if amb else (34, 108, 172, 195), outline=(255, 214, 110, 255) if amb else (92, 196, 255, 220), width=3)
    for i, (bh, bc_) in enumerate([(60, (72, 190, 255, 240)), (45, (250, 188, 62, 240)), (70, (72, 215, 255, 240))]):
        bx = lx1 + 206 + i * 19
        d.rounded_rectangle((bx, ly1 + 18, bx + 11, ly1 + 92), radius=4, fill=(24, 52, 82, 210))
        d.rounded_rectangle((bx, ly1 + 92 - bh, bx + 11, ly1 + 92), radius=4, fill=bc_)
    for r in range(2):
        for c in range(6):
            bx, by = lx1 + 16 + c * 27, ly1 + 118 + r * 25
            amb = (r == 0 and c == 4) or (r == 1 and c == 2)
            d.rounded_rectangle((bx, by, bx + 19, by + 17), radius=4, fill=(250, 188, 62, 242) if amb else (56, 152, 235, 212))
    for i, ky in enumerate([136, 154, 128]):
        fx = lx1 + 202 + i * 22
        d.line((fx, ly1 + 116, fx, ly1 + 174), fill=(68, 128, 184, 210), width=4)
        d.rounded_rectangle((fx - 7, ly1 + ky - 5, fx + 7, ly1 + ky + 5), radius=3, fill=(150, 218, 255, 255))

    rx1, ry1, rx2, ry2 = draw_monitor((620, 420, 930, 648), 22, 14, (52, 238, 150, 230), (10, 56, 40), (6, 32, 24))
    d = ImageDraw.Draw(content)
    d.rounded_rectangle((rx1 + 3, ry1 + 3, rx2 - 3, ry2 - 3), radius=11, outline=(46, 228, 138, 212), width=4)
    d.rounded_rectangle((rx1 + 16, ry1 + 18, rx1 + 122, ry1 + 116), radius=10, fill=(16, 86, 62, 218), outline=(66, 242, 156, 238), width=4)
    scx, scy = rx1 + 69, ry1 + 54
    d.ellipse((scx - 18, scy - 18, scx + 18, scy + 18), fill=(72, 242, 156, 248))
    d.pieslice((scx - 34, scy + 16, scx + 34, scy + 68), start=180, end=360, fill=(72, 242, 156, 248))
    d.rounded_rectangle((rx1 + 138, ry1 + 18, rx2 - 18, ry1 + 32), radius=6, fill=(72, 242, 156, 248))
    d.rounded_rectangle((rx1 + 138, ry1 + 42, rx2 - 38, ry1 + 52), radius=4, fill=(48, 178, 118, 224))
    d.rounded_rectangle((rx1 + 138, ry1 + 70, rx1 + 200, ry1 + 110), radius=6, fill=(28, 146, 98, 224), outline=(88, 244, 168, 238), width=3)
    for i, w_off in enumerate([60, 48, 56]):
        yy = ry1 + 74 + i * 13
        d.rounded_rectangle((rx1 + 210, yy, rx1 + 210 + w_off, yy + 7), radius=3, fill=(64, 218, 142, 228))
    for i, w_tot in enumerate([154, 122, 182]):
        yy = ry1 + 132 + i * 17
        d.rounded_rectangle((rx1 + 16, yy, rx1 + 16 + w_tot, yy + 8), radius=4, fill=(52, 200, 128, 218))

    final = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    final.paste(content, (0, 0), squircle_mask)
    ImageDraw.Draw(final).rounded_rectangle(rect, radius=rad, outline=(90, 112, 138, 185), width=6)
    final.resize((512, 512), Image.Resampling.LANCZOS).save(out_png, format="PNG")
    final.resize((256, 256), Image.Resampling.LANCZOS).save(out_ico, format="ICO", sizes=SIZES)
    print(f"Generated {out_png} and {out_ico}")


if __name__ == "__main__":
    if len(sys.argv) > 1 and Path(sys.argv[1]).exists():
        convert_png_to_ico(Path(sys.argv[1]))
    else:
        generate_default_icon()
