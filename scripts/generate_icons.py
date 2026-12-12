"""Generate crisp multi-resolution application icons (icon.png and icon.ico)."""

from __future__ import annotations

import os
from PIL import Image, ImageDraw, ImageFont


def create_app_icon(size: int = 512) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Rounded square cobalt-blue gradient card
    pad = int(size * 0.06)
    radius = int(size * 0.22)

    # Vertical gradient fill via mask
    grad = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    gdraw = ImageDraw.Draw(grad)
    top_rgb = (37, 99, 235)     # #2563EB
    bot_rgb = (29, 78, 216)     # #1D4ED8
    for y in range(pad, size - pad):
        t = (y - pad) / max(1, (size - 2 * pad))
        r = int(top_rgb[0] * (1 - t) + bot_rgb[0] * t)
        g = int(top_rgb[1] * (1 - t) + bot_rgb[1] * t)
        b = int(top_rgb[2] * (1 - t) + bot_rgb[2] * t)
        gdraw.line([(pad, y), (size - pad, y)], fill=(r, g, b, 255))

    mask = Image.new("L", (size, size), 0)
    mdraw = ImageDraw.Draw(mask)
    mdraw.rounded_rectangle([pad, pad, size - pad, size - pad], radius=radius, fill=255)
    img.paste(grad, (0, 0), mask)

    # Subtle inner top highlight
    draw = ImageDraw.Draw(img)
    draw.rounded_rectangle(
        [pad + 2, pad + 2, size - pad - 2, size - pad - 2],
        radius=radius - 2,
        outline=(147, 197, 253, 90),
        width=max(2, size // 128),
    )

    # Back red-accent PDF sheet (left-top)
    s1 = [int(size * 0.17), int(size * 0.18), int(size * 0.62), int(size * 0.72)]
    draw.rounded_rectangle(s1, radius=int(size * 0.06), fill=(255, 255, 255, 235))
    # Red PDF badge strip
    b1 = [int(size * 0.22), int(size * 0.25), int(size * 0.50), int(size * 0.38)]
    draw.rounded_rectangle(b1, radius=int(size * 0.03), fill=(220, 38, 38, 255))

    # Front Word document sheet (right-bottom) with soft shadow
    shadow = [int(size * 0.39), int(size * 0.31), int(size * 0.84), int(size * 0.85)]
    draw.rounded_rectangle(shadow, radius=int(size * 0.06), fill=(15, 23, 42, 70))
    s2 = [int(size * 0.37), int(size * 0.29), int(size * 0.82), int(size * 0.83)]
    draw.rounded_rectangle(s2, radius=int(size * 0.06), fill=(250, 249, 246, 255))

    # Blue W badge on Word sheet
    b2 = [int(size * 0.43), int(size * 0.36), int(size * 0.62), int(size * 0.55)]
    draw.rounded_rectangle(b2, radius=int(size * 0.04), fill=(37, 99, 235, 255))

    # Clean text lines on Word sheet
    line_color = (148, 163, 184, 220)
    lh = max(4, int(size * 0.028))
    draw.rounded_rectangle(
        [int(size * 0.66), int(size * 0.40), int(size * 0.76), int(size * 0.40) + lh],
        radius=lh // 2,
        fill=line_color,
    )
    draw.rounded_rectangle(
        [int(size * 0.66), int(size * 0.48), int(size * 0.76), int(size * 0.48) + lh],
        radius=lh // 2,
        fill=line_color,
    )
    for row_y in (0.62, 0.70, 0.77):
        right_x = 0.76 if row_y != 0.77 else 0.66
        draw.rounded_rectangle(
            [int(size * 0.43), int(size * row_y), int(size * right_x), int(size * row_y) + lh],
            radius=lh // 2,
            fill=(100, 116, 139, 190),
        )

    # Crisp "PDF" and "W" labels
    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
    if not os.path.exists(font_path):
        font_path = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
    try:
        f_pdf = ImageFont.truetype(font_path, int(size * 0.085))
        f_w = ImageFont.truetype(font_path, int(size * 0.125))
    except Exception:
        f_pdf = ImageFont.load_default()
        f_w = ImageFont.load_default()

    draw.text((int(size * 0.36), int(size * 0.315)), "PDF", fill=(255, 255, 255, 255), font=f_pdf, anchor="mm")
    draw.text((int(size * 0.525), int(size * 0.458)), "W", fill=(255, 255, 255, 255), font=f_w, anchor="mm")

    return img


def main() -> None:
    out_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "resources", "icons")
    os.makedirs(out_dir, exist_ok=True)

    icon_512 = create_app_icon(512)
    png_path = os.path.join(out_dir, "icon.png")
    ico_path = os.path.join(out_dir, "icon.ico")

    icon_512.save(png_path, format="PNG")
    icon_512.save(
        ico_path,
        format="ICO",
        sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (16, 16)],
    )
    print(f"Generated icons: {png_path}, {ico_path}")


if __name__ == "__main__":
    main()
