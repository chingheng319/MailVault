"""Generate crisp MailVault app icons (.png, .ico for Windows, .icns for macOS)."""

from __future__ import annotations

import platform
import shutil
import subprocess
from pathlib import Path

from PIL import Image, ImageDraw


def draw_icon(size: int = 1024) -> Image.Image:
    img = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)

    # Rounded square background with clean corporate blue gradient
    pad = int(size * 0.06)
    radius = int(size * 0.22)
    mask = Image.new("L", (size, size), 0)
    ImageDraw.Draw(mask).rounded_rectangle(
        [pad, pad, size - pad, size - pad], radius=radius, fill=255
    )

    grad = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    gdraw = ImageDraw.Draw(grad)
    top_rgb = (37, 99, 235)     # #2563eb
    bot_rgb = (29, 78, 216)     # #1d4ed8
    for y in range(pad, size - pad):
        t = (y - pad) / max(1, (size - 2 * pad))
        r = int(top_rgb[0] * (1 - t) + bot_rgb[0] * t)
        g = int(top_rgb[1] * (1 - t) + bot_rgb[1] * t)
        b = int(top_rgb[2] * (1 - t) + bot_rgb[2] * t)
        gdraw.line([(pad, y), (size - pad, y)], fill=(r, g, b, 255))

    img.paste(grad, (0, 0), mask)

    # Subtle inner border highlight
    draw.rounded_rectangle(
        [pad + 4, pad + 4, size - pad - 4, size - pad - 4],
        radius=radius - 2,
        outline=(255, 255, 255, 55),
        width=max(2, size // 180),
    )

    # White envelope body
    env_l = int(size * 0.21)
    env_r = int(size * 0.79)
    env_t = int(size * 0.30)
    env_b = int(size * 0.72)
    env_rad = int(size * 0.05)
    draw.rounded_rectangle(
        [env_l, env_t, env_r, env_b],
        radius=env_rad,
        fill=(255, 255, 255, 255),
    )

    # Envelope V-flap lines
    mid_x = size // 2
    flap_y = int(size * 0.54)
    stroke_w = max(4, int(size * 0.036))
    draw.line(
        [(env_l + int(size * 0.03), env_t + int(size * 0.04)), (mid_x, flap_y)],
        fill=(37, 99, 235, 255),
        width=stroke_w,
    )
    draw.line(
        [(env_r - int(size * 0.03), env_t + int(size * 0.04)), (mid_x, flap_y)],
        fill=(37, 99, 235, 255),
        width=stroke_w,
    )

    # Vault shield / lock badge at bottom-right corner
    bx, by = int(size * 0.72), int(size * 0.70)
    br = int(size * 0.14)
    draw.ellipse([bx - br, by - br, bx + br, by + br], fill=(16, 185, 129, 255), outline=(255, 255, 255, 255), width=max(4, size // 64))
    # Checkmark inside badge
    ck_w = max(4, int(size * 0.026))
    draw.line(
        [(bx - int(br * 0.42), by + int(br * 0.02)), (bx - int(br * 0.10), by + int(br * 0.34))],
        fill=(255, 255, 255, 255),
        width=ck_w,
    )
    draw.line(
        [(bx - int(br * 0.10), by + int(br * 0.34)), (bx + int(br * 0.45), by - int(br * 0.30))],
        fill=(255, 255, 255, 255),
        width=ck_w,
    )

    return img


def main() -> None:
    out_dir = Path(__file__).resolve().parent / "icons"
    out_dir.mkdir(parents=True, exist_ok=True)

    base = draw_icon(1024)
    png_path = out_dir / "mailvault.png"
    base.save(png_path, format="PNG")

    # Windows multi-size .ico
    ico_path = out_dir / "mailvault.ico"
    base.save(
        ico_path,
        format="ICO",
        sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)],
    )

    # macOS .icns via iconutil
    if platform.system() == "Darwin":
        iconset = out_dir / "mailvault.iconset"
        if iconset.exists():
            shutil.rmtree(iconset)
        iconset.mkdir()
        for px in (16, 32, 128, 256, 512):
            base.resize((px, px), Image.Resampling.LANCZOS).save(iconset / f"icon_{px}x{px}.png")
            base.resize((px * 2, px * 2), Image.Resampling.LANCZOS).save(iconset / f"icon_{px}x{px}@2x.png")
        icns_path = out_dir / "mailvault.icns"
        subprocess.run(["iconutil", "-c", "icns", str(iconset), "-o", str(icns_path)], check=True)
        shutil.rmtree(iconset)
        print(f"Generated: {png_path}, {ico_path}, {icns_path}")
    else:
        print(f"Generated: {png_path}, {ico_path}")


if __name__ == "__main__":
    main()
