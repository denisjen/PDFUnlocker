"""Generate a crisp multi-resolution Windows .ico icon for PDF Unlocker (pure Python)."""

from __future__ import annotations

import math
import struct
import zlib
from pathlib import Path


def _encode_png(width: int, height: int, rgba: bytearray) -> bytes:
    def chunk(tag: bytes, data: bytes) -> bytes:
        return (
            struct.pack(">I", len(data))
            + tag
            + data
            + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)
        )

    raw = bytearray()
    stride = width * 4
    for y in range(height):
        raw.append(0)  # Filter type 0 (None)
        raw.extend(rgba[y * stride : (y + 1) * stride])

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 6, 0, 0, 0)
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", zlib.compress(bytes(raw), 9))
        + chunk(b"IEND", b"")
    )


def _render_icon_png(size: int) -> bytes:
    rgba = bytearray(size * size * 4)

    def blend_pixel(x: int, y: int, r: int, g: int, b: int, a: float) -> None:
        if x < 0 or y < 0 or x >= size or y >= size or a <= 0.0:
            return
        idx = (y * size + x) * 4
        dst_a = rgba[idx + 3] / 255.0
        out_a = a + dst_a * (1.0 - a)
        if out_a <= 0.0:
            return
        rgba[idx] = int((r * a + rgba[idx] * dst_a * (1.0 - a)) / out_a)
        rgba[idx + 1] = int((g * a + rgba[idx + 1] * dst_a * (1.0 - a)) / out_a)
        rgba[idx + 2] = int((b * a + rgba[idx + 2] * dst_a * (1.0 - a)) / out_a)
        rgba[idx + 3] = int(min(255, round(out_a * 255)))

    # Draw rounded-rectangle blue gradient badge + white unlocked padlock
    s = float(size)
    radius = s * 0.22
    pad = s * 0.06

    # Padlock geometry (normalized to [0, 1])
    body_l, body_r = 0.25, 0.75
    body_t, body_b = 0.48, 0.82
    body_rad = 0.07

    # Open shackle centered slightly right, lifted open on the right side
    sh_cx, sh_cy = 0.50, 0.44
    sh_r_outer = 0.19
    sh_r_inner = 0.11

    for y in range(size):
        ny = (y + 0.5) / s
        for x in range(size):
            nx = (x + 0.5) / s

            # 1) Rounded square background SDF
            qx = max(pad + radius - x, x - (size - 1 - pad - radius), 0.0)
            qy = max(pad + radius - y, y - (size - 1 - pad - radius), 0.0)
            dist = math.hypot(qx, qy) - radius
            bg_alpha = max(0.0, min(1.0, 0.5 - dist))
            if bg_alpha > 0.0:
                t = (nx * 0.4 + ny * 0.6)
                r = int(37 * (1 - t) + 29 * t)
                g = int(99 * (1 - t) + 78 * t)
                b = int(235 * (1 - t) + 216 * t)
                blend_pixel(x, y, r, g, b, bg_alpha)

            # 2) Unlocked shackle (arc on top + left leg down into body; right leg open)
            in_shackle = False
            dx = nx - sh_cx
            dy = ny - (sh_cy - 0.06)
            d_arc = math.hypot(dx, dy)
            if ny <= (sh_cy - 0.06) and sh_r_inner <= d_arc <= sh_r_outer:
                in_shackle = True
            # Left leg extends down to lock body
            if (sh_cx - sh_r_outer) <= nx <= (sh_cx - sh_r_inner) and (sh_cy - 0.06) <= ny <= body_t + 0.02:
                in_shackle = True
            # Short right open tip
            if (sh_cx + sh_r_inner) <= nx <= (sh_cx + sh_r_outer) and (sh_cy - 0.06) <= ny <= (sh_cy + 0.01):
                in_shackle = True

            if in_shackle:
                blend_pixel(x, y, 224, 242, 254, 1.0)

            # 3) Lock body rounded rect
            bx = max(body_l + body_rad - nx, nx - (body_r - body_rad), 0.0)
            by = max(body_t + body_rad - ny, ny - (body_b - body_rad), 0.0)
            b_dist = (math.hypot(bx, by) - body_rad) * s
            body_alpha = max(0.0, min(1.0, 0.5 - b_dist))
            if body_alpha > 0.0:
                blend_pixel(x, y, 255, 255, 255, body_alpha)

            # 4) Keyhole (emerald accent dot + stem)
            kh_d = math.hypot(nx - 0.50, ny - 0.62)
            in_keyhole = kh_d <= 0.055 or (0.475 <= nx <= 0.525 and 0.63 <= ny <= 0.73)
            if in_keyhole:
                blend_pixel(x, y, 16, 185, 129, 1.0)

    return _encode_png(size, size, rgba)


def create_ico(output_path: Path, sizes: tuple[int, ...] = (16, 32, 48, 64, 128, 256)) -> None:
    png_blobs = [_render_icon_png(sz) for sz in sizes]
    output_path.parent.mkdir(parents=True, exist_ok=True)

    header = struct.pack("<HHH", 0, 1, len(sizes))
    offset = 6 + 16 * len(sizes)
    entries = bytearray()
    for sz, blob in zip(sizes, png_blobs, strict=True):
        w = 0 if sz >= 256 else sz
        h = 0 if sz >= 256 else sz
        entries.extend(struct.pack("<BBBBHHII", w, h, 0, 0, 1, 32, len(blob), offset))
        offset += len(blob)

    output_path.write_bytes(header + bytes(entries) + b"".join(png_blobs))


if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    out = root / "assets" / "app.ico"
    create_ico(out)
    print(f"Generated icon: {out} ({out.stat().st_size} bytes)")
