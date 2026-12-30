#!/usr/bin/env python3
"""Generate the PWA PNG icons (green rounded square + white barcode).

Pure standard library (zlib/struct) so it runs anywhere, including the
GitHub Actions runner that deploys GitHub Pages. The PNGs are generated
at deploy time because the publishing path used for this repository can
only push UTF-8 text files.
"""
import struct
import sys
import zlib
from pathlib import Path

GREEN = (0x14, 0x53, 0x2D, 255)
WHITE = (255, 255, 255, 255)
CLEAR = (0, 0, 0, 0)
# Barcode bars from icon.svg, in a 512x512 viewBox: (x, width), y=150, h=212.
BARS = [(96, 26), (142, 14), (176, 38), (234, 14), (268, 26), (314, 14), (348, 38)]


def pixel(x, y, size, full_bleed, bar_scale):
    """RGBA for one pixel; coordinates are in the 512 viewBox space."""
    vx = x * 512 / size
    vy = y * 512 / size
    if not full_bleed:
        r = 96  # corner radius from icon.svg
        cx = min(max(vx, r), 512 - r)
        cy = min(max(vy, r), 512 - r)
        if (vx - cx) ** 2 + (vy - cy) ** 2 > r * r:
            return CLEAR
    # Barcode, optionally shrunk toward the centre (maskable safe zone).
    bx = 256 + (vx - 256) / bar_scale
    by = 256 + (vy - 256) / bar_scale
    if 150 <= by <= 362:
        for bar_x, bar_w in BARS:
            if bar_x <= bx <= bar_x + bar_w:
                return WHITE
    return GREEN


def write_png(path, size, full_bleed=False, bar_scale=1.0):
    raw = bytearray()
    for y in range(size):
        raw.append(0)  # filter: none
        for x in range(size):
            raw.extend(pixel(x, y, size, full_bleed, bar_scale))

    def chunk(tag, data):
        body = tag + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    png = b"\x89PNG\r\n\x1a\n"
    png += chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0))
    png += chunk(b"IDAT", zlib.compress(bytes(raw), 9))
    png += chunk(b"IEND", b"")
    Path(path).write_bytes(png)
    print(f"wrote {path} ({size}x{size}, {len(png)} bytes)")


def main():
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent
    out.mkdir(parents=True, exist_ok=True)
    write_png(out / "icon-192.png", 192)
    write_png(out / "icon-512.png", 512)
    write_png(out / "icon-maskable-512.png", 512, full_bleed=True, bar_scale=0.78)
    write_png(out / "apple-touch-icon.png", 180, full_bleed=True)


if __name__ == "__main__":
    main()
