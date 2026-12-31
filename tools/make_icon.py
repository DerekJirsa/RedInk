"""Draws the RedInk icon: a low-poly page with a red drop.

Writes app/assets/redink.ico, redink.svg and redink-256.png. Standard library only.
"""

import math
import struct
import zlib
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "app" / "assets"
CANVAS = 256.0
SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]

# The page, with its top right corner folded over.
P = {
    "tl": (42, 10), "t": (108, 10), "tf": (164, 10), "fr": (214, 60), "fc": (164, 60),
    "r": (214, 142), "br": (214, 246), "b": (120, 246), "bl": (42, 246), "l": (42, 120),
    "a": (110, 66), "c": (160, 118), "d": (96, 180), "e": (168, 200),
}
PAGE = [
    ("tl t a", "#ffffff"), ("t tf fc", "#eef1f6"), ("t fc a", "#f8f9fc"),
    ("tl a l", "#f1f3f8"), ("a fc c", "#e9edf4"), ("fc fr r", "#dde3ec"),
    ("fc r c", "#e3e8f0"), ("l a d", "#fbfcfe"), ("a c d", "#f4f6fa"),
    ("c r e", "#d8dee9"), ("d c e", "#eaeef4"), ("r br e", "#ced6e2"),
    ("l d bl", "#e5e9f1"), ("bl d b", "#d5dce7"), ("d e b", "#e0e5ee"),
    ("b e br", "#c6cfdd"),
]
FOLD = [("tf fr fc", "#aeb9ca")]

# The drop: its outline clockwise from the tip, and the point the facets meet in.
DROP = [
    (128, 58), (152, 96), (171, 128), (180, 157), (173, 186), (154, 207),
    (128, 215), (102, 207), (83, 186), (76, 157), (85, 128), (104, 96),
]
HEART = (116, 150)
DROP_SHADES = [
    "#e0242f", "#c81a27", "#ae121f", "#971019", "#850c15", "#7a0a12",
    "#8c0e17", "#a8141f", "#c61c28", "#e83b41", "#f4565a", "#ee3f46",
]


def shapes():
    """Every facet as (points, colour), back to front."""
    out = [([P[n] for n in names.split()], colour) for names, colour in PAGE + FOLD]
    for i, colour in enumerate(DROP_SHADES):
        out.append(([HEART, DROP[i], DROP[(i + 1) % len(DROP)]], colour))
    # A glint, so the shape still reads as a drop when it is small.
    out.append(([(99, 150), (110, 122), (112, 152)], "#ffb4b4"))
    return out


def rgb(colour):
    return tuple(int(colour[i:i + 2], 16) for i in (1, 3, 5))


def render(size):
    """RGBA rows, 4x4 samples per pixel."""
    samples = 4
    wide = size * samples
    scale = wide / CANVAS
    grid = [[None] * wide for _ in range(wide)]
    for points, colour in shapes():
        value = rgb(colour)
        pts = [(x * scale, y * scale) for x, y in points]
        top = max(0, int(min(y for _, y in pts)))
        bottom = min(wide - 1, int(math.ceil(max(y for _, y in pts))))
        for row in range(top, bottom + 1):
            y = row + 0.5
            crossings = []
            for i, (x1, y1) in enumerate(pts):
                x2, y2 = pts[(i + 1) % len(pts)]
                if (y1 <= y < y2) or (y2 <= y < y1):
                    crossings.append(x1 + (y - y1) / (y2 - y1) * (x2 - x1))
            crossings.sort()
            for start, end in zip(crossings[::2], crossings[1::2]):
                for col in range(max(0, math.ceil(start - 0.5)), min(wide, math.ceil(end - 0.5))):
                    grid[row][col] = value
    rows = []
    for y in range(size):
        line = bytearray()
        for x in range(size):
            hit = [grid[y * samples + j][x * samples + i]
                   for j in range(samples) for i in range(samples)]
            hit = [h for h in hit if h is not None]
            if hit:
                line += bytes(round(sum(h[k] for h in hit) / len(hit)) for k in range(3))
                line.append(round(255 * len(hit) / (samples * samples)))
            else:
                line += b"\0\0\0\0"
        rows.append(bytes(line))
    return rows


def png(size):
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    raw = b"".join(b"\0" + row for row in render(size))
    header = struct.pack(">IIBBBBB", size, size, 8, 6, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header)
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def ico(images):
    head = struct.pack("<HHH", 0, 1, len(images))
    offset = len(head) + 16 * len(images)
    entries, body = b"", b""
    for size, data in images:
        entries += struct.pack("<BBBBHHII", size % 256, size % 256, 0, 0, 1, 32, len(data), offset)
        offset += len(data)
        body += data
    return head + entries + body


def svg():
    polygons = "\n".join(
        '  <polygon points="{}" fill="{}" stroke="{}" stroke-width="0.6"/>'.format(
            " ".join(f"{x},{y}" for x, y in points), colour, colour)
        for points, colour in shapes())
    return f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">\n{polygons}\n</svg>\n'


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    images = [(size, png(size)) for size in SIZES]
    (OUT / "redink.ico").write_bytes(ico(images))
    (OUT / "redink-256.png").write_bytes(images[-1][1])
    (OUT / "redink.svg").write_text(svg(), encoding="utf-8")
    print("wrote", OUT)
