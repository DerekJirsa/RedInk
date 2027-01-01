"""Makes the RedInk icon from app/assets/logo-source.png.

The source is a picture of a cream tile on a white background with a shadow. The tile is cut out, the rest
is made transparent, and it is scaled to each size Windows asks for.

Writes app/assets/redink.ico, redink-256.png and redink-1024.png. Standard library only.
"""

import math
import struct
import zlib
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "app" / "assets"
SOURCE = OUT / "logo-source.png"
SIZES = [16, 20, 24, 32, 40, 48, 64, 128, 256]

# The tile is warm (red minus blue is about 28 for the cream, more for the ink); the white around it and its
# shadow are grey (under 7).
WARMTH = 17
# Source pixels taken off the edge, where the tile is blended with the white behind it.
TRIM = 2
# Lines on each side that the outline is smoothed over.
REACH = 12


def read_png(path):
    """Width, height and RGB rows of an 8 bit RGB PNG that is not interlaced."""
    data = path.read_bytes()
    at, packed = 8, b""
    while at < len(data):
        length = struct.unpack(">I", data[at:at + 4])[0]
        kind, body = data[at + 4:at + 8], data[at + 8:at + 8 + length]
        if kind == b"IHDR":
            wide, high, depth, colour, _, _, interlace = struct.unpack(">IIBBBBB", body)
            if (depth, colour, interlace) != (8, 2, 0):
                raise SystemExit("the logo must be an 8 bit RGB PNG, not interlaced")
        elif kind == b"IDAT":
            packed += body
        at += 12 + length
    raw = zlib.decompress(packed)
    stride = wide * 3
    rows, above = [], bytearray(stride)
    for y in range(high):
        start = y * (stride + 1)
        method = raw[start]
        line = bytearray(raw[start + 1:start + 1 + stride])
        for x in range(stride):
            left = line[x - 3] if x >= 3 else 0
            up = above[x]
            if method == 1:
                line[x] = (line[x] + left) & 255
            elif method == 2:
                line[x] = (line[x] + up) & 255
            elif method == 3:
                line[x] = (line[x] + (left + up) // 2) & 255
            elif method == 4:
                corner = above[x - 3] if x >= 3 else 0
                guess = left + up - corner
                by_left, by_up, by_corner = abs(guess - left), abs(guess - up), abs(guess - corner)
                near = left if by_left <= by_up and by_left <= by_corner else up if by_up <= by_corner else corner
                line[x] = (line[x] + near) & 255
        rows.append(line)
        above = line
    return wide, high, rows


def span(warm):
    """First and last index of the tile along one line, trimmed, or None. Three in a row, so a speck does not count."""
    runs = [i for i in range(len(warm) - 2) if warm[i] and warm[i + 1] and warm[i + 2]]
    if not runs:
        return None
    first, last = runs[0] + TRIM, runs[-1] + 2 - TRIM
    return (first, last) if first <= last else None


def smooth(spans):
    """Each end replaced by the median of its neighbours: the shadow makes the raw outline ragged."""
    out = []
    for i, here in enumerate(spans):
        near = [s for s in spans[max(0, i - REACH):i + REACH + 1] if s is not None]
        if here is None:
            out.append(None)
            continue
        firsts, lasts = sorted(s[0] for s in near), sorted(s[1] for s in near)
        out.append((firsts[len(firsts) // 2], lasts[len(lasts) // 2]))
    return out


def cut_out():
    """The tile as a square of premultiplied RGBA tuples, clear outside it."""
    wide, high, rows = read_png(SOURCE)
    warm = [[line[x * 3] - line[x * 3 + 2] >= WARMTH for x in range(wide)] for line in rows]
    # The tile is convex, so a pixel is inside when it is inside both its row's and its column's span. The holes
    # in the nib and the gap in the pen are cream, and stay.
    across = smooth([span(line) for line in warm])
    down = smooth([span(column) for column in zip(*warm)])
    inside = [[across[y] is not None and down[x] is not None
               and across[y][0] <= x <= across[y][1] and down[x][0] <= y <= down[x][1]
               for x in range(wide)] for y in range(high)]
    ys = [y for y in range(high) if any(inside[y])]
    xs = [x for x in range(wide) if any(inside[y][x] for y in ys)]
    side = max(xs[-1] - xs[0], ys[-1] - ys[0]) + 1
    left = (xs[0] + xs[-1] + 1 - side) // 2
    top = (ys[0] + ys[-1] + 1 - side) // 2
    clear = (0, 0, 0, 0)
    return [[(*rows[y][x * 3:x * 3 + 3], 255) if 0 <= y < high and 0 <= x < wide and inside[y][x] else clear
             for x in range(left, left + side)] for y in range(top, top + side)]


def shrink_rows(rows, size):
    """Each row averaged down to `size` pixels, a source pixel counting by how much of it falls in each."""
    length = len(rows[0])
    step = length / size
    weights = []
    for i in range(size):
        start, end = i * step, (i + 1) * step
        weights.append([(j, (min(end, j + 1) - max(start, j)) / step)
                        for j in range(int(start), min(length, math.ceil(end)))])
    return [[tuple(sum(row[j][k] * w for j, w in cell) for k in range(4)) for cell in weights] for row in rows]


def render(tile, size):
    """RGBA rows at one size."""
    across = shrink_rows(tile, size)
    square = shrink_rows([list(column) for column in zip(*across)], size)
    rows = []
    for line in zip(*square):
        out = bytearray()
        for r, g, b, a in line:
            if a < 0.5:
                out += b"\0\0\0\0"
            else:
                out += bytes(min(255, round(v * 255 / a)) for v in (r, g, b))
                out.append(min(255, round(a)))
        rows.append(bytes(out))
    return rows


def png(tile, size):
    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))

    raw = b"".join(b"\0" + row for row in render(tile, size))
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


if __name__ == "__main__":
    tile = cut_out()
    images = [(size, png(tile, size)) for size in SIZES]
    (OUT / "redink.ico").write_bytes(ico(images))
    (OUT / "redink-256.png").write_bytes(images[-1][1])
    (OUT / "redink-1024.png").write_bytes(png(tile, 1024))
    print("wrote", OUT)
