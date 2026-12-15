"""Draw the add-in icon of the Word panel in the sizes Office asks for.

A development utility with no dependencies: it writes PNG itself. The picture is the one the
retained ribbon uses — a sheet with a green check — on a rounded blue tile.

Usage: python3 scripts/generate-panel-icons.py
"""
from pathlib import Path
import math, struct, zlib

OUT = Path(__file__).resolve().parents[1] / 'word-panel/web/icons'
SIZES = [16, 32, 64, 80, 128]
TILE, SHEET, FOLD, CHECK = '#305b85', '#ffffff', '#c9d9e8', '#27916b'
STEPS = 6  # samples along every pixel edge: a smooth edge at any size


def in_rounded(x, y, left, top, right, bottom, radius):
    cx = min(max(x, left + radius), right - radius)
    cy = min(max(y, top + radius), bottom - radius)
    return (x - cx) ** 2 + (y - cy) ** 2 <= radius ** 2


def to_segment(x, y, a, b):
    dx, dy = b[0] - a[0], b[1] - a[1]
    t = max(0, min(1, ((x - a[0]) * dx + (y - a[1]) * dy) / (dx * dx + dy * dy)))
    return math.hypot(x - a[0] - t * dx, y - a[1] - t * dy)


def on_sheet(x, y):
    """The sheet with its corner turned down: True inside, False on the fold, None outside."""
    if not in_rounded(x, y, 0.27, 0.17, 0.73, 0.83, 0.03): return None
    cut = (x - 0.58) - (y - 0.17)  # positive past the diagonal of the top-right corner
    if cut <= 0: return True
    return False if cut <= 0.07 else None


def on_check(x, y):
    return any(to_segment(x, y, a, b) <= 0.065 for a, b in [((0.36, 0.54), (0.47, 0.66)), ((0.47, 0.66), (0.68, 0.37))])


def colour_at(x, y):
    if on_check(x, y): return CHECK
    sheet = on_sheet(x, y)
    if sheet: return SHEET
    if sheet is False: return FOLD
    return TILE if in_rounded(x, y, 0, 0, 1, 1, 0.22) else None


def pixels(size):
    """The image as PNG scan lines: filter byte, then red, green, blue and alpha per pixel."""
    rows = bytearray()
    for py in range(size):
        rows.append(0)
        for px in range(size):
            seen = {}
            for sy in range(STEPS):
                for sx in range(STEPS):
                    colour = colour_at((px + (sx + 0.5) / STEPS) / size, (py + (sy + 0.5) / STEPS) / size)
                    seen[colour] = seen.get(colour, 0) + 1
            covered = sum(seen.values()) - seen.get(None, 0)
            rgb = [sum(int(colour[1 + 2 * i:3 + 2 * i], 16) * count for colour, count in seen.items() if colour) / covered for i in range(3)] if covered else [0, 0, 0]
            rows.extend([round(value) for value in rgb] + [round(255 * covered / (STEPS * STEPS))])
    return bytes(rows)


def chunk(kind, body):
    return struct.pack('>I', len(body)) + kind + body + struct.pack('>I', zlib.crc32(kind + body) & 0xFFFFFFFF)


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    for size in SIZES:
        head = struct.pack('>IIBBBBB', size, size, 8, 6, 0, 0, 0)
        (OUT / ('icon-%d.png' % size)).write_bytes(b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', head) + chunk(b'IDAT', zlib.compress(pixels(size), 9)) + chunk(b'IEND', b''))
    print('Drawn %d icons in %s' % (len(SIZES), OUT))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
