"""
Pure-Python PNG drawing library with an embedded 7x9 bitmap font.
No external dependencies (uses only zlib + struct from stdlib).

Provides:
- Canvas class with: pixel, line, rect, fill_rect, circle, fill_circle,
  text, multiline_text, rounded_rect, arrow.
- save_png() encodes the canvas to a 24-bit PNG file.
"""
import zlib
import struct
import math
import unicodedata


# ============================================================================
# 7x9 BITMAP FONT (ASCII printable)
# Each glyph is 7 columns x 9 rows. "#" = pixel on, "." = pixel off.
# ============================================================================

_FONT_DEF = {
    " ": ["...", "...", "...", "...", "...", "...", "...", "...", "..."],
    "!": [".#.", ".#.", ".#.", ".#.", ".#.", ".#.", "...", ".#.", "..."],
    '"': ["#.#", "#.#", "#.#", "...", "...", "...", "...", "...", "..."],
    "#": [".#.#.", ".#.#.", "#####", ".#.#.", "#####", ".#.#.", ".#.#.", "...", "..."],
    "$": [".#.", "####", "#.#..", "###.", "..#.#", "####", ".#.", "...", "..."],
    "%": ["##..#", "##.#.", "..#..", ".#.##", "#..##", "...", "...", "...", "..."],
    "&": [".##..", "#..#.", "#..#.", ".##..", "#..#.#", "#...#", ".###.#", "...", "..."],
    "'": [".#.", ".#.", ".#.", "...", "...", "...", "...", "...", "..."],
    "(": ["..#", ".#.", "#..", "#..", "#..", ".#.", "..#", "...", "..."],
    ")": ["#..", ".#.", "..#", "..#", "..#", ".#.", "#..", "...", "..."],
    "*": ["...", "#.#.#", ".###.", "#####", ".###.", "#.#.#", "...", "...", "..."],
    "+": ["...", "..#..", "..#..", "#####", "..#..", "..#..", "...", "...", "..."],
    ",": ["...", "...", "...", "...", "...", ".##", ".##", ".#.", "#.."],
    "-": ["...", "...", "...", "...", "###", "...", "...", "...", "..."],
    ".": ["...", "...", "...", "...", "...", "...", "...", ".##", ".##"],
    "/": ["....#", "...#.", "..#..", ".#...", "#....", "...", "...", "...", "..."],
    "0": [".###.", "#...#", "#..##", "#.#.#", "##..#", "#...#", ".###.", "...", "..."],
    "1": ["..#..", ".##..", "..#..", "..#..", "..#..", "..#..", ".###.", "...", "..."],
    "2": [".###.", "#...#", "....#", "...#.", "..#..", ".#...", "#####", "...", "..."],
    "3": [".###.", "#...#", "....#", "..##.", "....#", "#...#", ".###.", "...", "..."],
    "4": ["...#.", "..##.", ".#.#.", "#..#.", "#####", "...#.", "...#.", "...", "..."],
    "5": ["#####", "#....", "####.", "....#", "....#", "#...#", ".###.", "...", "..."],
    "6": [".###.", "#....", "#....", "####.", "#...#", "#...#", ".###.", "...", "..."],
    "7": ["#####", "....#", "...#.", "..#..", ".#...", ".#...", ".#...", "...", "..."],
    "8": [".###.", "#...#", "#...#", ".###.", "#...#", "#...#", ".###.", "...", "..."],
    "9": [".###.", "#...#", "#...#", ".####", "....#", "....#", ".###.", "...", "..."],
    ":": ["...", "...", ".##", ".##", "...", ".##", ".##", "...", "..."],
    ";": ["...", "...", ".##", ".##", "...", ".##", ".##", ".#.", "#.."],
    "<": ["....#", "...#.", "..#..", ".#...", "..#..", "...#.", "....#", "...", "..."],
    "=": ["...", "...", "###", "...", "###", "...", "...", "...", "..."],
    ">": ["#....", ".#...", "..#..", "...#.", "..#..", ".#...", "#....", "...", "..."],
    "?": [".###.", "#...#", "....#", "...#.", "..#..", "...", "..#..", "...", "..."],
    "@": [".###.", "#...#", "#.###", "#.#.#", "#.###", "#....", ".###.", "...", "..."],
    "A": [".###.", "#...#", "#...#", "#...#", "#####", "#...#", "#...#", "...", "..."],
    "B": ["####.", "#...#", "#...#", "####.", "#...#", "#...#", "####.", "...", "..."],
    "C": [".###.", "#...#", "#....", "#....", "#....", "#...#", ".###.", "...", "..."],
    "D": ["####.", "#...#", "#...#", "#...#", "#...#", "#...#", "####.", "...", "..."],
    "E": ["#####", "#....", "#....", "####.", "#....", "#....", "#####", "...", "..."],
    "F": ["#####", "#....", "#....", "####.", "#....", "#....", "#....", "...", "..."],
    "G": [".###.", "#...#", "#....", "#.###", "#...#", "#...#", ".####", "...", "..."],
    "H": ["#...#", "#...#", "#...#", "#####", "#...#", "#...#", "#...#", "...", "..."],
    "I": [".###.", "..#..", "..#..", "..#..", "..#..", "..#..", ".###.", "...", "..."],
    "J": ["..###", "...#.", "...#.", "...#.", "...#.", "#..#.", ".##..", "...", "..."],
    "K": ["#...#", "#..#.", "#.#..", "##...", "#.#..", "#..#.", "#...#", "...", "..."],
    "L": ["#....", "#....", "#....", "#....", "#....", "#....", "#####", "...", "..."],
    "M": ["#...#", "##.##", "#.#.#", "#.#.#", "#...#", "#...#", "#...#", "...", "..."],
    "N": ["#...#", "##..#", "#.#.#", "#.#.#", "#.#.#", "#..##", "#...#", "...", "..."],
    "O": [".###.", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", "...", "..."],
    "P": ["####.", "#...#", "#...#", "####.", "#....", "#....", "#....", "...", "..."],
    "Q": [".###.", "#...#", "#...#", "#...#", "#.#.#", "#..#.", ".##.#", "...", "..."],
    "R": ["####.", "#...#", "#...#", "####.", "#.#..", "#..#.", "#...#", "...", "..."],
    "S": [".####", "#....", "#....", ".###.", "....#", "....#", "####.", "...", "..."],
    "T": ["#####", "..#..", "..#..", "..#..", "..#..", "..#..", "..#..", "...", "..."],
    "U": ["#...#", "#...#", "#...#", "#...#", "#...#", "#...#", ".###.", "...", "..."],
    "V": ["#...#", "#...#", "#...#", "#...#", "#...#", ".#.#.", "..#..", "...", "..."],
    "W": ["#...#", "#...#", "#...#", "#.#.#", "#.#.#", "##.##", "#...#", "...", "..."],
    "X": ["#...#", "#...#", ".#.#.", "..#..", ".#.#.", "#...#", "#...#", "...", "..."],
    "Y": ["#...#", "#...#", ".#.#.", "..#..", "..#..", "..#..", "..#..", "...", "..."],
    "Z": ["#####", "....#", "...#.", "..#..", ".#...", "#....", "#####", "...", "..."],
    "[": [".###", ".#..", ".#..", ".#..", ".#..", ".#..", ".###", "...", "..."],
    "\\": ["#....", ".#...", "..#..", "...#.", "....#", "...", "...", "...", "..."],
    "]": ["###.", "..#.", "..#.", "..#.", "..#.", "..#.", "###.", "...", "..."],
    "^": [".#.", "#.#", "...", "...", "...", "...", "...", "...", "..."],
    "_": ["...", "...", "...", "...", "...", "...", "...", "...", "###"],
    "`": ["#..", ".#.", "...", "...", "...", "...", "...", "...", "..."],
    "a": ["...", "...", ".###.", "....#", ".####", "#...#", ".####", "...", "..."],
    "b": ["#....", "#....", "####.", "#...#", "#...#", "#...#", "####.", "...", "..."],
    "c": ["...", "...", ".###.", "#....", "#....", "#....", ".###.", "...", "..."],
    "d": ["....#", "....#", ".####", "#...#", "#...#", "#...#", ".####", "...", "..."],
    "e": ["...", "...", ".###.", "#...#", "#####", "#....", ".###.", "...", "..."],
    "f": ["..##.", ".#..#", ".#...", "###..", ".#...", ".#...", ".#...", "...", "..."],
    "g": ["...", "...", ".####", "#...#", "#...#", ".####", "....#", "....#", ".###."],
    "h": ["#....", "#....", "####.", "#...#", "#...#", "#...#", "#...#", "...", "..."],
    "i": ["..#..", "...", "..#..", "..#..", "..#..", "..#..", "..#..", "...", "..."],
    "j": ["...#.", "...", "...#.", "...#.", "...#.", "...#.", "...#.", "#..#.", ".##.."],
    "k": ["#....", "#....", "#..#.", "#.#..", "##...", "#.#..", "#..#.", "...", "..."],
    "l": ["..#..", "..#..", "..#..", "..#..", "..#..", "..#..", "..#..", "...", "..."],
    "m": ["...", "...", "##.#.", "#.#.#", "#.#.#", "#...#", "#...#", "...", "..."],
    "n": ["...", "...", "####.", "#...#", "#...#", "#...#", "#...#", "...", "..."],
    "o": ["...", "...", ".###.", "#...#", "#...#", "#...#", ".###.", "...", "..."],
    "p": ["...", "...", "####.", "#...#", "#...#", "####.", "#....", "#....", "#...."],
    "q": ["...", "...", ".####", "#...#", "#...#", ".####", "....#", "....#", "....#"],
    "r": ["...", "...", "#.##.", "##..#", "#....", "#....", "#....", "...", "..."],
    "s": ["...", "...", ".####", "#....", ".###.", "....#", "####.", "...", "..."],
    "t": [".#...", ".#...", "###..", ".#...", ".#...", ".#..#", "..##.", "...", "..."],
    "u": ["...", "...", "#...#", "#...#", "#...#", "#...#", ".####", "...", "..."],
    "v": ["...", "...", "#...#", "#...#", "#...#", ".#.#.", "..#..", "...", "..."],
    "w": ["...", "...", "#...#", "#.#.#", "#.#.#", "##.##", "#...#", "...", "..."],
    "x": ["...", "...", "#...#", ".#.#.", "..#..", ".#.#.", "#...#", "...", "..."],
    "y": ["...", "...", "#...#", "#...#", "#...#", ".####", "....#", "#...#", ".###."],
    "z": ["...", "...", "#####", "...#.", "..#..", ".#...", "#####", "...", "..."],
    "{": ["..##.", ".#...", ".#...", "##...", ".#...", ".#...", "..##.", "...", "..."],
    "|": ["..#..", "..#..", "..#..", "..#..", "..#..", "..#..", "..#..", "...", "..."],
    "}": [".##..", "...#.", "...#.", "...##", "...#.", "...#.", ".##..", "...", "..."],
    "~": [".##.#", "#.##.", "...", "...", "...", "...", "...", "...", "..."],
}


def _normalize_glyph(rows):
    """Pad/truncate each glyph row to exactly 7 chars, and ensure 9 rows."""
    out = []
    for r in rows:
        if len(r) < 7:
            r = r + "." * (7 - len(r))
        else:
            r = r[:7]
        out.append(r)
    while len(out) < 9:
        out.append("." * 7)
    return out[:9]


_FONT = {ch: _normalize_glyph(rows) for ch, rows in _FONT_DEF.items()}


def _ascii_fold(text):
    """Strip diacritics so we can render French in our ASCII font."""
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


# ============================================================================
# CANVAS / DRAWING API
# ============================================================================


class Canvas:
    """RGBA pixel canvas. Coordinates: (x=col, y=row), origin top-left."""

    def __init__(self, width, height, bg=(255, 255, 255)):
        self.w = width
        self.h = height
        # Flat row-major buffer: 4 bytes per pixel (RGBA)
        self.px = bytearray([bg[0], bg[1], bg[2], 255]) * (width * height)

    def _set(self, x, y, color):
        if 0 <= x < self.w and 0 <= y < self.h:
            i = (y * self.w + x) * 4
            if len(color) == 4:
                # Alpha blend
                a = color[3] / 255.0
                self.px[i] = int(color[0] * a + self.px[i] * (1 - a))
                self.px[i + 1] = int(color[1] * a + self.px[i + 1] * (1 - a))
                self.px[i + 2] = int(color[2] * a + self.px[i + 2] * (1 - a))
            else:
                self.px[i] = color[0]
                self.px[i + 1] = color[1]
                self.px[i + 2] = color[2]
                self.px[i + 3] = 255

    def pixel(self, x, y, color):
        self._set(x, y, color)

    def fill_rect(self, x, y, w, h, color):
        x0 = max(0, x)
        y0 = max(0, y)
        x1 = min(self.w, x + w)
        y1 = min(self.h, y + h)
        for yy in range(y0, y1):
            for xx in range(x0, x1):
                self._set(xx, yy, color)

    def rect(self, x, y, w, h, color, thickness=1):
        for t in range(thickness):
            self.fill_rect(x + t, y + t, w - 2 * t, 1, color)
            self.fill_rect(x + t, y + h - 1 - t, w - 2 * t, 1, color)
            self.fill_rect(x + t, y + t, 1, h - 2 * t, color)
            self.fill_rect(x + w - 1 - t, y + t, 1, h - 2 * t, color)

    def line(self, x0, y0, x1, y1, color, thickness=1):
        # Bresenham
        dx = abs(x1 - x0)
        dy = -abs(y1 - y0)
        sx = 1 if x0 < x1 else -1
        sy = 1 if y0 < y1 else -1
        err = dx + dy
        x, y = x0, y0
        while True:
            for tx in range(-thickness // 2, thickness // 2 + 1):
                for ty in range(-thickness // 2, thickness // 2 + 1):
                    self._set(x + tx, y + ty, color)
            if x == x1 and y == y1:
                break
            e2 = 2 * err
            if e2 >= dy:
                err += dy
                x += sx
            if e2 <= dx:
                err += dx
                y += sy

    def fill_circle(self, cx, cy, r, color):
        for y in range(-r, r + 1):
            for x in range(-r, r + 1):
                if x * x + y * y <= r * r:
                    self._set(cx + x, cy + y, color)

    def circle(self, cx, cy, r, color, thickness=1):
        for y in range(-r, r + 1):
            for x in range(-r, r + 1):
                d2 = x * x + y * y
                if (r - thickness) ** 2 <= d2 <= r * r:
                    self._set(cx + x, cy + y, color)

    def rounded_rect(self, x, y, w, h, radius, color, fill=True, thickness=2):
        r = min(radius, w // 2, h // 2)
        if fill:
            # 4 rectangles + 4 corner circles
            self.fill_rect(x + r, y, w - 2 * r, h, color)
            self.fill_rect(x, y + r, r, h - 2 * r, color)
            self.fill_rect(x + w - r, y + r, r, h - 2 * r, color)
            self.fill_circle(x + r, y + r, r, color)
            self.fill_circle(x + w - r - 1, y + r, r, color)
            self.fill_circle(x + r, y + h - r - 1, r, color)
            self.fill_circle(x + w - r - 1, y + h - r - 1, r, color)
        else:
            # Border: top, bottom, sides + arcs at corners
            for t in range(thickness):
                self.fill_rect(x + r, y + t, w - 2 * r, 1, color)
                self.fill_rect(x + r, y + h - 1 - t, w - 2 * r, 1, color)
                self.fill_rect(x + t, y + r, 1, h - 2 * r, color)
                self.fill_rect(x + w - 1 - t, y + r, 1, h - 2 * r, color)
            # Corner arcs
            for cx_off, cy_off in [(r, r), (w - r - 1, r), (r, h - r - 1),
                                   (w - r - 1, h - r - 1)]:
                cx, cy = x + cx_off, y + cy_off
                for yy in range(-r, r + 1):
                    for xx in range(-r, r + 1):
                        d2 = xx * xx + yy * yy
                        if (r - thickness) ** 2 <= d2 <= r * r:
                            # only draw the outer corner quadrant
                            if (cx_off == r and xx <= 0 and yy <= 0) or \
                               (cx_off != r and xx >= 0 and yy <= 0) or \
                               (cy_off != r and xx <= 0 and yy >= 0) or \
                               (cy_off != r and cx_off != r and xx >= 0 and yy >= 0):
                                self._set(cx + xx, cy + yy, color)

    def text(self, text, x, y, color, scale=2, spacing=1):
        """Draw text using the 7x9 bitmap font, scaled by `scale`."""
        text = _ascii_fold(str(text))
        cx = x
        for ch in text:
            glyph = _FONT.get(ch, _FONT.get("?"))
            for row in range(9):
                for col in range(7):
                    if glyph[row][col] == "#":
                        # Draw a scale x scale pixel block
                        self.fill_rect(cx + col * scale, y + row * scale,
                                       scale, scale, color)
            cx += (7 + spacing) * scale

    def text_centered(self, text, x, y, w, color, scale=2, spacing=1):
        """Center text horizontally inside box of width w starting at x."""
        text = _ascii_fold(str(text))
        text_w = len(text) * (7 + spacing) * scale - spacing * scale
        tx = x + (w - text_w) // 2
        self.text(text, tx, y, color, scale, spacing)

    def multiline_text(self, lines, x, y, color, scale=2, line_height=None,
                        center_in_w=None):
        if line_height is None:
            line_height = 9 * scale + 4
        for i, line in enumerate(lines):
            yy = y + i * line_height
            if center_in_w is not None:
                self.text_centered(line, x, yy, center_in_w, color, scale)
            else:
                self.text(line, x, yy, color, scale)

    def arrow(self, x0, y0, x1, y1, color, thickness=2, head=10):
        self.line(x0, y0, x1, y1, color, thickness)
        # Compute arrow head
        ang = math.atan2(y1 - y0, x1 - x0)
        a1 = ang + math.radians(150)
        a2 = ang - math.radians(150)
        hx1 = int(x1 + head * math.cos(a1))
        hy1 = int(y1 + head * math.sin(a1))
        hx2 = int(x1 + head * math.cos(a2))
        hy2 = int(y1 + head * math.sin(a2))
        self.line(x1, y1, hx1, hy1, color, thickness)
        self.line(x1, y1, hx2, hy2, color, thickness)

    def gradient_rect(self, x, y, w, h, c1, c2, vertical=True):
        for i in range(h if vertical else w):
            t = i / max(1, (h if vertical else w) - 1)
            r = int(c1[0] + (c2[0] - c1[0]) * t)
            g = int(c1[1] + (c2[1] - c1[1]) * t)
            b = int(c1[2] + (c2[2] - c1[2]) * t)
            if vertical:
                self.fill_rect(x, y + i, w, 1, (r, g, b))
            else:
                self.fill_rect(x + i, y, 1, h, (r, g, b))


# ============================================================================
# PNG ENCODER
# ============================================================================


def _png_chunk(tag, data):
    chunk = tag + data
    return (struct.pack(">I", len(data)) + chunk +
            struct.pack(">I", zlib.crc32(chunk) & 0xFFFFFFFF))


def save_png(canvas, filename):
    """Encode canvas to a 24-bit RGB PNG (alpha flattened on white)."""
    sig = b"\x89PNG\r\n\x1a\n"
    w, h = canvas.w, canvas.h
    # IHDR: width, height, bitdepth=8, colortype=2 (RGB), compression=0,
    # filter=0, interlace=0
    ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
    # Flatten RGBA -> RGB with white bg, prepend filter byte 0 per row
    raw = bytearray()
    src = canvas.px
    for y in range(h):
        raw.append(0)  # filter type 0 = None
        row_start = y * w * 4
        for x in range(w):
            i = row_start + x * 4
            raw.append(src[i])
            raw.append(src[i + 1])
            raw.append(src[i + 2])
    idat = zlib.compress(bytes(raw), 9)
    with open(filename, "wb") as f:
        f.write(sig)
        f.write(_png_chunk(b"IHDR", ihdr))
        f.write(_png_chunk(b"IDAT", idat))
        f.write(_png_chunk(b"IEND", b""))


# ============================================================================
# COLOR HELPERS
# ============================================================================


def hex_color(s):
    s = s.lstrip("#")
    return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
