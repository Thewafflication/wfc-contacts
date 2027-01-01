"""Draws contacts.ico, contacts.png (the same, large), the icon of the main window (app/frmMain.frx) and the pictures of the installer: side*.bmp, corner*.bmp.

Needs Pillow. The results are in the repository; run this only to change them.
"""
import io
import pathlib
import struct
from PIL import Image, ImageDraw, ImageFilter

HERE = pathlib.Path(__file__).parent
BLUE, DARK = (62, 142, 240), (20, 82, 190)     # the tile
TOP, BOTTOM = (38, 104, 196), (10, 36, 92)      # the side of the setup windows


def gradient(w, h, top, bottom):
    column = Image.new('RGB', (1, h))
    for y in range(h):
        t = y / max(1, h - 1)
        column.putpixel((0, y), tuple(round(a + (b - a) * t) for a, b in zip(top, bottom)))
    return column.resize((w, h)).convert('RGBA')


def icon(size):
    """A blue tile with a white address card, as Calendar has a red one with a page.

    The three programs share the tile: a square with 1/16 margin (none when small),
    corners of 22 % and a gradient. The card is drawn on the dots of each size.
    """
    k = 16 if size <= 64 else 4
    n = size * k
    small = size <= 24
    edge = 0 if small else round(size / 16) * k
    mask = Image.new('L', (n, n))
    ImageDraw.Draw(mask).rounded_rectangle([edge, edge, n - edge - 1, n - edge - 1], round((n - 2 * edge) * .22), fill=255)
    picture = Image.new('RGBA', (n, n))
    picture.paste(gradient(n, n, BLUE, DARK), (0, 0), mask)
    draw = ImageDraw.Draw(picture)
    ink = gradient(n, n, BLUE, DARK)
    holes = Image.new('L', (n, n))
    hole = ImageDraw.Draw(holes)

    def at(*values):
        """From 1/32 of the tile to dots, on whole dots of the finished picture."""
        return [round(v * size / 32) * k for v in values]

    if small:
        # 16, 20, 24: no more than a card, a person and two lines.
        u = size / 16
        def dots(*values):
            return [round(v * u) * k for v in values]
        x0, y0, x1, y1 = dots(1, 3, 15, 13)
        draw.rounded_rectangle([x0, y0, x1 - 1, y1 - 1], round(1.4 * u * k), fill='white')
        hx0, hy0, hx1, hy1 = dots(4, 4, 8, 8)
        hole.ellipse([hx0, hy0, hx1 - 1, hy1 - 1], fill=255)
        bx0, by0, bx1, by1 = dots(3, 9, 9, 12)
        hole.rounded_rectangle([bx0, by0, bx1 - 1, by1 - 1], round(1.2 * u * k), fill=255, corners=(True, True, False, False))
        line = max(1, round(u)) * k
        for y, right in ((6, 14), (9, 13)):
            lx0, ly0, lx1 = *dots(10, y), dots(right)[0]
            hole.rectangle([lx0, ly0, lx1 - 1, ly0 + line - 1], fill=255)
    else:
        x0, y0, x1, y1 = at(6, 8, 26, 24)
        draw.rounded_rectangle([x0, y0, x1 - 1, y1 - 1], n * .055, fill='white')
        q = n / 32
        hole.ellipse([9.2 * q, 10.9 * q, 13.8 * q, 15.5 * q], fill=255)
        hole.rounded_rectangle([7.9 * q, 16.5 * q, 15.1 * q, 21.2 * q], 2.6 * q, fill=255, corners=(True, True, False, False))
        line = max(2, round(size * 1.6 / 32)) * k
        first, step = at(12, 3.6)
        for row, right in enumerate((24, 24, 22)):
            (lx0, lx1), ly0 = at(17, right), first + row * step
            hole.rounded_rectangle([lx0, ly0, lx1 - 1, ly0 + line - 1], line * .3, fill=255)
    picture.paste(ink, (0, 0), holes)
    return picture.resize((size, size), Image.LANCZOS if size > 64 else Image.BOX)


LARGE = icon(1024)


def side(scale):
    w, h = round(172 * scale), round(390 * scale)
    picture = gradient(w, h, TOP, BOTTOM)
    layer = Image.new('RGBA', picture.size)
    ImageDraw.Draw(layer).ellipse([v * scale for v in (4, 50, 168, 214)], fill=(190, 220, 255, 90))
    picture = Image.alpha_composite(picture, layer.filter(ImageFilter.GaussianBlur(26 * scale)))
    # Cards of an index, faint, below the icon.
    k = 4 * scale
    big = Image.new('RGBA', (w * 4, h * 4))
    draw = ImageDraw.Draw(big)
    for row in range(3):
        y, faint = 244 + row * 38, 30 - row * 6
        draw.rounded_rectangle([16 * k, y * k, 156 * k, (y + 30) * k], 6 * k, fill=(255, 255, 255, faint))
        draw.ellipse([22 * k, (y + 6) * k, 40 * k, (y + 24) * k], fill=(255, 255, 255, faint * 2))
        draw.rounded_rectangle([48 * k, (y + 12) * k, (130 - row * 9) * k, (y + 18) * k], 3 * k, fill=(255, 255, 255, faint * 2))
    picture = Image.alpha_composite(picture, big.resize((w, h), Image.LANCZOS))
    size = round(132 * scale)
    picture.alpha_composite(LARGE.resize((size, size), Image.LANCZOS), (round(20 * scale), round(66 * scale)))
    return picture.convert('RGB')


def corner(size):
    picture = Image.new('RGBA', (size, size), (255, 255, 255, 255))
    return Image.alpha_composite(picture, LARGE.resize((size, size), Image.LANCZOS)).convert('RGB')


def ico(sizes):
    """Bitmaps, which all readers know; only the one of 256 is a PNG."""
    parts = []
    for s in sizes:
        data = io.BytesIO()
        icon(s).save(
            data, 'ICO', sizes=[(s, s)], bitmap_format='png' if s == 256 else 'bmp')
        parts.append((data.getvalue()[6:18], data.getvalue()[22:]))
    at, head, body = 6 + 16 * len(parts), struct.pack('<HHH', 0, 1, len(parts)), b''
    for entry, image in parts:
        head += entry + struct.pack('<I', at + len(body))
        body += image
    return head + body


(HERE / 'contacts.ico').write_bytes(ico([16, 20, 24, 32, 40, 48, 64, 256]))

LARGE.resize((512, 512), Image.LANCZOS).save(HERE / 'contacts.png')


def plain(size):
    """One image with 24 bits and a mask: Windows reads no other in a form."""
    picture = icon(size)
    rows, mask = b'', b''
    for y in reversed(range(size)):
        dots = [picture.getpixel((x, y)) for x in range(size)]
        row = b''.join(bytes((b, g, r)) if a >= 128 else b'\0\0\0' for r, g, b, a in dots)
        rows += row + bytes(-len(row) % 4)
        bits = int(''.join('0' if dot[3] >= 128 else '1' for dot in dots).ljust((size + 31) // 32 * 32, '0'), 2)
        mask += bits.to_bytes((size + 31) // 32 * 4, 'big')
    head = struct.pack('<IiiHHIIiiII', 40, size, size * 2, 1, 24, 0, len(rows) + len(mask), 0, 0, 0, 0)
    return head + rows + mask


# The icon of the main window, as Visual Basic keeps it beside a form.
image = plain(32)
form = struct.pack('<HHHBBBBHHII', 0, 1, 1, 32, 32, 0, 0, 1, 24, len(image), 22) + image
(HERE / '../../app/frmMain.frx').write_bytes(
    struct.pack('<I4sI', len(form) + 8, b'lt\0\0', len(form)) + form)
for scale, name in ((1, ''), (1.5, '@150'), (2, '@200')):
    side(scale).save(HERE / f'side{name}.bmp')
    corner(round(40 * scale)).save(HERE / f'corner{name}.bmp')
