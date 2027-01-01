"""Draws contacts.ico, the icon of the main window (app/frmMain.frx) and the pictures of the installer: side*.bmp, corner*.bmp.

Needs Pillow. The results are in the repository; run this only to change them.
"""
import io
import pathlib
import struct
from PIL import Image, ImageDraw, ImageFilter

HERE = pathlib.Path(__file__).parent
TOP, BOTTOM = (31, 132, 140), (10, 52, 74)


def gradient(w, h, top, bottom):
    column = Image.new('RGB', (1, h))
    for y in range(h):
        t = y / max(1, h - 1)
        column.putpixel((0, y), tuple(round(a + (b - a) * t) for a, b in zip(top, bottom)))
    return column.resize((w, h)).convert('RGBA')


def icon(small):
    """An address book with a person on it; without the tabs' gaps when small."""
    n = 1024
    picture = Image.new('RGBA', (n, n))
    draw = ImageDraw.Draw(picture)
    for i, color in enumerate(((240, 178, 62), (226, 104, 82), (104, 176, 98))):
        draw.rounded_rectangle([760, 190 + i * 222, 968, 390 + i * 222], 48, fill=color)
    mask = Image.new('L', (n, n))
    ImageDraw.Draw(mask).rounded_rectangle([88, 48, 872, 976], 104, fill=255)
    picture.paste(gradient(n, n, (52, 168, 176), (18, 98, 122)), (0, 0), mask)
    spine = Image.new('L', (n, n))
    spine.paste(mask.crop((0, 0, 222 if small else 196, n)), (0, 0))
    picture.paste((12, 70, 90, 255), (0, 0), spine)
    draw.ellipse([414, 226, 654, 466], fill='white')
    body = Image.new('L', (n, n))
    ImageDraw.Draw(body).ellipse([324, 520, 744, 1000], fill=255)
    ImageDraw.Draw(body).rectangle([0, 770, n, n], fill=0)
    picture.paste((255, 255, 255, 255), (0, 0), body)
    return picture


LARGE, SMALL = icon(False), icon(True)


def side(scale):
    w, h = round(172 * scale), round(390 * scale)
    picture = gradient(w, h, TOP, BOTTOM)
    layer = Image.new('RGBA', picture.size)
    ImageDraw.Draw(layer).ellipse([v * scale for v in (4, 50, 168, 214)], fill=(190, 240, 240, 100))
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
        (SMALL if s <= 24 else LARGE).resize((s, s), Image.LANCZOS).save(
            data, 'ICO', sizes=[(s, s)], bitmap_format='png' if s == 256 else 'bmp')
        parts.append((data.getvalue()[6:18], data.getvalue()[22:]))
    at, head, body = 6 + 16 * len(parts), struct.pack('<HHH', 0, 1, len(parts)), b''
    for entry, image in parts:
        head += entry + struct.pack('<I', at + len(body))
        body += image
    return head + body


(HERE / 'contacts.ico').write_bytes(ico([16, 20, 24, 32, 40, 48, 64, 256]))


def plain(size):
    """One image with 24 bits and a mask: Windows reads no other in a form."""
    picture = (SMALL if size <= 24 else LARGE).resize((size, size), Image.LANCZOS)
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
