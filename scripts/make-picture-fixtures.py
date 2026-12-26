"""Writes test/fixtures/pictures/pictures.json: small GIF and TIFF files with the pixels Pillow reads from them.

Needs Pillow with libtiff. The pictures are drawn here, so nothing is copied from elsewhere.
Usage: python scripts/make-picture-fixtures.py
"""
import base64
import io
import json
import struct
import zlib
from pathlib import Path

from PIL import Image, ImageDraw

W, H = 43, 29


def drawing(mode):
    image = Image.new('RGBA', (W, H))
    for y in range(H):
        for x in range(W):
            image.putpixel((x, y), (x * 5 % 256, y * 8 % 256, (x * y) % 256, 255))
    draw = ImageDraw.Draw(image)
    draw.rectangle([4, 3, 20, 12], fill=(250, 20, 20, 255))
    draw.ellipse([18, 9, 40, 26], fill=(20, 60, 240, 255), outline=(0, 0, 0, 255))
    draw.line([0, 28, 42, 0], fill=(255, 255, 255, 255))
    if mode == 'RGBA':
        draw.rectangle([30, 0, 42, 8], fill=(10, 200, 30, 128))
        draw.rectangle([0, 20, 6, 28], fill=(0, 0, 0, 0))
        return image
    image = image.convert('RGB')
    return image.quantize(200) if mode == 'P' else image.convert(mode)


def saved(image, format, **options):
    out = io.BytesIO()
    image.save(out, format, **options)
    return out.getvalue()


def tiff(entries, chunks, order='<', tiled=False):
    """A TIFF of our own, for layouts that Pillow does not write."""
    head = (b'II*\0' if order == '<' else b'MM\0*') + b'\0' * 4
    data, offsets = head, []
    for chunk in chunks:
        offsets.append(len(data))
        data += chunk + b'\0' * (len(chunk) % 2)
    entries = {**entries, (324 if tiled else 273): (4, offsets), (325 if tiled else 279): (4, [len(c) for c in chunks])}
    extra_at = len(data) + 2 + 12 * len(entries) + 4
    table, extra = struct.pack(order + 'H', len(entries)), b''
    for tag, (kind, values) in sorted(entries.items()):
        packed = struct.pack(order + ('H' if kind == 3 else 'I') * len(values), *values)
        table += struct.pack(order + 'HHI', tag, kind, len(values))
        if len(packed) <= 4:
            table += packed.ljust(4, b'\0')
        else:
            table += struct.pack(order + 'I', extra_at + len(extra))
            extra += packed
    out = bytearray(data + table + b'\0' * 4 + extra)
    struct.pack_into(order + 'I', out, 4, len(data))
    return bytes(out)


def base(photometric, bits, compression=1, **more):
    return {256: (3, [W]), 257: (3, [H]), 258: (3, bits), 259: (3, [compression]), 262: (3, [photometric]), 277: (3, [len(bits)]), **{int(k[1:]): v for k, v in more.items()}}


files = {}
for name, options in {'none': {}, 'packbits': {'compression': 'packbits'}, 'lzw': {'compression': 'tiff_lzw'}, 'deflate': {'compression': 'tiff_adobe_deflate'}}.items():
    for mode in ('L', 'P', 'RGB', 'RGBA'):
        files[f'tiff-{mode.lower()}-{name}'] = saved(drawing(mode), 'TIFF', **options)
files['tiff-rgb-lzw-predictor'] = saved(drawing('RGB'), 'TIFF', compression='tiff_lzw', tiffinfo={317: 2})
files['tiff-cmyk-lzw'] = saved(drawing('CMYK'), 'TIFF', compression='tiff_lzw')
files['tiff-bilevel'] = saved(drawing('1'), 'TIFF')
for name in ('tiff_ccitt', 'group3', 'group4'):
    files[f'tiff-{name.replace("_", "-")}'] = saved(drawing('1'), 'TIFF', compression=name)
files['tiff-group3-2d'] = saved(drawing('1'), 'TIFF', compression='group3', tiffinfo={292: 1})
files['tiff-group4-strips'] = saved(drawing('1').resize((900, 200)), 'TIFF', compression='group4', tiffinfo={278: 16})
noise = drawing('L').resize((120, 80)).effect_spread(60)
files['tiff-lzw-long'] = saved(noise, 'TIFF', compression='tiff_lzw', tiffinfo={278: 80})
rgb = drawing('RGB').tobytes()
files['tiff-planar-big-endian'] = tiff(base(2, [8, 8, 8], _284=(3, [2]), _278=(3, [H])), [rgb[p::3] for p in range(3)], '>')
tiles = []
for top in range(0, H, 16):
    for left in range(0, W, 16):
        tiles.append(zlib.compress(drawing('RGB').crop((left, top, left + 16, top + 16)).tobytes()))
files['tiff-tiles'] = tiff(base(2, [8, 8, 8], 8, _322=(3, [16]), _323=(3, [16])), tiles, '<', True)
grey = drawing('L').tobytes()
files['tiff-grey16-big-endian'] = tiff(base(1, [16], _278=(3, [H])), [b''.join(bytes([v, 255 - v]) for v in grey)], '>')
nibbles = b''.join(bytes((grey[y * W + x] >> 4 << 4) | (grey[y * W + x + 1] >> 4 if x + 1 < W else 0) for x in range(0, W, 2)) for y in range(H))
files['tiff-grey4'] = tiff(base(0, [4], _278=(3, [H])), [nibbles])
files['gif'] = saved(drawing('P'), 'GIF', interlace=0)
files['gif-interlaced'] = saved(drawing('P'), 'GIF', interlace=1)
files['gif-long'] = saved(noise.convert('RGB').quantize(256), 'GIF')
files['gif-transparent'] = saved(drawing('RGBA'), 'GIF')
small = drawing('RGB').crop((4, 3, 24, 15)).quantize(8)
gif = bytearray(saved(small, 'GIF', interlace=0))
# A frame that covers only part of the screen.
frame = gif.index(b'\x2c' + struct.pack('<HHHH', 0, 0, 20, 12))
struct.pack_into('<HH', gif, 6, 30, 24)
struct.pack_into('<HH', gif, frame + 1, 5, 7)
files['gif-offset'] = bytes(gif)
files['gif-animated'] = saved(drawing('P'), 'GIF', save_all=True, append_images=[drawing('P').rotate(90)], duration=200)

out = {}
for name, data in files.items():
    with Image.open(io.BytesIO(data)) as image:
        if name == 'tiff-grey16-big-endian':
            pixels = drawing('L').convert('RGBA')
        elif name == 'gif-offset':
            # Office fills the rest with the background colour, which is the first one here.
            pixels = Image.new('RGBA', (30, 24), (*small.getpalette()[:3], 255))
            pixels.paste(small.convert('RGBA'), (5, 7))
        else:
            pixels = image.convert('RGBA')
    out[name] = {'width': pixels.width, 'height': pixels.height, 'file': base64.b64encode(data).decode(), 'rgba': base64.b64encode(zlib.compress(pixels.tobytes(), 9)).decode()}
target = Path(__file__).parent.parent / 'test' / 'fixtures' / 'pictures' / 'pictures.json'
target.write_text(json.dumps(out, indent='\t') + '\n', encoding='utf8', newline='\n')
print(f'{len(out)} pictures, {target.stat().st_size} bytes')
