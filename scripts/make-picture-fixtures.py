"""Writes test/fixtures/pictures/pictures.json: small GIF and TIFF files with the pixels Pillow reads from them.

Needs Pillow with libtiff, and numpy. The pictures are drawn here, so nothing is copied from elsewhere.
Usage: python scripts/make-picture-fixtures.py
"""
import base64
import io
import json
import struct
import zlib
from pathlib import Path

import numpy as np
from PIL import Image, ImageCms, ImageDraw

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
        packed = struct.pack(order + {3: 'H', 7: 'B'}.get(kind, 'I') * len(values), *values)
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

# Kinds that Pillow does not read, with the pixels worked out here.
known = {}
colour, light = np.asarray(drawing('RGB')), np.asarray(drawing('L'))


def pixels_of(values):
    values = np.asarray(values)
    return Image.fromarray(np.stack([values] * 3, 2) if values.ndim == 2 else values).convert('RGBA')


def srgb(values):
    values = np.clip(values.astype('f8'), 0, 1)
    return np.round(np.where(values <= 0.0031308, values * 12.92, 1.055 * values ** (1 / 2.4) - 0.055) * 255).astype('u1')


def kind(name, entries, chunks, expected, order='<', tiled=False):
    files[name] = tiff({278: (3, [H]), **entries}, chunks, order, tiled)
    known[name] = expected if isinstance(expected, Image.Image) else pixels_of(expected)


def colour_map(image):
    values = image.getpalette()[:768]
    values += [0] * (768 - len(values))
    return [values[i * 3 + c] * 257 for c in range(3) for i in range(256)]


def float_rows(values):
    """Predictor 3: the bytes of a row in planes, highest first, each less the one before it."""
    rows = []
    for row in values.astype('>f4'):
        step = row.shape[-1] if row.ndim > 1 else 1
        data = np.frombuffer(row.tobytes(), 'u1').reshape(-1, 4).T.reshape(-1)
        rows.append(np.concatenate([data[:step], data[step:] - data[:-step]]).tobytes())
    return zlib.compress(b''.join(rows))


def packed(values, depths):
    rows = []
    for row in values.reshape(H, -1):
        bits = ''.join(format(int(value) * (2 ** depths[i % len(depths)] - 1) // 255, f'0{depths[i % len(depths)]}b') for i, value in enumerate(row))
        rows.append(int(bits.ljust(-len(bits) // 8 * -8, '0'), 2).to_bytes(-len(bits) // 8 * -1, 'big'))
    return b''.join(rows)


FLOAT = {339: (3, [3])}
share, grey_share = colour / 255, light / 255
kind('tiff-kind-float32-rgb', {**base(2, [32] * 3), **FLOAT}, [share.astype('<f4').tobytes()], srgb(share))
kind('tiff-kind-float32-grey-big-endian', {**base(1, [32]), **FLOAT}, [(grey_share * 3 - 1).astype('>f4').tobytes()], srgb((grey_share * 3 - 1).astype('f4')), '>')
kind('tiff-kind-float32-white-is-zero', {**base(0, [32]), **FLOAT}, [grey_share.astype('<f4').tobytes()], srgb(1 - grey_share.astype('f4').astype('f8')))
kind('tiff-kind-float32-predictor', {**base(2, [32] * 3, 8), **FLOAT, 317: (3, [3])}, [float_rows(share)], srgb(share))
kind('tiff-kind-float16-rgb-planar', {**base(2, [16] * 3), **FLOAT, 284: (3, [2])}, [share[..., p].astype('<f2').tobytes() for p in range(3)], srgb(share.astype('f2')))
kind('tiff-kind-float64-grey', {**base(1, [64]), **FLOAT}, [grey_share.astype('<f8').tobytes()], srgb(grey_share))
clear = np.concatenate([share, np.full((H, W, 1), 0.5)], 2)
kind('tiff-kind-float32-alpha', {**base(2, [32] * 4), **FLOAT, 338: (3, [2])}, [clear.astype('<f4').tobytes()], Image.fromarray(np.concatenate([srgb(share), np.full((H, W, 1), 128, 'u1')], 2)))
kind('tiff-kind-grey32', base(1, [32]), [(light.astype('<u4') * 0x01010101).tobytes()], light)
differences = light.astype('u4') * 0x01010101
kind('tiff-kind-grey32-predictor', {**base(1, [32], 8), 317: (3, [2])}, [zlib.compress(np.concatenate([differences[:, :1], differences[:, 1:] - differences[:, :-1]], 1).astype('<u4').tobytes())], light)
kind('tiff-kind-grey16-signed', {**base(1, [16]), 339: (3, [2])}, [(light.astype('<u2') * 257).tobytes()], light)
kind('tiff-kind-grey12', base(1, [12]), [packed(light, [12])], light)
kind('tiff-kind-rgb444', base(2, [4] * 3), [packed(colour, [4])], (colour.astype('i4') * 15 // 255 * 17).astype('u1'))
high = np.array([31, 63, 31])
kind('tiff-kind-rgb565', base(2, [5, 6, 5]), [packed(colour, [5, 6, 5])], np.floor((colour.astype('i4') * high // 255) * 255 / high + 0.5).astype('u1'))
kind('tiff-kind-palette-extra', {**base(3, [8, 8]), 338: (3, [2]), 320: (3, colour_map(drawing('P')))}, [np.stack([np.asarray(drawing('P')), np.full((H, W), 128, 'u1')], 2).tobytes()], drawing('P').convert('RGBA'))
profile, lab_profile = ImageCms.createProfile('sRGB'), ImageCms.createProfile('LAB')
lab = ImageCms.applyTransform(drawing('RGB'), ImageCms.buildTransform(profile, lab_profile, 'RGB', 'LAB', renderingIntent=1))
codes = np.asarray(lab)
signed = codes.astype('i1').astype('f8')
fy = (codes[..., 0].astype('f8') * 100 / 255 + 16) / 116
f = np.stack([fy + signed[..., 1] / 500, fy, fy - signed[..., 2] / 200], 2)
xyz = np.where(f > 6 / 29, f ** 3, (f - 4 / 29) * 108 / 841) * [0.9642, 1, 0.8249]
# These are exactly the values that PowerPoint 16 stores for this picture.
back = Image.fromarray(srgb(xyz @ np.array([[3.1338561, -1.6168667, -0.4906146], [-0.9787684, 1.9161415, 0.033454], [0.0719453, -0.2289914, 1.4052427]]).T))
kind('tiff-kind-lab8', base(8, [8] * 3), [codes.tobytes()], back.convert('RGBA'))
kind('tiff-kind-lab16', base(8, [16] * 3), [(codes.astype('<u2') * 256).tobytes()], back.convert('RGBA'))
kind('tiff-kind-icclab8', base(9, [8] * 3), [(codes ^ np.array([0, 128, 128], 'u1')).tobytes()], back.convert('RGBA'))
ycc = np.asarray(drawing('YCbCr'))
kind('tiff-kind-ycbcr', {**base(6, [8] * 3), 530: (3, [1, 1])}, [ycc.tobytes()], drawing('YCbCr').convert('RGBA'))


def units(across, down):
    data, seen = b'', np.zeros((H, W, 3), 'u1')
    whole = np.pad(ycc, ((0, -H % down), (0, -W % across), (0, 0)), 'edge')
    for y in range(0, H, down):
        for x in range(0, W, across):
            unit = whole[y:y + down, x:x + across]
            data += unit[..., 0].tobytes() + unit[0, 0, 1:].tobytes()
            seen[y:y + down, x:x + across, 1:] = unit[0, 0, 1:]
    seen[..., 0] = ycc[..., 0]
    return data, Image.fromarray(seen, 'YCbCr').convert('RGBA')


data, seen = units(2, 2)
kind('tiff-kind-ycbcr-420', base(6, [8] * 3), [data], seen)
data, seen = units(4, 1)
kind('tiff-kind-ycbcr-411-deflate', {**base(6, [8] * 3, 8), 530: (3, [4, 1])}, [zlib.compress(data)], seen)


def jpeg(image, **options):
    out = io.BytesIO()
    image.save(out, 'JPEG', quality=95, **options)
    return out.getvalue()


def segments(data):
    """The markers of a JPEG file with their contents, then the coded data."""
    at, found = 2, []
    while data[at + 1] != 0xda:
        size = struct.unpack('>H', data[at + 2:at + 4])[0]
        found.append((data[at + 1], data[at + 4:at + 2 + size]))
        at += 2 + size
    return found, data[at:]


def strips_of(mode, rows=8, **options):
    parts = [jpeg(drawing(mode).crop((0, y, W, min(H, y + rows))), **options) for y in range(0, H, rows)]
    pixels = Image.new('RGBA', (W, H))
    for i, part in enumerate(parts):
        pixels.paste(Image.open(io.BytesIO(part)).convert('RGBA'), (0, i * rows))
    return parts, pixels


parts, seen = strips_of('RGB', subsampling=0)
kind('tiff-kind-jpeg-strips', {**base(6, [8] * 3, 7), 530: (3, [1, 1]), 278: (3, [8])}, parts, seen)
marked = lambda code, body: bytes([0xff, code]) + struct.pack('>H', len(body) + 2) + body
found = [segments(part) for part in parts]
tables = b'\xff\xd8' + b''.join(marked(code, body) for code, body in found[0][0] if code in (0xdb, 0xc4)) + b'\xff\xd9'
bare = [b'\xff\xd8' + b''.join(marked(code, body) for code, body in head if code == 0xc0) + rest for head, rest in found]
kind('tiff-kind-jpeg-strips-tables', {**base(6, [8] * 3, 7), 530: (3, [1, 1]), 278: (3, [8]), 347: (7, list(tables))}, bare, seen)
parts, seen = strips_of('L')
kind('tiff-kind-jpeg-strips-grey', {**base(1, [8], 7), 278: (3, [8])}, parts, seen)
tiles, seen = [], Image.new('RGBA', (W, H))
for top in range(0, H, 16):
    for left in range(0, W, 16):
        tiles.append(jpeg(drawing('RGB').crop((left, top, left + 16, top + 16)), subsampling=0))
        seen.paste(Image.open(io.BytesIO(tiles[-1])).convert('RGBA'), (left, top))
kind('tiff-kind-jpeg-tiles', {**base(6, [8] * 3, 7), 530: (3, [1, 1]), 322: (3, [16]), 323: (3, [16])}, tiles, seen, '<', True)
files['tiff-kind-jpeg-cmyk'] = saved(drawing('CMYK'), 'TIFF', compression='jpeg', quality=95, tiffinfo={278: 8})
# JPEG compression as TIFF 6.0 had it first: tables of their own around a bare scan.
whole = jpeg(drawing('RGB'), subsampling=0)
head, scan = segments(whole)
quant, codes_of = {}, {}
for code, body in head:
    at = 0
    while code == 0xdb and at < len(body):
        quant[body[at]] = body[at + 1:at + 65]
        at += 65
    while code == 0xc4 and at < len(body):
        size = 17 + sum(body[at + 1:at + 17])
        codes_of[body[at]] = body[at + 1:at + size]
        at += size
blob, places = scan[14:-2], {}
for key, table in [*((('q', k), v) for k, v in quant.items()), *codes_of.items()]:
    blob += b'\0' * (len(blob) % 2)
    places[key] = 8 + len(blob)
    blob += table
pointers = {519: (4, [places['q', 0], places['q', 1], places['q', 1]]), 520: (4, [places[0], places[1], places[1]]), 521: (4, [places[0x10], places[0x11], places[0x11]])}
kind('tiff-kind-old-jpeg', {**base(6, [8] * 3, 6), 530: (3, [1, 1]), 512: (3, [1]), **pointers}, [blob], Image.open(io.BytesIO(whole)).convert('RGBA'))


def early_lzw(data):
    """LZW from before TIFF 6.0: the lowest bit first, and codes that grow in time."""
    table, size, held, count, out, word = {bytes([i]): i for i in range(256)}, 9, 0, 0, bytearray(), b''
    codes, following = [256], 258
    for value in data:
        if word + bytes([value]) in table:
            word += bytes([value])
            continue
        codes.append(table[word])
        table[word + bytes([value])] = following
        following += 1
        word = bytes([value])
    codes += [table[word], 257]
    for n, code in enumerate(codes):
        held |= code << count
        count += size
        while count >= 8:
            out.append(held & 255)
            held, count = held >> 8, count - 8
        # The reader knows one entry less than the writer.
        if 258 + n - 1 >= 1 << size and size < 12:
            size += 1
    return bytes(out + bytes([held & 255]))


kind('tiff-kind-early-lzw', base(1, [8], 5), [early_lzw(light.tobytes())], light)

out = {}
for name, data in files.items():
    if name in known:
        pixels = known[name]
        out[name] = {'width': W, 'height': H, 'file': base64.b64encode(data).decode(), 'rgba': base64.b64encode(zlib.compress(pixels.tobytes(), 9)).decode()}
        continue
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
