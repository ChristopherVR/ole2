/**
 * Plays the drawings of enhanced and of Windows metafiles (EMF and WMF) into
 * another picture, for the fills of charts and the pictures on worksheets.
 * Record layouts are those of [MS-EMF] 2.3 and [MS-WMF] 2.3.
 *
 * EMF+ records are read by `emf-plus`, raster operations carried out by
 * `metafile-ground`.
 *
 * @module chart-picture/metafile
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';
import { averageColor, type Pixels } from './bitmap.js';
import { joined, type EmfCanvas, type Point } from './emf-canvas.js';
import { PlusPlayer } from './emf-plus.js';
import { Budget, type Cost } from './metafile-budget.js';
import { clipOf, type ClipMode } from './metafile-clip.js';
import { bitmapAt, seeThrough } from './metafile-dib.js';
import { COPY, Ground, type Laid } from './metafile-ground.js';
import { curve, DASHES, HATCHES, IDENTITY, PLAIN_FONT, Player, times, type Font, type Matrix, type Pen, type State, type Step, type Tool } from './metafile-player.js';
import type { Fill, Frame, Pattern } from './paint.js';

/** A metafile that can be drawn anywhere at any size. */
export interface Drawing {
	/** Natural size in points, at 96 pixels to the inch as Excel counts. */
	width: number;
	height: number;
	/** Colour of the largest area. */
	rgb: string;
	draw(canvas: EmfCanvas, frame: Frame): void;
	/** What drawing it once takes. */
	readonly cost: Readonly<Cost>;
}

const MAX_RECORDS = 100_000;
const MAX_FILE = 1 << 25;

const colorAt = (data: Uint8Array, at: number): string => [0, 1, 2].map((i) => (data[at + i] ?? 0).toString(16).padStart(2, '0')).join('').toUpperCase();
/** `BS_NULL` and `BS_HATCHED` need no pixels. */
function brushOf(style: number, rgb: string, hatch: number, state: State): Fill | undefined {
	if (style === 1) return undefined;
	const rows = style === 2 ? HATCHES[hatch] : undefined;
	return rows ? ({ rows, rgb, back: state.opaque ? state.back : 'FFFFFF' } satisfies Pattern) : rgb;
}
const penOf = (style: number, width: number, rgb: string): Pen => {
	const dash = DASHES[style & 0xf];
	return { rgb, width, ...((style & 0xf) === 5 ? { none: true as const } : {}), ...(dash && width <= 1 ? { dash: dash.map((length) => length * 3) } : dash ? { dash } : {}) };
};
const textureOf = (image: Bitmap | undefined): Fill => (image ? { image, tile: true, rgb: averageColor(image) } : 'C0C0C0');
/** The operation of a raster operation code, as a table. */
const tableOf = (code: number): number => (code >>> 16) & 0xff;
const CLIP_MODES: Readonly<Record<number, ClipMode>> = { 1: 'and', 2: 'or', 3: 'xor', 4: 'exclude', 5: 'replace' };
/** Colours can also name a place in the palette. */
const colorIn = ({ palette }: State, data: Uint8Array, at: number): string => (data[at + 3] === 1 ? (palette[data[at]! + data[at + 1]! * 256] ?? '000000') : colorAt(data, at));

const STOCK: readonly (Tool | undefined)[] = [
	{ brush: 'FFFFFF' }, { brush: 'C0C0C0' }, { brush: '808080' }, { brush: '404040' }, { brush: '000000' }, { brush: undefined },
	{ pen: { rgb: 'FFFFFF', width: 0 } }, { pen: { rgb: '000000', width: 0 } }, { pen: { rgb: '000000', width: 0, none: true } }, undefined,
	...Array.from({ length: 5 }, (): Tool => ({ font: PLAIN_FONT })), undefined, ...Array.from({ length: 2 }, (): Tool => ({ font: PLAIN_FONT })),
];

function finish(player: Player, whole: Frame, size: { width: number; height: number }): Drawing | undefined {
	const { steps, rgb, budget, cost } = player;
	if (!steps.length || !(whole.w > 0) || !(whole.h > 0)) return undefined;
	const laid = new Map<string, ReturnType<typeof operationsOf>>();
	return {
		...size,
		rgb,
		cost,
		draw(canvas, frame) {
			const [kx, ky] = [frame.w / whole.w, frame.h / whole.h];
			const to = ([x, y]: Point): Point => [(x - whole.x) * kx, (y - whole.y) * ky];
			const from = ([x, y]: Point): Point => [x / kx + whole.x, y / ky + whole.y];
			const scale = Math.sqrt(Math.abs(kx * ky));
			const key = `${frame.w} ${frame.h}`;
			// Tiles have the same size, so that this is done once for all of them.
			let results = laid.get(key);
			if (!results) {
				if (!budget.depth) {
					laid.clear();
					budget.renew();
				}
				laid.set(key, (results = operationsOf(steps, player, frame, to, scale, from)));
			}
			canvas.clipped(frame.x, frame.y, frame.w, frame.h, () =>
				canvas.moved(frame.x, frame.y, () => {
					for (let at = 0; at < steps.length; ) {
						const result = results.get(at);
						if (result && (result === 'nothing' || canvas.laid(result, result.frame))) {
							at++;
							continue;
						}
						const { clip } = steps[at]!;
						let end = at + 1;
						while (end < steps.length && steps[end]!.clip === clip && !results.has(end)) end++;
						const drawAll = (): void => {
							for (let i = at; i < end; i++) steps[i]!.draw(canvas, to, scale, from);
						};
						for (const choice of clip ?? [[]]) {
							const inside = (level: number): void => {
								const outline = choice[level];
								if (outline) canvas.within(outline.points.map(to), () => inside(level + 1), outline.winding);
								else drawAll();
							};
							inside(0);
						}
						at = end;
					}
				}),
			);
		},
	};
}
/** What the operations of a drawing change that depend on the ground, by the number of their step. */
function operationsOf(steps: readonly Step[], { exact, budget: { work } }: Player, { w, h }: Frame, to: (point: Point) => Point, scale: number, from: (point: Point) => Point): Map<number, Laid | 'nothing'> {
	const out = new Map<number, Laid | 'nothing'>();
	const last = steps.reduce((found, { operate }, at) => (operate ? at : found), -1);
	if (last < 0 || work.left <= 0) return out;
	const ground = new Ground(w, h, work);
	/** The last operation whose result is not laid over the drawing yet. */
	let open: number | undefined;
	const close = (): void => {
		const result = open === undefined ? undefined : ground.changed(exact);
		if (result && !ground.lost) out.set(open!, result);
		open = undefined;
	};
	for (let at = 0; at <= last && !ground.lost; at++) {
		const { clip, draw, operate } = steps[at]!;
		ground.within(clip, to);
		if (operate) {
			ground.operate(operate(to, scale, from));
			if (ground.lost) break;
			out.set(at, 'nothing');
			open = at;
		} else {
			draw(ground, to, scale, from);
			if (ground.lettered) close();
		}
	}
	close();
	return out;
}

/** Each way to play a file may take all of a budget, but those of a file in a file share one. */
function playEmf(data: Uint8Array, budget?: Budget): Drawing | undefined {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const box = [24, 28, 32, 36].map((at) => view.getInt32(at, true)) as [number, number, number, number];
	const [pixelsX, pixelsY, wide, high] = [72, 76, 80, 84].map((at) => view.getInt32(at, true)) as [number, number, number, number];
	const [kx, ky] = wide > 0 && high > 0 ? [pixelsX / wide / 100, pixelsY / high / 100] : [96 / 2540, 96 / 2540];
	const whole: Frame = { x: box[0] * kx, y: box[1] * ky, w: (box[2] - box[0]) * kx, h: (box[3] - box[1]) * ky };
	if (!(whole.w > 0) || !(whole.h > 0)) return undefined;
	const size = { width: whole.w * 0.75, height: whole.h * 0.75 };
	// Files for both kinds of readers show less to those that do not know EMF+.
	const plus = finish(playPlus(data, whole, budget), whole, size);
	return plus ?? finish(asNeeded((exact) => playRecords(data, new Player(exact, budget))), whole, size);
}
/** Play a file again when something in it changes how the rest is read. */
function asNeeded(play: (exact: boolean) => Player): Player {
	const first = play(false);
	return first.unusual ? play(true) : first;
}
function playPlus(data: Uint8Array, whole: Frame, budget?: Budget): Player {
	const plus = new PlusPlayer(whole, new Player(true, budget), readInner);
	return playRecords(data, plus.player, plus);
}
function playRecords(data: Uint8Array, p: Player, plus?: PlusPlayer): Player {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	for (let at = 0, count = 0; at + 8 <= data.length && count < MAX_RECORDS; count++) {
		p.budget.spend('records', 1);
		const type = view.getUint32(at, true);
		const size = view.getUint32(at + 4, true);
		if (size < 8 || size % 4 || at + size > data.length) break;
		if (type === 14) break;
		const record = data.subarray(at, at + size);
		if (type === 70 && plus) {
			if (!plus.comment(record)) return new Player();
		} else if (!plus || plus.plain) emfRecord(p, type, record);
		at += size;
	}
	return p;
}
/** A bitmap whose colours are those of the palette with 1 as `use`. */
function bitmapOf(p: Player, data: Uint8Array, at: number, bits: number, use: number): Bitmap | undefined {
	const image = bitmapAt(data, at, bits, use === 1 ? p.state.palette : undefined);
	if (image) p.budget.spend('pixels', Math.ceil(image.pixels.length / 3));
	return image;
}
function emfRecord(p: Player, type: number, data: Uint8Array): void {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const has = (bytes: number): boolean => data.length >= bytes;
	const int = (at: number): number => (has(at + 4) ? view.getInt32(at, true) : 0);
	const uint = (at: number): number => int(at) >>> 0;
	const float = (at: number): number => {
		const value = has(at + 4) ? view.getFloat32(at, true) : 0;
		return Number.isFinite(value) ? value : 0;
	};
	const pair = (at: number): Point => [int(at), int(at + 4)];
	const four = (at: number): number[] => [int(at), int(at + 4), int(at + 8), int(at + 12)];
	/** Points of 32 or 16 bits. */
	const points = (at: number, count: number, small: boolean): Point[] => {
		const step = small ? 4 : 8;
		const known = Math.max(0, Math.min(count, Math.floor((data.length - at) / step)));
		return Array.from({ length: known }, (_, i): Point => (small ? [view.getInt16(at + i * 4, true), view.getInt16(at + i * 4 + 2, true)] : pair(at + i * 8)));
	};
	const { state } = p;
	/** The boxes of a region whose header starts at a place. */
	const boxesAt = (at: number): number[][] => Array.from({ length: Math.max(0, Math.min(uint(at + 8), Math.floor((data.length - at - 32) / 16))) }, (_, i) => four(at + 32 + i * 16));
	/** A bitmap in the record, whose pixels count. */
	const picture = (header: number, bits: number, use: number): ReturnType<typeof bitmapAt> => bitmapOf(p, data, header, bits, use);
	/** What the records for see-through pictures and for masks change of one. */
	const changed = (image: NonNullable<ReturnType<typeof bitmapAt>>): { pixels: Pixels; opacity: number } | undefined => {
		if (type === 114) {
			const pixels = (data[43]! & 1 ? seeThrough(image) : undefined) ?? p.pixels(image);
			return pixels && { pixels, opacity: data[42]! / 255 };
		}
		const pixels = p.pixels(image);
		if (!pixels) return undefined;
		if (type === 116) {
			const hole = [data[40]!, data[41]!, data[42]!];
			for (let at = 0; at < pixels.rgba.length; at += 4) if (hole.every((part, i) => part === pixels.rgba[at + i])) pixels.rgba[at + 3] = 0;
			return { pixels, opacity: 1 };
		}
		// A mask chooses between two operations; known here is a copy where it is set and nothing elsewhere.
		const header = uint(116);
		const mask = uint(40) >>> 24 === 0xaa && tableOf(uint(40)) === COPY && header && has(header + 12) ? picture(header, uint(124), 0) : undefined;
		const dots = mask && p.pixels(mask);
		if (!dots) return undefined;
		const [mx, my] = [int(100) - int(44), int(104) - int(48)];
		for (let y = 0; y < pixels.height; y++)
			for (let x = 0; x < pixels.width; x++) {
				const [cx, cy] = [x + mx, y + my];
				if (cx < 0 || cy < 0 || cx >= dots.width || cy >= dots.height || dots.rgba[(cy * dots.width + cx) * 4]! < 128) pixels.rgba[(y * pixels.width + x) * 4 + 3] = 0;
			}
		return { pixels, opacity: 1 };
	};
	const small = type >= 85 && type <= 91;
	const kind = small ? (type === 90 ? 7 : type === 91 ? 8 : type - 83) : type;
	switch (kind) {
		case 2:
		case 3:
		case 4: {
			const list = points(28, uint(24), small);
			if (list.length < 2) return;
			return kind === 3 ? p.shape([list]) : p.shape([kind === 2 ? p.bezier(list) : list], { fill: false, closed: false });
		}
		case 5:
			return p.lineTo(p.bezier([state.at, ...points(28, uint(24), small)]).slice(1));
		case 6:
			return p.lineTo(points(28, uint(24), small));
		case 7:
		case 8: {
			const parts = Math.min(uint(24), Math.floor(data.length / 4));
			let at = 32 + parts * 4;
			const list = Array.from({ length: parts }, (_, i) => {
				const part = points(at, uint(32 + i * 4), small);
				at += part.length * (small ? 4 : 8);
				return part;
			});
			return kind === 8 ? p.shape(list) : p.shape(list, { fill: false, closed: false });
		}
		case 9: state.window = pair(8); return;
		case 10: state.windowAt = pair(8); return;
		case 11: state.view = pair(8); return;
		case 12: state.viewAt = pair(8); return;
		case 17: state.mode = uint(8); return;
		case 18: state.opaque = uint(8) === 2; return;
		case 22: state.align = uint(8); return;
		case 19: state.winding = uint(8) === 2; return;
		case 20: state.operation = Math.max(1, Math.min(16, uint(8))); return;
		case 24: state.color = colorIn(state, data, 8); return;
		case 25: state.back = colorIn(state, data, 8); return;
		case 26: return p.moveClip(int(8), int(12));
		case 29: return p.clipBox(four(8), 'exclude');
		case 27: state.at = pair(8); return;
		case 30: return p.clipBox(four(8));
		case 31: state.view = [(state.view[0] * int(8)) / (int(12) || 1), (state.view[1] * int(16)) / (int(20) || 1)]; return;
		case 32: state.window = [(state.window[0] * int(8)) / (int(12) || 1), (state.window[1] * int(16)) / (int(20) || 1)]; return;
		case 33: return p.save();
		case 34: return p.restore(int(8));
		case 35:
		case 36: {
			const matrix = [0, 1, 2, 3, 4, 5].map((i) => float(8 + i * 4)) as unknown as Matrix;
			const mode = kind === 35 ? 4 : uint(32);
			state.world = mode === 1 ? IDENTITY : mode === 2 ? times(matrix, state.world) : mode === 3 ? times(state.world, matrix) : matrix;
			return;
		}
		case 37: {
			const index = uint(8);
			return p.select(index & 0x80000000 ? STOCK[index & 0xff] : p.tools[index]);
		}
		case 40: delete p.tools[uint(8)]; return;
		case 38: keep(p, uint(8), { pen: penOf(uint(12), int(16), colorIn(state, data, 24)) }); return;
		case 95: keep(p, uint(8), { pen: penOf(uint(28), uint(28) & 0x10000 ? uint(32) : 0, colorIn(state, data, 40)) }); return;
		case 39: keep(p, uint(8), { brush: brushOf(uint(12), colorIn(state, data, 16), uint(20), state) }); return;
		case 93:
		case 94: {
			const [header, bits] = [uint(16), uint(24)];
			keep(p, uint(8), { brush: textureOf(has(header + 40) ? picture(header, bits, uint(12)) : undefined) });
			return;
		}
		case 82: keep(p, uint(8), { font: fontAt(data, 12, true) }); return;
		case 48: return p.select(p.tools[uint(8)]);
		case 49: keep(p, uint(8), { palette: Array.from({ length: Math.min(view.getUint16(14, true), (data.length - 16) >> 2) }, (_, i) => colorAt(data, 16 + i * 4)) }); return;
		case 50: {
			const [index, start, count] = [uint(8), uint(12), Math.min(uint(16), (data.length - 20) >> 2)];
			const old = p.tools[index];
			if (!old || !('palette' in old)) return;
			p.count(old.palette.length >> 4);
			const palette = [...old.palette];
			for (let i = 0; i < count && start + i < 1024; i++) palette[start + i] = colorAt(data, 20 + i * 4);
			if (state.palette === old.palette) state.palette = palette;
			p.tools[index] = { palette };
			return;
		}
		case 41: {
			const [center, radius, from, sweep] = [pair(8), uint(16), float(20), float(24)];
			return p.lineTo(curve(center[0], center[1], radius, radius, (-from * Math.PI) / 180, (-Math.max(-3600, Math.min(3600, sweep)) * Math.PI) / 180));
		}
		case 42: return p.ellipse(four(8));
		case 43: return p.box(four(8));
		case 44: return p.roundBox(four(8), int(24), int(28));
		case 45: return p.arc(four(8), pair(24), pair(32), 'arc');
		case 46: return p.arc(four(8), pair(24), pair(32), 'chord');
		case 47: return p.arc(four(8), pair(24), pair(32), 'pie');
		case 55: return p.arc(four(8), pair(24), pair(32), 'to');
		case 54: return p.lineTo([pair(8)]);
		case 57: state.clockwise = uint(8) === 2; return;
		case 59: return p.begin();
		case 60: return p.end();
		case 61: return p.close();
		case 62: return p.paintPath(true, false);
		case 63: return p.paintPath(true, true);
		case 64: return p.paintPath(false, true);
		case 67: return p.clipPath(CLIP_MODES[uint(8)] ?? 'and');
		case 71: {
			const tool = p.tools[uint(28)];
			const own = uint(28) & 0x80000000 ? STOCK[uint(28) & 0xff] : tool;
			// GDI+ fills these with the brush that is selected.
			return p.region(boxesAt(32), !p.exact ? (own === tool ? state.brush : undefined) : own && 'brush' in own ? own.brush : undefined);
		}
		case 72: {
			const tool = uint(28) & 0x80000000 ? STOCK[uint(28) & 0xff] : p.tools[uint(28)];
			return p.region(framed(p, boxesAt(40), int(32), int(36)), tool && 'brush' in tool ? tool.brush : undefined);
		}
		case 73: return p.region(boxesAt(28), '000000', INVERT);
		case 74: return p.region(boxesAt(28), state.brush);
		case 75: {
			const mode = CLIP_MODES[uint(12)] ?? 'and';
			return uint(8) < 32 ? p.clip(undefined, mode) : p.clipRegion(boxesAt(16), mode);
		}
		case 76:
		case 77:
		case 78:
		case 114:
		case 116: {
			const place = four(24) as [number, number, number, number];
			const header = uint(84);
			const table = kind > 78 ? COPY : tableOf(uint(40));
			// Without a source these fill an area with the brush.
			if (kind <= 78 && (!header || !uint(88))) return p.area([place[0], place[1], place[0] + place[2], place[1] + place[3]], state.brush ?? 'FFFFFF', table);
			const image = has(header + 12) ? picture(header, uint(92), uint(80)) : undefined;
			if (!image) return;
			const [sw, sh] = kind === 76 || kind === 78 ? [place[2], place[3]] : [int(100), int(104)];
			const part = [int(44), int(48), sw, sh] as const;
			const special = kind > 78 || kind === 78 ? changed(image) : undefined;
			if (!special) return p.image(image, part, ...place, table);
			const [a, b, , d] = p.placed([place[0], place[1], place[0] + place[2], place[1] + place[3]]) as [Point, Point, Point, Point];
			return p.quad(special.pixels, part, [a, b, d], special.opacity);
		}
		case 79: {
			const header = uint(96);
			const image = has(header + 12) ? picture(header, uint(104), uint(92)) : undefined;
			const pixels = image && p.pixels(image);
			if (!pixels) return;
			const corners = [pair(24), pair(32), pair(40)].map(([x, y]) => p.placed([x, y, x, y])[0]!) as [Point, Point, Point];
			return p.quad(pixels, [int(48), int(52), int(56), int(60)], corners);
		}
		case 80:
		case 81: {
			const header = uint(48);
			if ((!header || !uint(52)) && kind === 81) return p.area([int(24), int(28), int(24) + int(72), int(28) + int(76)], state.brush ?? 'FFFFFF', tableOf(uint(68)));
			// GDI+ leaves out pictures with run lengths of four bits.
			const image = has(header + 20) && (p.exact || uint(header + 16) !== 2) ? picture(header, uint(56), uint(64)) : undefined;
			if (!image) return;
			const [x, y, sx, sy, sw, sh] = [24, 28, 32, 36, 40, 44].map(int) as [number, number, number, number, number, number];
			const [w, h] = kind === 81 ? [int(72), int(76)] : [sw, sh];
			// Rows of the source count from the bottom.
			return p.image(image, [sx, image.height - sy - sh, sw, sh], x, y, w, h, kind === 81 ? tableOf(uint(68)) : COPY);
		}
		case 83:
		case 84: {
			const [count, start, options, spaces] = [uint(44), uint(48), uint(52), uint(72)];
			const wide = kind === 84;
			if (count > 65535 || start + count * (wide ? 2 : 1) > data.length) return;
			const text = Array.from({ length: count }, (_, i) => (wide ? view.getUint16(start + i * 2, true) : data[start + i]!));
			const pairs = options & 0x2000 ? 2 : 1;
			const advance = spaces && spaces + count * 4 * pairs <= data.length ? text.reduce((sum, _, i) => sum + int(spaces + i * 4 * pairs), 0) : undefined;
			// Numbers of glyphs say nothing without the font.
			const shown = options & 0x10 ? '' : wide ? String.fromCharCode(...text.slice(0, 1000)) : decode(text.slice(0, 1000), state.font.charset);
			return p.text(shown, pair(36), advance, four(56), (options & 2) !== 0);
		}
		default:
	}
}
/** `R2_NOT`. */
const INVERT = 6;
/** The rim of a region: simple for one box, and for several their outer parts. */
function framed(p: Player, boxes: readonly (readonly number[])[], width: number, height: number): number[][] {
	const inside = (x: number, y: number): boolean => boxes.some(([a, b, c, d]) => x >= a! && x < c! && y >= b! && y < d!);
	const [xs, ys] = [0, 1].map((axis) => [...new Set(boxes.flatMap((box) => [box[axis]!, box[axis + 2]!].flatMap((value) => [value - (axis ? height : width), value, value + (axis ? height : width)])))].sort((a, b) => a - b)) as [number[], number[]];
	const work = xs.length * ys.length * boxes.length;
	if (work > 4_000_000) return [];
	p.count(work >> 5);
	const out: number[][] = [];
	for (let row = 0; row + 1 < ys.length; row++) {
		let from: number | undefined;
		for (let col = 0; col < xs.length; col++) {
			const [x, y] = [(xs[col]! + (xs[col + 1] ?? xs[col]!)) / 2, (ys[row]! + ys[row + 1]!) / 2];
			const rim = col + 1 < xs.length && inside(x, y) && !(inside(x - width, y) && inside(x + width, y) && inside(x, y - height) && inside(x, y + height));
			if (rim) from ??= xs[col]!;
			else if (from !== undefined) {
				out.push([from, ys[row]!, xs[col]!, ys[row + 1]!]);
				from = undefined;
			}
		}
	}
	return out;
}
const keep = (p: Player, index: number, tool: Tool): void => {
	if (index < 65536) p.tools[index] = tool;
};
function fontAt(data: Uint8Array, at: number, wide: boolean): Font {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const need = wide ? 92 : 18;
	if (at + need > data.length) return PLAIN_FONT;
	const [height, angle, weight] = wide ? [view.getInt32(at, true), view.getInt32(at + 8, true), view.getInt32(at + 16, true)] : [view.getInt16(at, true), view.getInt16(at + 4, true), view.getInt16(at + 8, true)];
	const flags = at + (wide ? 20 : 10);
	const from = at + (wide ? 28 : 18);
	const codes: number[] = [];
	for (let i = 0; i < 32; i++) {
		const code = wide ? (from + i * 2 + 2 <= data.length ? view.getUint16(from + i * 2, true) : 0) : (data[from + i] ?? 0);
		if (!code) break;
		codes.push(code);
	}
	return { height, angle, bold: weight >= 600, italic: data[flags] !== 0, underline: data[flags + 1] !== 0, strikethrough: data[flags + 2] !== 0, charset: data[flags + 3]!, face: wide ? String.fromCharCode(...codes) : decode(codes, 0) };
}
const CHARSETS: Readonly<Record<number, string>> = { 128: 'shift_jis', 129: 'euc-kr', 134: 'gbk', 136: 'big5', 161: 'windows-1253', 162: 'windows-1254', 163: 'windows-1258', 177: 'windows-1255', 178: 'windows-1256', 186: 'windows-1257', 204: 'windows-1251', 222: 'windows-874', 238: 'windows-1250' };
const decode = (bytes: readonly number[], charset: number): string => new TextDecoder(CHARSETS[charset] ?? 'windows-1252').decode(Uint8Array.from(bytes));

function playWmf(file: Uint8Array, budget?: Budget, exact = false): Drawing | undefined {
	const placed = file[0] === 0xd7 && file[1] === 0xcd && file[2] === 0xc6 && file[3] === 0x9a;
	const data = placed ? file.subarray(22) : file;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	if (data.length < 18 || view.getUint16(2, true) !== 9) return undefined;
	const head = new DataView(file.buffer, file.byteOffset, file.byteLength);
	const box = placed ? [6, 8, 10, 12].map((at) => head.getInt16(at, true)) : undefined;
	const inch = placed ? head.getUint16(14, true) || 1440 : 1440;
	const p = new Player(exact, budget);
	p.state.mode = 8;
	let first: { at: Point; size: Point } | undefined;
	if (box) [p.state.windowAt, p.state.window, p.state.view] = [[box[0]!, box[1]!], [box[2]! - box[0]!, box[3]! - box[1]!], [box[2]! - box[0]!, box[3]! - box[1]!]];
	for (let at = 18, count = 0; at + 6 <= data.length && count < MAX_RECORDS; count++) {
		p.budget.spend('records', 1);
		const size = view.getUint32(at, true) * 2;
		const type = view.getUint16(at + 4, true);
		if (size < 6 || at + size > data.length || !type) break;
		// The picture is as large as the window it sets first; later windows are measured in it.
		if (type === 0x020c && !first && !box) {
			const extent: Point = [view.getInt16(at + 8, true), view.getInt16(at + 6, true)];
			if (extent[0] && extent[1]) {
				p.state.window = extent;
				p.state.view = [Math.abs(extent[0]), Math.abs(extent[1])];
				first = { at: p.state.windowAt, size: p.state.view };
			}
		} else wmfRecord(p, type, data.subarray(at + 6, at + size));
		at += size;
	}
	if (p.unusual && !exact) return playWmf(file, budget, true);
	const extent = first?.size ?? p.state.view;
	const whole: Frame = { x: 0, y: 0, w: Math.abs(extent[0]), h: Math.abs(extent[1]) };
	return finish(p, whole, { width: (whole.w / inch) * 72, height: (whole.h / inch) * 72 });
}
function wmfRecord(p: Player, type: number, data: Uint8Array): void {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const word = (at: number): number => (at * 2 + 2 <= data.length ? view.getInt16(at * 2, true) : 0);
	const long = (at: number): number => (at * 2 + 4 <= data.length ? view.getUint32(at * 2, true) : 0);
	/** Two numbers of which the vertical one comes first. */
	const back = (at: number): Point => [word(at + 1), word(at)];
	const box = (at: number): number[] => [word(at + 3), word(at + 2), word(at + 1), word(at)];
	const points = (at: number, count: number): Point[] => Array.from({ length: Math.max(0, Math.min(count, Math.floor((data.length / 2 - at) / 2))) }, (_, i): Point => [word(at + i * 2), word(at + i * 2 + 1)]);
	const add = (tool: Tool): void => {
		while (p.tools[p.free] !== undefined) p.free++;
		keep(p, p.free, tool);
	};
	const { state } = p;
	const regionOf = (index: number): readonly (readonly number[])[] => {
		const tool = p.tools[index & 0xffff];
		return tool && 'region' in tool ? tool.region : [];
	};
	const brushIn = (index: number): Fill | undefined => {
		const tool = p.tools[index & 0xffff];
		return tool && 'brush' in tool ? tool.brush : undefined;
	};
	switch (type) {
		case 0x0201: state.back = colorIn(state, data, 0); return;
		case 0x0209: state.color = colorIn(state, data, 0); return;
		case 0x0104: state.operation = Math.max(1, Math.min(16, word(0))); return;
		case 0x0106: state.winding = word(0) === 2; return;
		case 0x0102: state.opaque = word(0) === 2; return;
		case 0x012e: state.align = word(0) & 0xffff; return;
		case 0x020b: state.windowAt = back(0); return;
		case 0x020c: state.window = back(0); return;
		case 0x020f: state.windowAt = [state.windowAt[0] + word(1), state.windowAt[1] + word(0)]; return;
		case 0x0410: state.window = [(state.window[0] * word(3)) / (word(2) || 1), (state.window[1] * word(1)) / (word(0) || 1)]; return;
		case 0x0214: state.at = back(0); return;
		case 0x0213: return p.lineTo([back(0)]);
		case 0x0416: return p.clipBox(box(0));
		case 0x0415: return p.clipBox(box(0), 'exclude');
		case 0x0220: return p.moveClip(word(1), word(0));
		case 0x012c: {
			// Regions are in units of a device that does not exist here; those of the drawing are the best guess.
			const tool = p.tools[word(0) & 0xffff];
			if (tool && 'region' in tool) p.clip(clipOf(joined(tool.region.map((box) => p.placed(box)))), 'replace');
			else if (!word(0)) state.clip = undefined;
			return;
		}
		case 0x0228: return p.region(regionOf(word(0)), brushIn(word(1)));
		case 0x0429: return p.region(framed(p, regionOf(word(0)), word(3), word(2)), brushIn(word(1)));
		case 0x012a: return p.region(regionOf(word(0)), '000000', INVERT);
		case 0x012b: return p.region(regionOf(word(0)), state.brush);
		case 0x0234: return p.select(p.tools[word(0) & 0xffff]);
		case 0x00f7: return add({ palette: Array.from({ length: Math.max(0, Math.min(word(1) & 0xffff, (data.length - 4) >> 2)) }, (_, i) => colorAt(data, 4 + i * 4)) });
		case 0x06ff: {
			const boxes: number[][] = [];
			for (let at = 11, scan = 0; scan < word(5) && at + 3 < data.length / 2; scan++) {
				const count = word(at);
				for (let i = 0; i + 1 < count; i += 2) boxes.push([word(at + 3 + i), word(at + 1), word(at + 4 + i), word(at + 2)]);
				at += count + 4;
			}
			return add({ region: boxes });
		}
		case 0x001e: return p.save();
		case 0x0127: return p.restore(word(0));
		case 0x012d: return p.select(p.tools[word(0) & 0xffff]);
		case 0x01f0:
			delete p.tools[word(0) & 0xffff];
			p.free = Math.min(p.free, word(0) & 0xffff);
			return;
		case 0x02fa: return add({ pen: penOf(word(0), word(1), colorIn(state, data, 6)) });
		case 0x02fc: return add({ brush: brushOf(word(0), colorIn(state, data, 2), word(3), state) });
		case 0x02fb: return add({ font: fontAt(data, 0, false) });
		case 0x0142: return add({ brush: textureOf(bitmapOf(p, data, 4, 0, word(1))) });
		case 0x01f9: return add({ other: true });
		case 0x0418: return p.ellipse(box(0));
		case 0x041b: return p.box(box(0));
		case 0x061c: return p.roundBox(box(2), word(1), word(0));
		case 0x0817: return p.arc(box(4), back(2), back(0), 'arc');
		case 0x081a: return p.arc(box(4), back(2), back(0), 'pie');
		case 0x0830: return p.arc(box(4), back(2), back(0), 'chord');
		case 0x0324: return p.shape([points(1, word(0))]);
		case 0x0325: return p.shape([points(1, word(0))], { fill: false, closed: false });
		case 0x0538: {
			const count = Math.max(0, Math.min(word(0), data.length / 2));
			let at = 1 + count;
			return p.shape(Array.from({ length: count }, (_, i) => {
				const part = points(at, word(1 + i));
				at += part.length * 2;
				return part;
			}));
		}
		case 0x0521: {
			const count = Math.max(0, Math.min(word(0), data.length - 2));
			const after = 1 + Math.ceil(count / 2);
			return p.text(decode([...data.subarray(2, 2 + count)].slice(0, 1000), state.font.charset), back(after), undefined);
		}
		case 0x0a32: {
			const [at, count, options] = [back(0), Math.max(0, Math.min(word(2), data.length)), word(3)];
			const boxed = (options & 6) !== 0;
			const start = boxed ? 16 : 8;
			const spaces = start + Math.ceil(count / 2) * 2;
			const advance = spaces + count * 2 <= data.length && count ? Array.from({ length: count }, (_, i) => word(spaces / 2 + i)).reduce((sum, value) => sum + value, 0) : undefined;
			return p.text(decode([...data.subarray(start, start + count)].slice(0, 1000), state.font.charset), at, advance, boxed ? [word(4), word(5), word(6), word(7)] : undefined, (options & 2) !== 0);
		}
		case 0x0940:
		case 0x0b41: {
			const stretched = type === 0x0b41;
			const operation = long(0);
			const [sy, sx] = stretched ? [word(4), word(5)] : [word(2), word(3)];
			const at = stretched ? 6 : 4;
			const [height, width, y, x] = [0, 1, 2, 3].map((i) => word(at + i)) as [number, number, number, number];
			// Without a bitmap there is one more word.
			if (data.length <= 24) {
				const [h, w, top, left] = [1, 2, 3, 4].map((i) => word(at + i)) as [number, number, number, number];
				return p.area([left, top, left + w, top + h], state.brush ?? 'FFFFFF', tableOf(operation));
			}
			const image = bitmapOf(p, data, (at + 4) * 2, 0, 0);
			if (image) p.image(image, [sx, sy, stretched ? word(3) : width, stretched ? word(2) : height], x, y, width, height, tableOf(operation));
			return;
		}
		case 0x061d: {
			const [h, w, top, left] = [2, 3, 4, 5].map(word) as [number, number, number, number];
			return p.area([left, top, left + w, top + h], state.brush ?? 'FFFFFF', tableOf(long(0)));
		}
		case 0x0d33:
		case 0x0f43: {
			const stretched = type === 0x0f43;
			const image = !p.exact && word(stretched ? 19 : 17) === 2 ? undefined : bitmapOf(p, data, stretched ? 22 : 18, 0, word(stretched ? 2 : 0));
			const [sh, sw, sy, sx, h, w, y, x] = (stretched ? [3, 4, 5, 6, 7, 8, 9, 10] : [5, 6, 3, 4, 5, 6, 7, 8]).map(word) as [number, number, number, number, number, number, number, number];
			if (image) p.image(image, [sx, image.height - sy - sh, sw, sh], x, y, w, h, stretched ? tableOf(long(0)) : COPY);
			return;
		}
		default:
	}
}

/** The drawing of an EMF or WMF file; undefined for other files, for damaged ones and for those that show nothing. */
export const readMetafile = (data: Uint8Array): Drawing | undefined => play(data);
/** A metafile inside another one. */
function readInner(data: Uint8Array, outer: Budget): Drawing | undefined {
	const budget = outer.inner();
	return budget && play(data, budget);
}
function play(data: Uint8Array, budget?: Budget): Drawing | undefined {
	if (data.length < 18 || data.length > MAX_FILE) return undefined;
	try {
		const emf = data.length > 88 && data[0] === 1 && !data[1] && !data[2] && !data[3] && data[40] === 0x20 && data[41] === 0x45 && data[42] === 0x4d && data[43] === 0x46;
		return emf ? playEmf(data, budget) : playWmf(data, budget);
	} catch {
		return undefined;
	}
}
