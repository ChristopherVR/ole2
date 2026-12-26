/**
 * Plays the drawings of enhanced and of Windows metafiles (EMF and WMF) into
 * another picture, for the fills of charts and the pictures on worksheets.
 * Record layouts are those of [MS-EMF] 2.3 and [MS-WMF] 2.3.
 *
 * Left out: raster operations other than a plain copy, regions, colour tables
 * and records that only EMF+ readers know.
 *
 * @module chart-picture/metafile
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';
import { averageColor } from './bitmap.js';
import type { EmfCanvas, Point, Stroke, TextStyle } from './emf-canvas.js';
import type { Fill, Frame, Pattern } from './paint.js';

/** A metafile that can be drawn anywhere at any size. */
export interface Drawing {
	/** Natural size in points, at 96 pixels to the inch as Excel counts. */
	width: number;
	height: number;
	/** Colour of the largest area. */
	rgb: string;
	draw(canvas: EmfCanvas, frame: Frame): void;
}

const MAX_RECORDS = 100_000;
const MAX_STEPS = 20_000;
const MAX_POINTS = 400_000;
const MAX_FILE = 1 << 25;
const TURN = Math.PI * 2;

type Matrix = readonly [number, number, number, number, number, number];
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
/** `a` first, then `b`. */
const times = (a: Matrix, b: Matrix): Matrix => [
	a[0] * b[0] + a[1] * b[2],
	a[0] * b[1] + a[1] * b[3],
	a[2] * b[0] + a[3] * b[2],
	a[2] * b[1] + a[3] * b[3],
	a[4] * b[0] + a[5] * b[2] + b[4],
	a[4] * b[1] + a[5] * b[3] + b[5],
];
interface Font {
	height: number;
	angle: number;
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strikethrough: boolean;
	face: string;
	charset: number;
}
interface Pen {
	rgb: string;
	width: number;
	dash?: readonly number[];
	none?: true;
}
type Tool = { pen: Pen } | { brush: Fill | undefined } | { font: Font } | { other: true };
interface State {
	world: Matrix;
	mode: number;
	windowAt: Point;
	window: Point;
	viewAt: Point;
	view: Point;
	at: Point;
	pen: Pen;
	brush: Fill | undefined;
	font: Font;
	color: string;
	back: string;
	opaque: boolean;
	align: number;
	clip: readonly (readonly Point[])[];
	clockwise: boolean;
}
const HATCHES: readonly (readonly number[])[] = [
	[0, 0, 0, 0xff, 0, 0, 0, 0],
	[8, 8, 8, 8, 8, 8, 8, 8],
	[0x80, 0x40, 0x20, 0x10, 8, 4, 2, 1],
	[1, 2, 4, 8, 0x10, 0x20, 0x40, 0x80],
	[8, 8, 8, 0xff, 8, 8, 8, 8],
	[0x81, 0x42, 0x24, 0x18, 0x18, 0x24, 0x42, 0x81],
];
const DASHES: readonly (readonly number[] | undefined)[] = [undefined, [3, 1], [1, 1], [3, 1, 1, 1], [3, 1, 1, 1, 1, 1]];
const PLAIN_FONT: Font = { height: -13, angle: 0, bold: false, italic: false, underline: false, strikethrough: false, face: 'Arial', charset: 0 };
/** Units of a map mode to the pixel, at 96 to the inch. */
const UNITS: Readonly<Record<number, number>> = { 2: 96 / 254, 3: 96 / 2540, 4: 96 / 100, 5: 96 / 1000, 6: 96 / 1440 };

/** Turns drawing calls in the units of a metafile into steps in its device units. */
class Player {
	readonly steps: { clip: State['clip']; draw: (canvas: EmfCanvas, to: (point: Point) => Point, scale: number) => void }[] = [];
	readonly tools: (Tool | undefined)[] = [];
	state: State = {
		world: IDENTITY, mode: 1, windowAt: [0, 0], window: [1, 1], viewAt: [0, 0], view: [1, 1], at: [0, 0],
		pen: { rgb: '000000', width: 0 }, brush: 'FFFFFF', font: PLAIN_FONT, color: '000000', back: 'FFFFFF', opaque: true, align: 0, clip: [], clockwise: false,
	};
	readonly #saved: State[] = [];
	#path: { points: Point[]; closed: boolean }[] | undefined;
	#done: { points: Point[]; closed: boolean }[] = [];
	#budget = MAX_POINTS;
	#largest = 0;
	rgb = 'FFFFFF';

	save(): void {
		if (this.#saved.length < 256) this.#saved.push({ ...this.state });
	}
	restore(by: number): void {
		const at = by < 0 ? this.#saved.length + by : by - 1;
		const found = this.#saved[at];
		if (!found) return;
		this.state = found;
		this.#saved.length = at;
	}
	/** From the units of the drawing to those of its device. */
	matrix(): Matrix {
		const { world, mode, windowAt, window, viewAt, view } = this.state;
		const unit = UNITS[mode];
		const [kx, ky] = mode === 1 ? [1, 1] : unit ? [unit, -unit] : [view[0] / (window[0] || 1), view[1] / (window[1] || 1)];
		return times(world, [kx, 0, 0, ky, viewAt[0] - windowAt[0] * kx, viewAt[1] - windowAt[1] * ky]);
	}
	#place(point: Point, m = this.matrix()): Point {
		return [point[0] * m[0] + point[1] * m[2] + m[4], point[0] * m[1] + point[1] * m[3] + m[5]];
	}
	#scale(m = this.matrix()): number {
		return Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2])) || 1;
	}
	#step(draw: (canvas: EmfCanvas, to: (point: Point) => Point, scale: number) => void): void {
		if (this.steps.length >= MAX_STEPS) throw new RangeError('The metafile holds too many shapes.');
		this.steps.push({ clip: this.state.clip, draw });
	}
	#stroke(): ((scale: number) => Stroke) | undefined {
		const { pen } = this.state;
		if (pen.none) return undefined;
		const width = pen.width * this.#scale();
		return (scale) => {
			const own = Math.max(0.25, width * scale, width ? 0 : 0.5);
			return { rgb: pen.rgb, width: own, ...(pen.dash ? { dash: pen.dash.map((length) => length * Math.max(own, 0.75)) } : {}) };
		};
	}
	/** Close, fill and outline shapes; the parts of a shape cut holes into each other. */
	shape(parts: readonly (readonly Point[])[], { fill = true, stroke = true, closed = true }: { fill?: boolean; stroke?: boolean; closed?: boolean } = {}): void {
		const known = parts.filter((part) => part.length > 0);
		this.#budget -= known.reduce((sum, part) => sum + part.length, 0);
		if (this.#budget < 0) throw new RangeError('The metafile holds too many points.');
		if (this.#path) {
			for (const part of known) this.#path.push({ points: [...part], closed });
			return;
		}
		const m = this.matrix();
		this.#paint(known.map((part) => ({ points: part.map((point) => this.#place(point, m)), closed })), fill, stroke);
	}
	#paint(parts: readonly { points: readonly Point[]; closed: boolean }[], fill: boolean, stroke: boolean): void {
		const { brush } = this.state;
		const areas = fill && brush !== undefined ? parts.filter(({ points }) => points.length > 2) : [];
		const outline = stroke ? this.#stroke() : undefined;
		if (areas.length) {
			// Going back to the first point between the parts adds no area.
			const [first] = areas[0]!.points;
			const joined = areas.flatMap(({ points }, i) => (i ? [...points, points[0]!, first!] : [...points, first!]));
			const [xs, ys] = [joined.map(([x]) => x), joined.map(([, y]) => y)];
			const size = joined.length < 50_000 ? (Math.max(...xs) - Math.min(...xs)) * (Math.max(...ys) - Math.min(...ys)) : 0;
			if (size > this.#largest) [this.#largest, this.rgb] = [size, typeof brush === 'string' ? brush : 'rgb' in brush! ? brush.rgb : this.rgb];
			this.#step((canvas, to) => canvas.polygon(joined.map(to), brush));
		}
		if (outline)
			for (const { points, closed } of parts)
				if (points.length > 1 || closed)
					this.#step((canvas, to, scale) => (closed && points.length > 2 ? canvas.polygon(points.map(to), undefined, outline(scale)) : canvas.polyline(points.map(to), outline(scale))));
	}
	/** Go on with a line from the current place. */
	lineTo(points: readonly Point[]): void {
		if (!points.length) return;
		if (this.#path) {
			const last = this.#path.at(-1);
			this.#budget -= points.length;
			if (this.#budget < 0) throw new RangeError('The metafile holds too many points.');
			if (last && !last.closed && last.points.at(-1)![0] === this.state.at[0] && last.points.at(-1)![1] === this.state.at[1]) last.points.push(...points);
			else this.#path.push({ points: [this.state.at, ...points], closed: false });
		} else this.shape([[this.state.at, ...points]], { fill: false, closed: false });
		this.state.at = points.at(-1)!;
	}
	begin(): void {
		this.#path = [];
	}
	end(): void {
		const m = this.matrix();
		this.#done = (this.#path ?? []).map(({ points, closed }) => ({ closed, points: points.map((point) => this.#place(point, m)) }));
		this.#path = undefined;
	}
	close(): void {
		const last = this.#path?.at(-1);
		if (last) last.closed = true;
	}
	paintPath(fill: boolean, stroke: boolean): void {
		this.#paint(this.#done, fill, stroke);
		this.#done = [];
	}
	clipPath(mode: number): void {
		const outline = this.#done.flatMap(({ points }) => (points.length > 2 ? [...points, points[0]!, this.#done[0]!.points[0]!] : []));
		this.#clip(outline, mode);
		this.#done = [];
	}
	clipBox([a, b, c, d]: readonly number[]): void {
		const m = this.matrix();
		this.#clip(([[a, b], [c, b], [c, d], [a, d]] as Point[]).map((point) => this.#place(point, m)), 1);
	}
	/** Clip to a region in device units, or to nothing when it is left out. */
	clipRegion(boxes: readonly (readonly number[])[] | undefined, mode: number): void {
		if (!boxes) this.state.clip = [];
		else {
			const points = boxes.slice(0, 2000).flatMap(([a, b, c, d]): Point[] => [[a!, b!], [c!, b!], [c!, d!], [a!, d!], [a!, b!], [boxes[0]![0]!, boxes[0]![1]!]]);
			this.#clip(points, mode);
		}
	}
	#clip(outline: readonly Point[], mode: number): void {
		// 1 intersects and 5 replaces; joined and excluded areas are left as they were.
		if (outline.length < 3) return;
		if (mode === 1) this.state.clip = [...this.state.clip, outline].slice(-8);
		else if (mode === 5) this.state.clip = [outline];
	}
	arc([a, b, c, d]: readonly number[], [sx, sy]: Point, [ex, ey]: Point, kind: 'arc' | 'pie' | 'chord' | 'to'): void {
		const [cx, cy, rx, ry] = [(a! + c!) / 2, (b! + d!) / 2, Math.abs(c! - a!) / 2, Math.abs(d! - b!) / 2];
		const angle = (x: number, y: number): number => Math.atan2((y - cy) / (ry || 1), (x - cx) / (rx || 1));
		const from = angle(sx, sy);
		let sweep = angle(ex, ey) - from;
		// Without a direction, arcs run against the clock; heights grow downwards.
		if (this.state.clockwise) while (sweep <= 1e-9) sweep += TURN;
		else while (sweep >= -1e-9) sweep -= TURN;
		const points = curve(cx, cy, rx, ry, from, sweep);
		if (kind === 'to') this.lineTo(points);
		else if (kind === 'arc') this.shape([points], { fill: false, closed: false });
		else this.shape([kind === 'pie' ? [[cx, cy], ...points] : points]);
	}
	ellipse([a, b, c, d]: readonly number[]): void {
		this.shape([curve((a! + c!) / 2, (b! + d!) / 2, Math.abs(c! - a!) / 2, Math.abs(d! - b!) / 2, 0, TURN).slice(0, -1)]);
	}
	box([a, b, c, d]: readonly number[]): void {
		this.shape([[[a!, b!], [c!, b!], [c!, d!], [a!, d!]]]);
	}
	roundBox([a, b, c, d]: readonly number[], width: number, height: number): void {
		const [left, right] = [Math.min(a!, c!), Math.max(a!, c!)];
		const [top, bottom] = [Math.min(b!, d!), Math.max(b!, d!)];
		const [rx, ry] = [Math.min(Math.abs(width), right - left) / 2, Math.min(Math.abs(height), bottom - top) / 2];
		const corner = (x: number, y: number, from: number): Point[] => curve(x, y, rx, ry, from, TURN / 4);
		this.shape([[...corner(right - rx, top + ry, -TURN / 4), ...corner(right - rx, bottom - ry, 0), ...corner(left + rx, bottom - ry, TURN / 4), ...corner(left + rx, top + ry, TURN / 2)]]);
	}
	bezier(points: readonly Point[]): Point[] {
		const out: Point[] = [points[0]!];
		for (let i = 0; i + 3 < points.length; i += 3) {
			const [a, b, c, d] = points.slice(i, i + 4) as [Point, Point, Point, Point];
			for (let k = 1; k <= 12; k++) {
				const [t, u] = [k / 12, 1 - k / 12];
				const value = (axis: 0 | 1): number => u ** 3 * a[axis] + 3 * u * u * t * b[axis] + 3 * u * t * t * c[axis] + t ** 3 * d[axis];
				out.push([value(0), value(1)]);
			}
		}
		return out;
	}
	area([a, b, c, d]: readonly number[], brush: Fill): void {
		const old = this.state;
		this.state = { ...old, brush };
		this.shape([[[a!, b!], [c!, b!], [c!, d!], [a!, d!]]], { stroke: false });
		this.state = old;
	}
	image(bitmap: Bitmap, part: readonly [number, number, number, number], x: number, y: number, width: number, height: number): void {
		const m = this.matrix();
		const corners = ([[x, y], [x + width, y], [x + width, y + height], [x, y + height]] as Point[]).map((point) => this.#place(point, m));
		this.#step((canvas, to) => {
			const placed = corners.map(to);
			const [left, top] = [Math.min(...placed.map(([px]) => px)), Math.min(...placed.map(([, py]) => py))];
			canvas.image(bitmap, part, left, top, Math.max(...placed.map(([px]) => px)) - left, Math.max(...placed.map(([, py]) => py)) - top);
		});
	}
	/** `advance` is the width of the whole text, if it is given. */
	text(value: string, at: Point, advance: number | undefined, box?: readonly number[], filled = false): void {
		const { font, color, align, back, opaque } = this.state;
		if (box && filled) this.area(box, back);
		if (!value) return;
		const m = this.matrix();
		const start = align & 1 ? this.state.at : at;
		const placed = this.#place(start, m);
		const along = this.#place([start[0] + 1, start[1]], m);
		const turn = font.angle / 10 - (Math.atan2(along[1] - placed[1], along[0] - placed[0]) * 180) / Math.PI;
		const high = Math.hypot(m[2], m[3]) * Math.abs(font.height || 13);
		// Positive heights are those of a line, negative ones those of the letters.
		const size = font.height > 0 ? high / 1.15 : high;
		const wide = advance === undefined ? undefined : advance * Math.hypot(m[0], m[1]);
		const side = align & 6;
		const level = align & 24;
		const drop = level === 24 ? 0 : level === 8 ? -size * 0.21 : size * 0.91;
		void opaque;
		this.#step((canvas, to, scale) => {
			const [x, y] = to(placed);
			const radians = (turn * Math.PI) / 180;
			const style: TextStyle = {
				size: Math.max(0.5, size * scale), bold: font.bold, italic: font.italic, underline: font.underline, strikethrough: font.strikethrough, face: font.face || 'Arial', rgb: color,
				align: side === 6 ? 'center' : side === 2 ? 'right' : 'left', ...(Math.abs(turn) > 0.05 ? { angle: turn } : {}), ...(wide ? { width: wide * scale } : {}),
			};
			canvas.text(value, x + Math.sin(radians) * drop * scale, y + Math.cos(radians) * drop * scale, style);
		});
		if (align & 1 && advance) this.state.at = [this.state.at[0] + advance, this.state.at[1]];
	}
	select(tool: Tool | undefined): void {
		if (!tool || 'other' in tool) return;
		if ('pen' in tool) this.state.pen = tool.pen;
		else if ('font' in tool) this.state.font = tool.font;
		else this.state.brush = tool.brush;
	}
}
function curve(cx: number, cy: number, rx: number, ry: number, from: number, sweep: number): Point[] {
	const steps = Math.max(2, Math.ceil(Math.abs(sweep) / 0.13));
	return Array.from({ length: steps + 1 }, (_, i): Point => {
		const angle = from + (sweep * i) / steps;
		return [cx + Math.cos(angle) * rx, cy + Math.sin(angle) * ry];
	});
}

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
/** A bitmap from a header and its pixels, whose rows run from the bottom as in most files. */
function bitmapAt(data: Uint8Array, at: number, bits: number, end = data.length): Bitmap | undefined {
	if (at + 16 > end) return undefined;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const size = view.getUint32(at, true);
	if (size !== 40 && size !== 108 && size !== 124) return undefined;
	const [width, high] = [view.getInt32(at + 4, true), view.getInt32(at + 8, true)];
	const height = Math.abs(high);
	const depth = view.getUint16(at + 14, true);
	const method = view.getUint32(at + 16, true);
	if (width < 1 || !height || width > 32767 || height > 32767 || ![1, 4, 8, 16, 24, 32].includes(depth) || (method && method !== 3)) return undefined;
	const colors = depth <= 8 ? Math.min(256, view.getUint32(at + 32, true) || 1 << depth) : 0;
	const table = at + size + (method === 3 && size === 40 ? 12 : 0);
	const start = bits || table + colors * 4;
	const row = Math.ceil((width * depth) / 32) * 4;
	if (table + colors * 4 > end || start + row * height > end) return undefined;
	const header = new Uint8Array(40 + (method === 3 ? 12 : 0) + colors * 4);
	header.set(data.subarray(at, at + 40));
	if (method === 3) header.set(size === 40 ? data.subarray(at + 40, at + 52) : data.subarray(at + 40, at + 52), 40);
	header.set(data.subarray(table, table + colors * 4), header.length - colors * 4);
	const own = new DataView(header.buffer);
	own.setUint32(0, 40, true);
	own.setInt32(8, height, true);
	own.setUint32(20, row * height, true);
	let pixels = data.subarray(start, start + row * height);
	if (high < 0) {
		pixels = new Uint8Array(row * height);
		for (let y = 0; y < height; y++) pixels.set(data.subarray(start + y * row, start + (y + 1) * row), (height - 1 - y) * row);
	}
	return { width, height, header, pixels };
}
const textureOf = (image: Bitmap | undefined): Fill => (image ? { image, tile: true, rgb: averageColor(image) } : 'C0C0C0');
/** `SRCCOPY`, and the copies through a mask that programs make of pictures without one. */
const copies = (operation: number): boolean => operation === 0x00cc0020 || operation === 0x00ee0086 || operation === 0x008800c6 || operation === 0x40cc0020;

const STOCK: readonly (Tool | undefined)[] = [
	{ brush: 'FFFFFF' }, { brush: 'C0C0C0' }, { brush: '808080' }, { brush: '404040' }, { brush: '000000' }, { brush: undefined },
	{ pen: { rgb: 'FFFFFF', width: 0 } }, { pen: { rgb: '000000', width: 0 } }, { pen: { rgb: '000000', width: 0, none: true } }, undefined,
	...Array.from({ length: 8 }, (): Tool => ({ font: PLAIN_FONT })),
];

function finish(player: Player, whole: Frame, size: { width: number; height: number }): Drawing | undefined {
	const { steps, rgb } = player;
	if (!steps.length || !(whole.w > 0) || !(whole.h > 0)) return undefined;
	return {
		...size,
		rgb,
		draw(canvas, frame) {
			const [kx, ky] = [frame.w / whole.w, frame.h / whole.h];
			const to = ([x, y]: Point): Point => [frame.x + (x - whole.x) * kx, frame.y + (y - whole.y) * ky];
			const scale = Math.sqrt(Math.abs(kx * ky));
			canvas.clipped(frame.x, frame.y, frame.w, frame.h, () => {
				for (let at = 0; at < steps.length; ) {
					const { clip } = steps[at]!;
					let end = at;
					while (end < steps.length && steps[end]!.clip === clip) end++;
					const part = steps.slice(at, end);
					const inside = (level: number): void => {
						if (level < clip.length) canvas.within(clip[level]!.map(to), () => inside(level + 1));
						else for (const { draw } of part) draw(canvas, to, scale);
					};
					inside(0);
					at = end;
				}
			});
		},
	};
}

function playEmf(data: Uint8Array): Drawing | undefined {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const box = [24, 28, 32, 36].map((at) => view.getInt32(at, true)) as [number, number, number, number];
	const [pixelsX, pixelsY, wide, high] = [72, 76, 80, 84].map((at) => view.getInt32(at, true)) as [number, number, number, number];
	const [kx, ky] = wide > 0 && high > 0 ? [pixelsX / wide / 100, pixelsY / high / 100] : [96 / 2540, 96 / 2540];
	const whole: Frame = { x: box[0] * kx, y: box[1] * ky, w: (box[2] - box[0]) * kx, h: (box[3] - box[1]) * ky };
	if (!(whole.w > 0) || !(whole.h > 0)) return undefined;
	const p = new Player();
	let count = 0;
	for (let at = 0; at + 8 <= data.length && count < MAX_RECORDS; count++) {
		const type = view.getUint32(at, true);
		const size = view.getUint32(at + 4, true);
		if (size < 8 || size % 4 || at + size > data.length) break;
		if (type === 14) break;
		emfRecord(p, type, data.subarray(at, at + size));
		at += size;
	}
	return finish(p, whole, { width: whole.w * 0.75, height: whole.h * 0.75 });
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
		case 24: state.color = colorAt(data, 8); return;
		case 25: state.back = colorAt(data, 8); return;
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
		case 38: keep(p, uint(8), { pen: penOf(uint(12), int(16), colorAt(data, 24)) }); return;
		case 95: keep(p, uint(8), { pen: penOf(uint(28), uint(28) & 0x10000 ? uint(32) : 0, colorAt(data, 40)) }); return;
		case 39: keep(p, uint(8), { brush: brushOf(uint(12), colorAt(data, 16), uint(20), state) }); return;
		case 93:
		case 94: {
			const [header, bits] = [uint(16), uint(24)];
			keep(p, uint(8), { brush: textureOf(has(header + 40) ? bitmapAt(data, header, bits) : undefined) });
			return;
		}
		case 82: keep(p, uint(8), { font: fontAt(data, 12, true) }); return;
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
		case 67: return p.clipPath(uint(8));
		case 75: {
			const length = uint(8);
			if (length < 32) return p.clipRegion(undefined, uint(12));
			const boxes = Math.min(uint(24), Math.floor((data.length - 48) / 16));
			return p.clipRegion(Array.from({ length: Math.max(0, boxes) }, (_, i) => four(48 + i * 16)), uint(12));
		}
		case 76:
		case 77:
		case 114:
		case 116: {
			// Without a source these fill an area with the brush.
			const place = four(24);
			const header = uint(84);
			if (kind <= 77 && !header) {
				const operation = uint(40);
				const brush = operation === 0x42 ? '000000' : operation === 0xff0062 ? 'FFFFFF' : operation === 0xf00021 ? state.brush : undefined;
				if (brush !== undefined) p.area([place[0]!, place[1]!, place[0]! + place[2]!, place[1]! + place[3]!], brush);
				return;
			}
			const image = (kind > 77 || copies(uint(40))) && has(header + 40) ? bitmapAt(data, header, uint(92)) : undefined;
			const source = kind === 76 ? [place[2]!, place[3]!] : [int(100), int(104)];
			if (image) p.image(image, [int(44), int(48), source[0]!, source[1]!], place[0]!, place[1]!, place[2]!, place[3]!);
			return;
		}
		case 80:
		case 81: {
			const header = uint(48);
			const image = has(header + 40) && (kind === 80 || copies(uint(68))) ? bitmapAt(data, header, uint(56)) : undefined;
			if (!image) return;
			const [x, y, sx, sy, sw, sh] = [24, 28, 32, 36, 40, 44].map(int) as [number, number, number, number, number, number];
			const [w, h] = kind === 81 ? [int(72), int(76)] : [sw, sh];
			// Rows of the source count from the bottom.
			return p.image(image, [sx, image.height - sy - sh, sw, sh], x, y, w, h);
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

function playWmf(file: Uint8Array): Drawing | undefined {
	const placed = file[0] === 0xd7 && file[1] === 0xcd && file[2] === 0xc6 && file[3] === 0x9a;
	const data = placed ? file.subarray(22) : file;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	if (data.length < 18 || view.getUint16(2, true) !== 9) return undefined;
	const head = new DataView(file.buffer, file.byteOffset, file.byteLength);
	const box = placed ? [6, 8, 10, 12].map((at) => head.getInt16(at, true)) : undefined;
	const inch = placed ? head.getUint16(14, true) || 1440 : 1440;
	const p = new Player();
	p.state.mode = 8;
	let first: { at: Point; size: Point } | undefined;
	if (box) [p.state.windowAt, p.state.window, p.state.view] = [[box[0]!, box[1]!], [box[2]! - box[0]!, box[3]! - box[1]!], [box[2]! - box[0]!, box[3]! - box[1]!]];
	for (let at = 18, count = 0; at + 6 <= data.length && count < MAX_RECORDS; count++) {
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
		let index = 0;
		while (p.tools[index] !== undefined) index++;
		keep(p, index, tool);
	};
	const { state } = p;
	switch (type) {
		case 0x0201: state.back = colorAt(data, 0); return;
		case 0x0209: state.color = colorAt(data, 0); return;
		case 0x0102: state.opaque = word(0) === 2; return;
		case 0x012e: state.align = word(0) & 0xffff; return;
		case 0x020b: state.windowAt = back(0); return;
		case 0x020c: state.window = back(0); return;
		case 0x020f: state.windowAt = [state.windowAt[0] + word(1), state.windowAt[1] + word(0)]; return;
		case 0x0410: state.window = [(state.window[0] * word(3)) / (word(2) || 1), (state.window[1] * word(1)) / (word(0) || 1)]; return;
		case 0x0214: state.at = back(0); return;
		case 0x0213: return p.lineTo([back(0)]);
		case 0x0416: return p.clipBox(box(0));
		case 0x012c: if (!word(0)) state.clip = []; return;
		case 0x001e: return p.save();
		case 0x0127: return p.restore(word(0));
		case 0x012d: return p.select(p.tools[word(0) & 0xffff]);
		case 0x01f0: delete p.tools[word(0) & 0xffff]; return;
		case 0x02fa: return add({ pen: penOf(word(0), word(1), colorAt(data, 6)) });
		case 0x02fc: return add({ brush: brushOf(word(0), colorAt(data, 2), word(3), state) });
		case 0x02fb: return add({ font: fontAt(data, 0, false) });
		case 0x0142: return add({ brush: textureOf(bitmapAt(data, 4, 0)) });
		case 0x00f7:
		case 0x01f9:
		case 0x06ff: return add({ other: true });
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
			// Without a bitmap there is one more word.
			const [height, width, y, x] = [0, 1, 2, 3].map((i) => word(at + i)) as [number, number, number, number];
			const image = copies(operation) ? bitmapAt(data, (at + 4) * 2, 0) : undefined;
			if (image) p.image(image, [sx, sy, stretched ? word(3) : width, stretched ? word(2) : height], x, y, width, height);
			else if (operation === 0xf00021 && state.brush !== undefined && data.length <= 24) {
				const more = data.length / 2 - at - 4;
				const [h, w, top, left] = [0, 1, 2, 3].map((i) => word(at + more + i)) as [number, number, number, number];
				p.area([left, top, left + w, top + h], state.brush);
			}
			return;
		}
		case 0x0f43: {
			const image = copies(long(0)) ? bitmapAt(data, 22, 0) : undefined;
			const [sh, sw, sy, sx, h, w, y, x] = [3, 4, 5, 6, 7, 8, 9, 10].map(word) as [number, number, number, number, number, number, number, number];
			if (image) p.image(image, [sx, image.height - sy - sh, sw, sh], x, y, w, h);
			return;
		}
		default:
	}
}

/** The drawing of an EMF or WMF file; undefined for other files, for damaged ones and for those that show nothing. */
export function readMetafile(data: Uint8Array): Drawing | undefined {
	if (data.length < 18 || data.length > MAX_FILE) return undefined;
	try {
		const emf = data.length > 88 && data[0] === 1 && !data[1] && !data[2] && !data[3] && data[40] === 0x20 && data[41] === 0x45 && data[42] === 0x4d && data[43] === 0x46;
		return emf ? playEmf(data) : playWmf(data);
	} catch {
		return undefined;
	}
}
