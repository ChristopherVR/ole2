/**
 * What the readers of metafiles share: the state of a device, and the steps of
 * its drawing in device units.
 *
 * @module chart-picture/metafile-player
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';
import { bitmapFrom, pixelsOfBitmap, type Pixels } from './bitmap.js';
import { joined, type EmfCanvas, type Point, type Stroke, type TextStyle } from './emf-canvas.js';
import { Budget, sizeOfClip, type Cost } from './metafile-budget.js';
import { clipOf, combined, movedClip, type Clip, type ClipMode } from './metafile-clip.js';
import { COPY, operated, tableOfPen, usesBrush, usesGround, usesSource, type Operation } from './metafile-ground.js';
import { plain, type Fill } from './paint.js';

const TURN = Math.PI * 2;

export type Matrix = readonly [number, number, number, number, number, number];
export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
/** `a` first, then `b`. */
export const times = (a: Matrix, b: Matrix): Matrix => [
	a[0] * b[0] + a[1] * b[2],
	a[0] * b[1] + a[1] * b[3],
	a[2] * b[0] + a[3] * b[2],
	a[2] * b[1] + a[3] * b[3],
	a[4] * b[0] + a[5] * b[2] + b[4],
	a[4] * b[1] + a[5] * b[3] + b[5],
];
export interface Font {
	height: number;
	angle: number;
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strikethrough: boolean;
	face: string;
	charset: number;
}
export interface Pen {
	rgb: string;
	width: number;
	dash?: readonly number[];
	none?: true;
}
export type Tool = { pen: Pen } | { brush: Fill | undefined } | { font: Font } | { region: readonly (readonly number[])[] } | { palette: readonly string[] } | { other: true };
export interface State {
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
	clip: Clip;
	/** Operation of pens and brushes, from 1; 13 is a plain copy. */
	operation: number;
	winding: boolean;
	palette: readonly string[];
	clockwise: boolean;
}
/** `R2_COPYPEN`. */
const PLAIN = 13;
const NOTHING = 11;
/** The palette of a device before a file selects one. */
const SYSTEM_PALETTE = ['000000', '800000', '008000', '808000', '000080', '800080', '008080', 'C0C0C0', 'C0DCC0', 'A6CAF0', 'FFFBF0', 'A0A0A4', '808080', 'FF0000', '00FF00', 'FFFF00', '0000FF', 'FF00FF', '00FFFF', 'FFFFFF'];
export const HATCHES: readonly (readonly number[])[] = [
	[0, 0, 0, 0xff, 0, 0, 0, 0],
	[8, 8, 8, 8, 8, 8, 8, 8],
	[0x80, 0x40, 0x20, 0x10, 8, 4, 2, 1],
	[1, 2, 4, 8, 0x10, 0x20, 0x40, 0x80],
	[8, 8, 8, 0xff, 8, 8, 8, 8],
	[0x81, 0x42, 0x24, 0x18, 0x18, 0x24, 0x42, 0x81],
];
export const DASHES: readonly (readonly number[] | undefined)[] = [undefined, [3, 1], [1, 1], [3, 1, 1, 1], [3, 1, 1, 1, 1, 1]];
export const PLAIN_FONT: Font = { height: -13, angle: 0, bold: false, italic: false, underline: false, strikethrough: false, face: 'Arial', charset: 0 };
/** Units of a map mode to the pixel, at 96 to the inch. */
const UNITS: Readonly<Record<number, number>> = { 2: 96 / 254, 3: 96 / 2540, 4: 96 / 100, 5: 96 / 1000, 6: 96 / 1440 };

type Draw = (canvas: Surface, to: (point: Point) => Point, scale: number, from: (point: Point) => Point) => void;
/** What steps draw on. */
export type Surface = Pick<EmfCanvas, 'polygon' | 'polyline' | 'image' | 'text' | 'sampled' | 'winding'>;
export interface Step {
	readonly clip: Clip;
	readonly draw: Draw;
	/** An operation on what lies below, which `draw` only stands in for. */
	readonly operate?: (to: (point: Point) => Point, scale: number, from: (point: Point) => Point) => Operation;
}
/** What a step takes besides itself. */
export interface StepOptions extends Partial<Cost> {
	readonly operate?: Step['operate'] | undefined;
	readonly clip?: Clip;
}
/** Pixels of a picture one can see through in part. */
const MAX_SAMPLED = 160_000;
/** What `bitmapFrom` leaves of a large picture. */
const MAX_BITMAP = 1 << 22;
/** Whether pictures are solid, and what bitmaps they give, once for each. */
const SOLID = new WeakMap<Pixels, { solid: boolean; bitmap?: Bitmap }>();
function lookAt(pixels: Pixels): { solid: boolean; bitmap?: Bitmap } {
	let found = SOLID.get(pixels);
	if (!found) {
		let solid = true;
		for (let at = 3; at < pixels.rgba.length && solid; at += 4) solid = pixels.rgba[at] === 255;
		SOLID.set(pixels, (found = { solid }));
	}
	return found;
}

/** Turns drawing calls in the units of a metafile into steps in its device units. */
export class Player {
	/** `exact` plays the records as GDI does, and not as GDI+ does. */
	constructor(readonly exact = false, readonly budget = Budget.full()) {}
	/** What drawing the steps once takes. */
	readonly cost: Cost = { steps: 0, points: 0, pixels: 0, records: 0 };
	readonly steps: Step[] = [];
	readonly tools: (Tool | undefined)[] = [];
	/** No place in `tools` before this one is empty. */
	free = 0;
	state: State = {
		world: IDENTITY, mode: 1, windowAt: [0, 0], window: [1, 1], viewAt: [0, 0], view: [1, 1], at: [0, 0],
		pen: { rgb: '000000', width: 0 }, brush: 'FFFFFF', font: PLAIN_FONT, color: '000000', back: 'FFFFFF', opaque: true, align: 0, clip: undefined, operation: PLAIN, winding: false, palette: SYSTEM_PALETTE, clockwise: false,
	};
	readonly #saved: State[] = [];
	/**
	 * Set by what Excel does not leave to GDI+: palettes, and operations of pictures and areas with the ground.
	 * GDI plays such files, and all of their records exactly.
	 */
	unusual = false;
	#path: { points: Point[]; closed: boolean }[] | undefined;
	#done: { points: Point[]; closed: boolean }[] = [];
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
	/** Add a step. Every choice of its clip draws it again. */
	step(draw: Draw, options: StepOptions = {}): void {
		const { operate, steps = 1, points = 0, pixels = 0 } = options;
		const clip = 'clip' in options ? options.clip : this.state.clip;
		const times = clip?.length ?? 1;
		const outlines = clip && (operate || this.steps.at(-1)?.clip !== clip) ? sizeOfClip(clip) : 0;
		for (const [kind, amount] of [['steps', Math.max(1, steps * times)], ['points', points * times + outlines], ['pixels', pixels * times]] as const) {
			this.budget.spend(kind, amount);
			this.cost[kind] += amount;
		}
		this.steps.push({ clip, draw, ...(operate ? { operate } : {}) });
	}
	/** Count points that are kept. */
	count(points: number): void {
		this.budget.spend('points', points);
	}
	/** The pixels of a bitmap. */
	pixels(bitmap: Bitmap): Pixels | undefined {
		this.budget.spend('pixels', bitmap.width * bitmap.height);
		return pixelsOfBitmap(bitmap);
	}
	/** Remember the colour of the largest area. */
	note(points: readonly Point[], rgb: string): void {
		if (points.length >= 50_000) return;
		const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
		const size = (Math.max(...xs) - Math.min(...xs)) * (Math.max(...ys) - Math.min(...ys));
		if (size > this.#largest) [this.#largest, this.rgb] = [size, rgb];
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
		const m = this.matrix();
		const placed = known.map((part) => ({ points: part.map((point) => this.#place(point, m)), closed }));
		for (const { points } of placed) this.count(points.length + 1);
		if (this.#path) this.#path.push(...placed);
		else this.#paint(placed, fill, stroke);
	}
	#paint(parts: readonly { points: readonly Point[]; closed: boolean }[], fill: boolean, stroke: boolean): void {
		const { operation, winding } = this.state;
		if (operation === NOTHING) return;
		const table = tableOfPen(operation);
		const deep = usesGround(table);
		const shown = (rgb: string): string => (deep ? rgb : operated(table, rgb));
		const brush = this.state.brush !== undefined && !deep && operation !== PLAIN ? shown(plain(this.state.brush)) : this.state.brush;
		const areas = fill && brush !== undefined ? parts.filter(({ points }) => points.length > 2) : [];
		const outline = stroke ? this.#stroke() : undefined;
		if (areas.length) {
			const whole = joined(areas.map(({ points }) => points));
			if (!deep) this.note(whole, plain(brush!));
			this.step((canvas, to) => (winding ? canvas.winding(() => canvas.polygon(whole.map(to), brush)) : canvas.polygon(whole.map(to), brush)), {
				operate: deep ? (to, scale) => ({ table, area: whole.map(to), winding, brush: brush!, ...(outline ? { rim: { parts: parts.map(({ points, closed }) => (closed ? [...points, points[0]!] : points).map(to)), stroke: outline(scale) } } : {}) }) : undefined,
				points: whole.length,
			});
		}
		if (outline)
			for (const { points, closed } of parts)
				if (points.length > 1 || closed) {
					const own = (scale: number): Stroke => ({ ...outline(scale), rgb: shown(outline(scale).rgb) });
					this.step(
						(canvas, to, scale) => (closed && points.length > 2 ? canvas.polygon(points.map(to), undefined, own(scale)) : canvas.polyline(points.map(to), own(scale))),
						{
							operate: deep ? (to, scale) => ({ table, lines: { parts: [(closed ? [...points, points[0]!] : points).map(to)], stroke: own(scale) }, brush: own(scale).rgb }) : undefined,
							points: points.length,
						},
					);
				}
	}
	/** Go on with a line from the current place. */
	lineTo(points: readonly Point[]): void {
		if (!points.length) return;
		if (this.#path) {
			// The transform of each record counts, not that at the end of the path.
			const m = this.matrix();
			const last = this.#path.at(-1);
			const [from, ...next] = [this.state.at, ...points].map((point) => this.#place(point, m)) as [Point, ...Point[]];
			this.count(next.length + 1);
			if (last && !last.closed && last.points.at(-1)![0] === from[0] && last.points.at(-1)![1] === from[1]) last.points.push(...next);
			else this.#path.push({ points: [from, ...next], closed: false });
		} else this.shape([[this.state.at, ...points]], { fill: false, closed: false });
		this.state.at = points.at(-1)!;
	}
	begin(): void {
		this.#path = [];
	}
	end(): void {
		this.#done = this.#path ?? [];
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
	clipPath(mode: ClipMode): void {
		const known = this.#done.filter(({ points }) => points.length > 2);
		this.clip(clipOf(known.length ? joined(known.map(({ points }) => points)) : [], this.state.winding), mode);
		this.#done = [];
	}
	/** Change the clip by a box in the units of the drawing. */
	clipBox(box: readonly number[], mode: ClipMode = 'and'): void {
		this.clip(clipOf(this.placed(box)), mode);
	}
	placed([a, b, c, d]: readonly number[]): Point[] {
		const m = this.matrix();
		return ([[a, b], [c, b], [c, d], [a, d]] as Point[]).map((point) => this.#place(point, m));
	}
	/** Change the clip by a region in device units. */
	clipRegion(boxes: readonly (readonly number[])[], mode: ClipMode): void {
		this.clip(clipOf(joinedBoxes(boxes)), mode);
	}
	clip(next: Clip, mode: ClipMode): void {
		this.state.clip = this.combined(this.state.clip, next, mode);
	}
	/** Join two clips, and count the points of the result. */
	combined(old: Clip, next: Clip, mode: ClipMode): Clip {
		const clip = combined(old, next, mode);
		this.count(1 + sizeOfClip(clip));
		return clip;
	}
	/** A clip in another place. */
	movedClip(clip: Clip, dx: number, dy: number): Clip {
		this.count(sizeOfClip(clip));
		return movedClip(clip, dx, dy);
	}
	/** Move the clip by a distance in the units of the drawing. */
	moveClip(x: number, y: number): void {
		const m = this.matrix();
		const [from, to] = [this.#place([0, 0], m), this.#place([x, y], m)];
		this.state.clip = this.movedClip(this.state.clip, to[0] - from[0], to[1] - from[1]);
	}
	/** Fill a region in the units of the drawing. */
	region(boxes: readonly (readonly number[])[], brush: Fill | undefined, operation = this.state.operation): void {
		const old = this.state;
		this.state = { ...old, brush, operation, winding: false };
		const points = joinedBoxes(boxes);
		if (points.length > 2) this.shape([points], { stroke: false });
		this.state = old;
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
	/** Fill a box with an operation of the brush and the ground. */
	area([a, b, c, d]: readonly number[], brush: Fill, table = 0xf0): void {
		const old = this.state;
		this.state = { ...old, brush, operation: (((table >> 2) & 12) | (table & 3)) + 1 };
		this.unusual ||= usesGround(table);
		this.shape([[[a!, b!], [c!, b!], [c!, d!], [a!, d!]]], { stroke: false });
		this.state = old;
	}
	/** Draw a part of a bitmap, counted from its top left corner, with a raster operation. */
	image(bitmap: Bitmap, part: readonly [number, number, number, number], x: number, y: number, width: number, height: number, table = COPY): void {
		const corners = this.placed([x, y, x + width, y + height]);
		if (!usesSource(table)) return this.area([x, y, x + width, y + height], this.state.brush ?? 'FFFFFF', table);
		const [a, b, , d] = corners as [Point, Point, Point, Point];
		const upright = Math.abs(b[1] - a[1]) < 1e-6 && Math.abs(d[0] - a[0]) < 1e-6 && b[0] >= a[0] && d[1] >= a[1];
		if (table === COPY && upright) {
			this.step((canvas, to) => {
				const [[left, top], [right, bottom]] = [to(a), to(corners[2]!)];
				canvas.image(bitmap, part, left, top, right - left, bottom - top);
			}, { pixels: Math.ceil(bitmap.pixels.length / 3) });
			return;
		}
		const pixels = this.pixels(bitmap);
		if (!pixels) return;
		if (!usesGround(table) && !usesBrush(table)) {
			if (table !== COPY) for (let at = 0; at < pixels.rgba.length; at++) if (at % 4 < 3) pixels.rgba[at] = ~pixels.rgba[at]!;
			return this.quad(pixels, part, [a, b, d]);
		}
		const brush = this.state.brush ?? 'FFFFFF';
		this.unusual ||= usesGround(table);
		// Where nothing is known of the ground, the picture of a mask is shown as it is.
		this.step(
			(canvas, to, _scale, from) => {
				if (usesGround(table) && [0x88, 0xee].includes(table)) canvas.sampled(corners.map(to), samplerOf(pixels, part, [a, b, d], from), MAX_SAMPLED);
			},
			{ operate: (to, _scale, from) => ({ table, area: corners.map(to), brush, source: samplerOf(pixels, part, [a, b, d], from) }) },
		);
	}
	/** Draw a part of a picture in a parallelogram, given by three of its corners in device units: top left, top right and bottom left. */
	quad(pixels: Pixels, part: readonly [number, number, number, number], [a, b, d]: readonly [Point, Point, Point], opacity = 1): void {
		const corners: Point[] = [a, b, [b[0] + d[0] - a[0], b[1] + d[1] - a[1]], d];
		const look = lookAt(pixels);
		const small = (): Bitmap => (look.bitmap ??= bitmapFrom(pixels));
		if (opacity >= 0.996 && look.solid && Math.abs(b[1] - a[1]) < 1e-6 && Math.abs(d[0] - a[0]) < 1e-6 && b[0] >= a[0] && d[1] >= a[1]) {
			const bitmap = small();
			this.step((canvas, to) => {
				const [[left, top], [right, bottom]] = [to(a), to(corners[2]!)];
				canvas.image(bitmap, part, left, top, right - left, bottom - top);
			}, { pixels: bitmap.width * bitmap.height });
			return;
		}
		this.step((canvas, to, _scale, from) => {
			if (canvas.sampled(corners.map(to), samplerOf(pixels, part, [a, b, d], from, opacity), MAX_SAMPLED)) return;
			const [xs, ys] = [corners.map((point) => to(point)[0]), corners.map((point) => to(point)[1])];
			canvas.image(small(), part, Math.min(...xs), Math.min(...ys), Math.max(...xs) - Math.min(...xs), Math.max(...ys) - Math.min(...ys));
		}, { pixels: Math.min(pixels.width * pixels.height, MAX_BITMAP) });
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
		this.step((canvas, to, scale) => {
			const [x, y] = to(placed);
			const radians = (turn * Math.PI) / 180;
			const style: TextStyle = {
				size: Math.max(0.5, size * scale), bold: font.bold, italic: font.italic, underline: font.underline, strikethrough: font.strikethrough, face: font.face || 'Arial', rgb: color,
				align: side === 6 ? 'center' : side === 2 ? 'right' : 'left', ...(Math.abs(turn) > 0.05 ? { angle: turn } : {}), ...(wide ? { width: wide * scale } : {}),
			};
			canvas.text(value, x + Math.sin(radians) * drop * scale, y + Math.cos(radians) * drop * scale, style);
		}, { points: value.length });
		if (align & 1 && advance) this.state.at = [this.state.at[0] + advance, this.state.at[1]];
	}
	select(tool: Tool | undefined): void {
		if (!tool || 'other' in tool) return;
		if ('region' in tool) return this.clipRegion(tool.region, 'replace');
		if ('palette' in tool) {
			this.unusual = true;
			this.state.palette = tool.palette;
			return;
		}
		if ('pen' in tool) this.state.pen = tool.pen;
		else if ('font' in tool) this.state.font = tool.font;
		else this.state.brush = tool.brush;
	}
}
/** Boxes of a region as one outline; those of a region never overlap. */
const joinedBoxes = (boxes: readonly (readonly number[])[]): Point[] => (boxes.length ? joined(boxes.slice(0, 4000).map(([a, b, c, d]): Point[] => [[a!, b!], [c!, b!], [c!, d!], [a!, d!]])) : []);
/** The average colour of what a small square around a place shows of a picture. */
function samplerOf({ width, height, rgba }: Pixels, [px, py, pw, ph]: readonly [number, number, number, number], [a, b, d]: readonly [Point, Point, Point], from: (point: Point) => Point, opacity = 1): NonNullable<Operation['source']> {
	const [ux, uy, vx, vy] = [b[0] - a[0], b[1] - a[1], d[0] - a[0], d[1] - a[1]];
	const area = ux * vy - uy * vx || 1e-9;
	const origin = from([0, 0]);
	const unit = Math.hypot(from([1, 0])[0] - origin[0], from([1, 0])[1] - origin[1]);
	return (x, y, step) => {
		const side = step * unit;
		const count = Math.max(1, Math.min(4, Math.ceil(Math.max((side * Math.abs(pw)) / Math.hypot(ux, uy), (side * Math.abs(ph)) / Math.hypot(vx, vy)) - 0.25)));
		const [ox, oy] = from([x, y]);
		const sums = [0, 0, 0, 0];
		for (let i = 0; i < count * count; i++) {
			const [dx, dy] = [ox - a[0] + (((i % count) + 0.5) / count - 0.5) * side, oy - a[1] + ((Math.floor(i / count) + 0.5) / count - 0.5) * side];
			const [u, v] = [(dx * vy - dy * vx) / area, (dy * ux - dx * uy) / area];
			const [col, row] = [Math.floor(px + Math.max(0, Math.min(0.999999, u)) * pw), Math.floor(py + Math.max(0, Math.min(0.999999, v)) * ph)];
			if (col < 0 || row < 0 || col >= width || row >= height) continue;
			const at = (row * width + col) * 4;
			const share = rgba[at + 3]! / 255;
			for (let k = 0; k < 3; k++) sums[k]! += rgba[at + k]! * share;
			sums[3]! += share;
		}
		const share = sums[3]!;
		return share ? [sums[0]! / share / 255, sums[1]! / share / 255, sums[2]! / share / 255, (share / (count * count)) * opacity] : [0, 0, 0, 0];
	};
}
export function curve(cx: number, cy: number, rx: number, ry: number, from: number, sweep: number): Point[] {
	const steps = Math.max(2, Math.ceil(Math.abs(sweep) / 0.13));
	return Array.from({ length: steps + 1 }, (_, i): Point => {
		const angle = from + (sweep * i) / steps;
		return [cx + Math.cos(angle) * rx, cy + Math.sin(angle) * ry];
	});
}

