/**
 * Enhanced metafiles ([MS-EMF]) as Windows metafiles, for programs that only
 * play those. All places are worked out here, curves become short lines, and
 * a record without a counterpart is an error instead of a hole in the picture.
 *
 * @module utils/emf-to-wmf
 */

import { boxesOf, combineAreas, type AreaChoice, type WorkLimit } from './area-combine.js';
import { sharedArea, type ClipArea } from './clip-figures.js';
import { areaOfLines, linesInside } from './line-area.js';
import { NO_BRUSH, NO_PEN, WmfCanvas, type WmfBox, type WmfBrush, type WmfFigure, type WmfFont, type WmfPen, type WmfPoint } from './wmf-canvas.js';

export class EmfConversionError extends Error {
	override readonly name = 'EmfConversionError';
}
const stop = (what: string): never => {
	throw new EmfConversionError(`The EMF picture ${what}`);
};

const EMR = {
	polyBezier: 2, polygon: 3, polyline: 4, polyBezierTo: 5, polylineTo: 6, polyPolyline: 7, polyPolygon: 8, windowExtent: 9, windowOrigin: 10, viewportExtent: 11, viewportOrigin: 12,
	end: 14, mapMode: 17, backMode: 18, fillMode: 19, operation: 20, textAlign: 22, textColor: 24, backColor: 25, moveTo: 27, excludeClip: 29, clipRect: 30, saveDc: 33, restoreDc: 34,
	world: 35, changeWorld: 36, select: 37, pen: 38, brush: 39, remove: 40, ellipse: 42, rectangle: 43, roundRect: 44, arc: 45, chord: 46, pie: 47, lineTo: 54, arcTo: 55, arcDirection: 57,
	beginPath: 59, endPath: 60, closeFigure: 61, fillPath: 62, strokeAndFillPath: 63, strokePath: 64, flattenPath: 65, clipPath: 67, abortPath: 68, clipRegion: 75, bitBlt: 76, stretchBlt: 77,
	bitsToDevice: 80, stretchBits: 81, font: 82, textOut: 84, polyBezier16: 85, polyPolygon16: 91, monoBrush: 93, bitmapBrush: 94, extendedPen: 95, alphaBlend: 114, gradient: 118,
} as const;
/** Records that change nothing that is seen: origins of patterns, colour management, palettes, comments. */
const SILENT = new Set([1, 13, 16, 21, 23, 48, 49, 50, 51, 52, 58, 70, 98, 99, 100, 101, 104, 109, 110, 111, 112, 113, 115, 121, 122]);
/** Records with 16-bit places follow the ones they repeat in the same order. */
const SHORT = EMR.polyBezier16 - EMR.polyBezier;
const HEADER = 88;
/** Longest side of the result. */
const SIDE = 16000;
const MAX_RECORDS = 1_000_000;
const MAX_POINTS = 2_000_000;
/** Places that are worked out where forms cut each other. */
const MAX_CUTS = 20_000_000;
/** Rows that a form is cut in to limit texts and bitmaps to it, and thinner lines than this stay lines when a form cuts them. */
const [ROWS, THIN] = [256, 20];
/** Steps along the sides of a triangle with three colours. */
const MAX_STEPS = 32;
/** How a new limit goes with the one before, by its number in the file. */
const CHOICES: Readonly<Record<number, AreaChoice>> = { 1: (a, b) => a && b, 2: (a, b) => a || b, 3: (a, b) => a !== b, 4: (a, b) => a && !b };
const EVERYWHERE: WmfBox = { left: -SIDE, top: -SIDE, right: 2 * SIDE, bottom: 2 * SIDE };
const cornersOf = ({ left, top, right, bottom }: WmfBox): WmfPoint[] => [{ x: left, y: top }, { x: right, y: top }, { x: right, y: bottom }, { x: left, y: bottom }];
const CURVE = 16;
const TURN = 64;
const STOCK = 0x80000000;
const PATTERN_COPY = 0x00f00021;
const SOURCE_COPY = 0x00cc0020;
const [OPAQUE, GLYPHS, BOTH_WAYS] = [2, 0x10, 0x2000];
const WINDOWS_1252 = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ';

type Matrix = readonly [number, number, number, number, number, number];
const SAME: Matrix = [1, 0, 0, 1, 0, 0];
/** What `a` does, followed by what `b` does. */
const combine = (a: Matrix, b: Matrix): Matrix => [
	a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3], a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5],
];
type Made = { pen: WmfPen } | { brush: WmfBrush } | { font: WmfFont };
interface State {
	world: Matrix;
	mode: number;
	window: { x: number; y: number; width: number; height: number };
	viewport: { x: number; y: number; width: number; height: number };
	pen: WmfPen;
	brush: WmfBrush;
	font: WmfFont;
	fillMode: number;
	backMode: number;
	backColor: number;
	textColor: number;
	textAlign: number;
	operation: number;
	clip: WmfBox | undefined;
	/** A form that is not a rectangle and limits the drawing, in places of the result. */
	form: ClipArea | undefined;
	at: WmfPoint;
	counterClockwise: boolean;
}
const FONT: WmfFont = { height: -12, escapement: 0, weight: 400, italic: 0, underline: 0, strikeOut: 0, charset: 0, pitch: 0, name: 'Arial' };
const gray = (level: number): WmfBrush => ({ style: 0, color: level * 0x010101, hatch: 0 });
const STOCK_OBJECTS: Readonly<Record<number, Made>> = {
	0: { brush: gray(255) }, 1: { brush: gray(0xc0) }, 2: { brush: gray(0x80) }, 3: { brush: gray(0x40) }, 4: { brush: gray(0) }, 5: { brush: NO_BRUSH }, 18: { brush: gray(255) },
	6: { pen: { style: 0, width: 0, color: 0xffffff } }, 7: { pen: { style: 0, width: 0, color: 0 } }, 8: { pen: NO_PEN }, 19: { pen: { style: 0, width: 0, color: 0 } },
};

class Converter {
	readonly #data: Uint8Array;
	readonly #view: DataView;
	readonly #canvas: WmfCanvas;
	/** From places on the device to places in the result. */
	readonly #fit: Matrix;
	readonly #objects = new Map<number, Made>();
	readonly #saved: State[] = [];
	#state: State;
	#path: { points: WmfPoint[]; closed: boolean }[] | undefined;
	#open = false;
	#points = 0;
	#cuts = 0;
	#drawn = false;
	#start = 0;
	#size = 0;

	constructor(data: Uint8Array) {
		this.#data = data;
		this.#view = new DataView(data.buffer, data.byteOffset, data.byteLength);
		const long = (at: number): number => this.#view.getInt32(at, true);
		const [device, metric] = [{ x: long(72), y: long(76) }, { x: long(80), y: long(84) }];
		if (device.x <= 0 || device.y <= 0 || metric.x <= 0 || metric.y <= 0) stop('is damaged');
		const [across, down] = [device.x / metric.x / 100, device.y / metric.y / 100];
		const [left, top, right, bottom] = [long(24) * across, long(28) * down, long(32) * across, long(36) * down];
		if (right <= left || bottom <= top) stop('has no size');
		const scale = SIDE / Math.max(right - left, bottom - top);
		this.#fit = [scale, 0, 0, scale, -left * scale, -top * scale];
		this.#canvas = new WmfCanvas(Math.max(1, Math.round((right - left) * scale)), Math.max(1, Math.round((bottom - top) * scale)));
		const unit = { x: 0, y: 0, width: 1, height: 1 };
		this.#state = {
			world: SAME, mode: 1, window: unit, viewport: unit, pen: { style: 0, width: 0, color: 0 }, brush: gray(255), font: FONT, fillMode: 1, backMode: 2, backColor: 0xffffff,
			textColor: 0, textAlign: 0, operation: 13, clip: undefined, form: undefined, at: { x: 0, y: 0 }, counterClockwise: true,
		};
	}
	convert(): Uint8Array {
		let at = 0;
		for (let count = 0; ; count++) {
			if (at + 8 > this.#data.length || count > MAX_RECORDS) stop('is damaged');
			const [type, size] = [this.#view.getUint32(at, true), this.#view.getUint32(at + 4, true)];
			if (size < 8 || size % 4 || at + size > this.#data.length) stop('is damaged');
			[this.#start, this.#size] = [at + 8, size - 8];
			if (type === EMR.end) break;
			this.#play(type);
			at += size;
		}
		if (!this.#drawn) stop('draws nothing without its EMF+ part');
		return this.#canvas.encode();
	}
	#int(at: number): number {
		if (at < 0 || at + 4 > this.#size) stop('is damaged');
		return this.#view.getInt32(this.#start + at, true);
	}
	#uint(at: number): number {
		return this.#int(at) >>> 0;
	}
	#float(at: number): number {
		this.#int(at);
		const value = this.#view.getFloat32(this.#start + at, true);
		return Number.isFinite(value) ? value : stop('is damaged');
	}
	/** Part of the record; places inside a record count from its first byte. */
	#part(offset: number, size: number): Uint8Array {
		if (offset < 8 || offset - 8 + size > this.#size) stop('is damaged');
		return this.#data.subarray(this.#start + offset - 8, this.#start + offset - 8 + size);
	}
	#matrix(at: number): Matrix {
		return [0, 4, 8, 12, 16, 20].map((step) => this.#float(at + step)) as unknown as Matrix;
	}
	get #shown(): Matrix {
		const { world, mode, window, viewport } = this.#state;
		if (mode !== 7 && mode !== 8) return mode === 1 ? combine(combine(world, [1, 0, 0, 1, viewport.x - window.x, viewport.y - window.y]), this.#fit) : stop('uses a map mode that is not supported');
		if (!window.width || !window.height) stop('is damaged');
		let [across, down] = [viewport.width / window.width, viewport.height / window.height];
		if (mode === 7) {
			const scale = Math.min(Math.abs(across), Math.abs(down));
			[across, down] = [Math.sign(across) * scale, Math.sign(down) * scale];
		}
		return combine(combine(world, [across, 0, 0, down, viewport.x - window.x * across, viewport.y - window.y * down]), this.#fit);
	}
	#mapped({ x, y }: WmfPoint): WmfPoint {
		const [a, b, c, d, e, f] = this.#shown;
		return { x: x * a + y * c + e, y: x * b + y * d + f };
	}
	/** A length in both directions, for pens and letters. */
	#scale(): number {
		const [a, b, c, d] = this.#shown;
		return Math.sqrt(Math.abs(a * d - b * c));
	}
	#list(at: number, count: number, short: boolean): WmfPoint[] {
		const step = short ? 4 : 8;
		if ((this.#points += count) > MAX_POINTS || at + count * step > this.#size) stop('is damaged or too large');
		const place = (i: number): number => this.#start + at + i * step;
		return Array.from({ length: count }, (_, i) => (short ? { x: this.#view.getInt16(place(i), true), y: this.#view.getInt16(place(i) + 2, true) } : { x: this.#view.getInt32(place(i), true), y: this.#view.getInt32(place(i) + 4, true) }));
	}
	#curve(points: readonly WmfPoint[]): WmfPoint[] {
		if (points.length % 3 !== 1) stop('is damaged');
		if ((this.#points += (points.length / 3) * CURVE) > MAX_POINTS) stop('is too large');
		const all = [points[0]!];
		for (let i = 0; i + 3 < points.length; i += 3) {
			const four = [0, 1, 2, 3].map((k) => points[i + k]!);
			for (let step = 1; step <= CURVE; step++) {
				const t = step / CURVE;
				const parts = [(1 - t) ** 3, 3 * t * (1 - t) ** 2, 3 * t ** 2 * (1 - t), t ** 3];
				all.push({ x: parts.reduce((sum, part, k) => sum + part * four[k]!.x, 0), y: parts.reduce((sum, part, k) => sum + part * four[k]!.y, 0) });
			}
		}
		return all;
	}
	#draw(figures: readonly WmfFigure[], fill: boolean, line = true): void {
		const mapped = figures.map(({ points, closed }) => ({ closed, points: points.map((point) => this.#mapped(point)) }));
		if (this.#path) this.#path.push(...mapped.map(({ points, closed }) => ({ points, closed })));
		else this.#paint(mapped, fill, line);
	}
	#sides({ left, top, right, bottom }: WmfBox): WmfFigure {
		return { closed: true, points: [{ x: left, y: top }, { x: right, y: top }, { x: right, y: bottom }, { x: left, y: bottom }].map((point) => this.#mapped(point)) };
	}
	#paint(figures: readonly WmfFigure[], fill: boolean, line: boolean, own?: WmfBrush): void {
		const { pen, brush, fillMode, backMode, backColor, operation } = this.#state;
		this.#canvas.operation(operation);
		this.#canvas.background(backMode === 2, backColor);
		const [filled, lined] = [own ?? (fill ? brush : NO_BRUSH), line ? { ...pen, width: pen.width * this.#scale() } : NO_PEN];
		this.#drawn = true;
		if (!this.#state.form) return this.#canvas.paint(figures, lined, filled, fillMode === 2);
		const { form } = this.#state;
		const show = (area: ClipArea, colored: WmfBrush): void => {
			const shared = this.#shared(area, form);
			if (shared.figures.length) this.#canvas.paint(shared.figures.map((points) => ({ points, closed: true })), NO_PEN, colored, shared.winding);
		};
		if ('bitmap' in filled || filled.style !== 1) show({ figures: figures.map(({ points }) => points), winding: fillMode === 2 }, filled);
		if (lined.style === NO_PEN.style) return;
		// Windows draws broken lines only one pixel wide, so wider ones are areas.
		if (lined.width >= THIN) return show(areaOfLines(figures, lined.width), { style: 0, color: lined.color, hatch: 0 });
		const parts = linesInside(figures, form, this.#work) ?? stop('is too large');
		if (parts.length) this.#canvas.paint(parts, lined, NO_BRUSH, false);
	}
	/** Windows metafiles are cut out by rectangles only, so areas are cut here. */
	#shared(a: ClipArea, b: ClipArea): ClipArea {
		const count = ({ figures }: ClipArea): number => figures.reduce((sum, { length }) => sum + length, 0);
		if ((this.#cuts += count(a) * count(b)) > MAX_CUTS) stop('is too large');
		return sharedArea(a, b) ?? this.#combined(a, b, 1);
	}
	readonly #work: WorkLimit = { take: (amount) => (this.#cuts += amount) <= MAX_CUTS };
	#combined(a: ClipArea, b: ClipArea, mode: number): ClipArea {
		return combineAreas(a, b, CHOICES[mode]!, this.#work) ?? stop('is too large');
	}
	/** Draw something that cannot be cut once for every rectangle of the form. */
	#inForm(bounds: WmfBox, draw: (box?: WmfBox) => void): void {
		const { clip, form } = this.#state;
		this.#drawn = true;
		if (!form) return draw();
		const limits = clip ? { left: Math.max(clip.left, bounds.left), top: Math.max(clip.top, bounds.top), right: Math.min(clip.right, bounds.right), bottom: Math.min(clip.bottom, bounds.bottom) } : bounds;
		for (const box of boxesOf(form, limits, SIDE / ROWS, this.#work) ?? stop('is too large')) {
			this.#canvas.clip(box);
			draw(box);
			if ((this.#points += 100) > MAX_POINTS) stop('is too large');
		}
		this.#canvas.clip(clip);
	}
	/** Colours that change along one side of a rectangle: every step covers all that follow. */
	#gradient(): void {
		const [vertices, count, mode] = [this.#uint(16), this.#uint(20), this.#uint(24)];
		if (mode > 2 || vertices > this.#size || count > this.#size || 28 + vertices * 16 + count * (mode === 2 ? 12 : 8) > this.#size) stop('is damaged');
		const vertex = (at: number): { x: number; y: number; color: number[] } => {
			const index = this.#uint(at);
			if (index >= vertices) stop('is damaged');
			const start = 28 + index * 16;
			return { x: this.#int(start), y: this.#int(start + 4), color: [8, 10, 12].map((step) => this.#view.getUint16(this.#start + start + step, true) / 257) };
		};
		if (mode === 2) {
			for (let i = 0; i < count; i++) this.#triangle([0, 4, 8].map((step) => vertex(28 + vertices * 16 + i * 12 + step)));
			return;
		}
		for (let i = 0; i < count; i++) {
			const pair = [vertex(28 + vertices * 16 + i * 8), vertex(32 + vertices * 16 + i * 8)] as const;
			const [from, to] = (mode ? pair[0].y <= pair[1].y : pair[0].x <= pair[1].x) ? pair : [pair[1], pair[0]];
			const steps = Math.max(1, Math.ceil(Math.max(...from.color.map((value, k) => Math.abs(value - to.color[k]!)))));
			for (let step = 0; step < steps; step++) {
				const share = step / steps;
				const [left, top] = mode ? [from.x, from.y + (to.y - from.y) * share] : [from.x + (to.x - from.x) * share, from.y];
				const [red, green, blue] = from.color.map((value, k) => Math.round(value + (to.color[k]! - value) * ((step + 0.5) / steps))) as [number, number, number];
				if ((this.#points += 4) > MAX_POINTS) stop('is too large');
				this.#paint([this.#sides({ left, top, right: to.x, bottom: to.y })], true, false, { style: 0, color: red | (green << 8) | (blue << 16), hatch: 0 });
			}
		}
	}
	/** Colours between three places, as small triangles of one colour each. */
	#triangle(corners: readonly { readonly x: number; readonly y: number; readonly color: readonly number[] }[]): void {
		const most = Math.max(...[0, 1, 2].map((k) => Math.max(...corners.map(({ color }) => color[k]!)) - Math.min(...corners.map(({ color }) => color[k]!))));
		const steps = Math.min(MAX_STEPS, Math.max(1, Math.ceil(most / 6)));
		const mix = (read: (corner: (typeof corners)[number]) => number, [a, b]: readonly [number, number]): number => (read(corners[0]!) * (steps - a - b) + read(corners[1]!) * a + read(corners[2]!) * b) / steps;
		for (let a = 0; a < steps; a++)
			for (let b = 0; a + b < steps; b++)
				for (const places of [[[a, b], [a + 1, b], [a, b + 1]], ...(a + b + 1 < steps ? [[[a + 1, b], [a + 1, b + 1], [a, b + 1]]] : [])] as unknown as (readonly [number, number])[][]) {
					if ((this.#points += 3) > MAX_POINTS) stop('is too large');
					const middle = [(places[0]![0] + places[1]![0] + places[2]![0]) / 3, (places[0]![1] + places[1]![1] + places[2]![1]) / 3] as const;
					// Steps of 4 keep the number of brushes low.
					const [red, green, blue] = [0, 1, 2].map((k) => Math.min(255, Math.round(mix(({ color }) => color[k]!, middle) / 4) * 4)) as [number, number, number];
					this.#paint([{ closed: true, points: places.map((place) => this.#mapped({ x: mix(({ x }) => x, place), y: mix(({ y }) => y, place) })) }], true, false, { style: 0, color: red | (green << 8) | (blue << 16), hatch: 0 });
				}
	}
	/** Lines that go on from the current place. In a path they belong to the figure that is open. */
	#continue(points: readonly WmfPoint[]): void {
		const last = points.at(-1);
		if (!last) return;
		const from = this.#state.at;
		this.#state.at = last;
		if (!this.#path) return this.#paint([{ closed: false, points: [from, ...points].map((point) => this.#mapped(point)) }], false, true);
		if (!this.#open) this.#path.push({ points: [this.#mapped(from)], closed: false });
		this.#open = true;
		const { points: known } = this.#path.at(-1)!;
		for (const point of points) known.push(this.#mapped(point));
	}
	#poly(type: number, short: boolean): void {
		const several = type === EMR.polyPolyline || type === EMR.polyPolygon;
		if (!several) {
			const points = this.#list(20, this.#uint(16), short);
			if (type === EMR.polyBezierTo) return this.#continue(this.#curve([this.#state.at, ...points]).slice(1));
			if (type === EMR.polylineTo) return this.#continue(points);
			return this.#draw([{ points: type === EMR.polyBezier ? this.#curve(points) : points, closed: type === EMR.polygon }], type === EMR.polygon);
		}
		const count = this.#uint(16);
		if (count * 4 > this.#size) stop('is damaged');
		let at = 24 + count * 4;
		const figures = Array.from({ length: count }, (_, i) => {
			const length = this.#uint(24 + i * 4);
			const points = this.#list(at, length, short);
			at += length * (short ? 4 : 8);
			return { points, closed: type === EMR.polyPolygon };
		});
		this.#draw(figures, type === EMR.polyPolygon);
	}
	#box(at: number): WmfBox {
		return { left: this.#int(at), top: this.#int(at + 4), right: this.#int(at + 8), bottom: this.#int(at + 12) };
	}
	#round({ left, top, right, bottom }: WmfBox, from = 0, sweep = 2 * Math.PI): WmfPoint[] {
		const steps = Math.max(2, Math.ceil((Math.abs(sweep) / (2 * Math.PI)) * TURN));
		const [x, y, across, down] = [(left + right) / 2, (top + bottom) / 2, (right - left) / 2, (bottom - top) / 2];
		return Array.from({ length: steps + 1 }, (_, i) => ({ x: x + across * Math.cos(from + (sweep * i) / steps), y: y + down * Math.sin(from + (sweep * i) / steps) }));
	}
	#arc(type: number): void {
		const box = this.#box(0);
		const [x, y, across, down] = [(box.left + box.right) / 2, (box.top + box.bottom) / 2, (box.right - box.left) / 2 || 1, (box.bottom - box.top) / 2 || 1];
		const angle = (at: number): number => Math.atan2((this.#int(at + 4) - y) / down, (this.#int(at) - x) / across);
		const [from, to] = [angle(16), angle(24)];
		const full = 2 * Math.PI;
		const turn = (((to - from) % full) + full) % full;
		// Angles grow clockwise here, because places grow downwards.
		const sweep = this.#state.counterClockwise ? turn - full || -full : turn || full;
		const points = this.#round(box, from, sweep);
		if (type === EMR.arcTo) return this.#continue(points);
		if (type === EMR.pie) points.push({ x, y });
		this.#draw([{ points, closed: type !== EMR.arc }], type !== EMR.arc);
	}
	#roundRect(): void {
		const box = this.#box(0);
		const [across, down] = [Math.min(this.#int(16), box.right - box.left), Math.min(this.#int(20), box.bottom - box.top)];
		const corner = (left: number, top: number, from: number): WmfPoint[] => this.#round({ left, top, right: left + across, bottom: top + down }, from, Math.PI / 2);
		const points = [...corner(box.right - across, box.bottom - down, 0), ...corner(box.left, box.bottom - down, Math.PI / 2), ...corner(box.left, box.top, Math.PI), ...corner(box.right - across, box.top, 1.5 * Math.PI)];
		this.#draw([{ points, closed: true }], true);
	}
	/** Rectangles limit the drawing in the result as well; any other form is kept to cut areas with. */
	#clip(figures: readonly (readonly WmfPoint[])[], mode = 1, winding = this.#state.fillMode === 2): void {
		if (mode === 5) {
			this.#state.clip = this.#state.form = undefined;
			this.#canvas.clip(undefined);
		} else if (mode !== 1) {
			if (!CHOICES[mode]) stop('is damaged');
			const { clip = EVERYWHERE, form } = this.#state;
			const now: ClipArea = { figures: [cornersOf(clip)], winding: true };
			this.#state.form = this.#combined(form ? this.#shared(form, now) : now, { figures, winding }, mode);
			this.#state.clip = undefined;
			return this.#canvas.clip(undefined);
		}
		const points = figures[0] ?? [];
		const [xs, ys] = [points.map((point) => point.x), points.map((point) => point.y)];
		if (!points.length) stop('is cut out in a way that is not supported');
		if (figures.length > 1 || points.some((point) => ![Math.min(...xs), Math.max(...xs)].some((x) => Math.abs(point.x - x) < 1) || ![Math.min(...ys), Math.max(...ys)].some((y) => Math.abs(point.y - y) < 1))) {
			const form = { figures, winding };
			this.#state.form = this.#state.form ? this.#shared(form, this.#state.form) : form;
			return;
		}
		const box = { left: Math.min(...xs), top: Math.min(...ys), right: Math.max(...xs), bottom: Math.max(...ys) };
		const old = this.#state.clip;
		this.#state.clip = old ? { left: Math.max(old.left, box.left), top: Math.max(old.top, box.top), right: Math.min(old.right, box.right), bottom: Math.min(old.bottom, box.bottom) } : box;
		this.#canvas.clip(this.#state.clip);
	}
	#clipTo(size: number, mode: number): void {
		if (!size) {
			if (mode !== 5) stop('is cut out in a way that is not supported');
			this.#state.clip = this.#state.form = undefined;
			return this.#canvas.clip(undefined);
		}
		// A region: a header of 32 bytes, then rectangles in places on the device.
		const count = this.#uint(16);
		const start = 8 + this.#uint(8);
		if (count > this.#size / 16 || (this.#points += count * 4) > MAX_POINTS) stop('is damaged');
		const [a, , , d, e, f] = this.#fit;
		this.#clip(Array.from({ length: count }, (_, i) => cornersOf(this.#box(start + i * 16)).map(({ x, y }) => ({ x: x * a + e, y: y * d + f }))), mode, true);
	}
	/** Header, colours and pixels of a bitmap in one piece. */
	#dib(at: number): Uint8Array {
		const [header, headerSize, bits, bitsSize] = [0, 4, 8, 12].map((step) => this.#uint(at + step)) as [number, number, number, number];
		const [head, pixels] = [this.#part(header, headerSize), this.#part(bits, bitsSize)];
		if (head.length < 40) stop('has a damaged bitmap');
		const all = new Uint8Array(head.length + pixels.length);
		all.set(head);
		all.set(pixels, head.length);
		return all;
	}
	#image(target: WmfBox, source: { x: number; y: number; width: number; height: number }, stored: Uint8Array, usage: number, operation: number): void {
		const bitmap = inFullColor(stored);
		const [a, b, c, d] = this.#shown;
		if (Math.abs(b) + Math.abs(c) > 1e-3 * (Math.abs(a) + Math.abs(d))) stop('has a turned bitmap');
		const [from, to] = [this.#mapped({ x: target.left, y: target.top }), this.#mapped({ x: target.right, y: target.bottom })];
		const place = { x: from.x, y: from.y, width: to.x - from.x, height: to.y - from.y };
		const bounds = { left: Math.min(from.x, to.x), top: Math.min(from.y, to.y), right: Math.max(from.x, to.x), bottom: Math.max(from.y, to.y) };
		this.#inForm(bounds, (box) => {
			const part = box && rowsOf(bitmap, source, place, box, usage);
			this.#canvas.bitmap(part?.place ?? place, part?.source ?? source, part?.bitmap ?? bitmap, usage, operation);
			if ((this.#points += (part?.bitmap ?? bitmap).length / 8) > MAX_POINTS && box) stop('is too large');
		});
	}
	#target(at: number, size = at + 8): WmfBox {
		const [x, y] = [this.#int(at), this.#int(at + 4)];
		return { left: x, top: y, right: x + this.#int(size), bottom: y + this.#int(size + 4) };
	}
	/** Bitmaps that are copied with an operation; without a bitmap the brush paints. */
	#blt(type: number): void {
		const target = this.#target(16);
		const operation = this.#uint(32);
		if (!this.#uint(80)) {
			if (operation === PATTERN_COPY) this.#paint([this.#sides(target)], true, false);
			else if (operation !== 0x00aa0029) stop('paints in a way that is not supported');
			return;
		}
		const bitmap = this.#dib(76);
		const width = type === EMR.bitBlt ? target.right - target.left : this.#int(92);
		const height = type === EMR.bitBlt ? target.bottom - target.top : this.#int(96);
		// Rows count from the top here and from the bottom in the result.
		const rows = Math.abs(new DataView(bitmap.buffer, bitmap.byteOffset, bitmap.byteLength).getInt32(8, true));
		const source = { x: this.#int(36), y: rows - this.#int(40) - height, width, height };
		if (type !== EMR.alphaBlend) return this.#image(target, source, bitmap, this.#uint(72), operation);
		this.#image(target, source, onWhite(bitmap, (operation >>> 16) & 255, operation >>> 24 === 1), 0, SOURCE_COPY);
	}
	#text(): void {
		const { font, textColor, textAlign, backMode, backColor } = this.#state;
		const [count, offset, options, spaces] = [this.#uint(36), this.#uint(40), this.#uint(44), this.#uint(64)];
		if (options & OPAQUE) this.#paint([this.#sides(this.#box(48))], false, false, { style: 0, color: backColor, hatch: 0 });
		if (!count) return;
		if (options & (GLYPHS | BOTH_WAYS) || textAlign & 1) stop('has text without letters or a place');
		if (count > this.#size) stop('is damaged');
		const letters = this.#part(offset, count * 2);
		const codes = Array.from({ length: count }, (_, i) => letters[i * 2]! | (letters[i * 2 + 1]! << 8));
		const symbols = font.charset === 2;
		const text = Uint8Array.from(codes, (code) => {
			const old = code < 0x80 || (code > 0x9f && code < 0x100) ? code : 0x80 + WINDOWS_1252.indexOf(String.fromCharCode(code));
			return symbols && code >= 0xf000 && code <= 0xf0ff ? code & 255 : old >= 0x80 || code < 0x80 ? old : stop('has letters outside the Western alphabet');
		});
		const [a, b, c, d] = this.#shown;
		if (Math.abs(a * c + b * d) > 1e-3 * (a * a + b * b + c * c + d * d) || a * d - b * c < 0) stop('has slanted or mirrored text');
		const scale = this.#scale();
		const across = Math.hypot(a, b);
		// Without a list of widths, the letters have those of the font. A Windows metafile leaves the list out as well.
		if (!spaces && Math.abs(across - Math.hypot(c, d)) > 0.01 * across) stop('has stretched text without the widths of its letters');
		const list = spaces ? this.#part(spaces, count * 4) : new Uint8Array(0);
		const view = new DataView(list.buffer, list.byteOffset, list.byteLength);
		const advances = spaces ? codes.map((_, i) => view.getInt32(i * 4, true) * across) : [];
		const turn = Math.round(((-Math.atan2(b, a) * 180) / Math.PI) * 10);
		const turned = { ...font, height: font.height * scale, escapement: (((font.escapement + turn) % 3600) + 3600) % 3600 };
		this.#canvas.background(backMode === 2, backColor);
		const at = this.#mapped({ x: this.#int(28), y: this.#int(32) });
		this.#inForm(EVERYWHERE, () => {
			this.#canvas.background(backMode === 2, backColor);
			this.#canvas.text(at, text, advances, turned, textColor, textAlign);
		});
	}
	#font(): Made {
		const byte = (at: number): number => this.#part(at + 8, 1)[0]!;
		const name = this.#part(12 + 28, 64);
		const letters = Array.from({ length: 32 }, (_, i) => name[i * 2]! | (name[i * 2 + 1]! << 8));
		const end = letters.indexOf(0);
		return {
			font: {
				height: this.#int(4), escapement: this.#int(12), weight: this.#int(20), italic: byte(24), underline: byte(25), strikeOut: byte(26), charset: byte(27), pitch: byte(31),
				name: String.fromCharCode(...(end < 0 ? letters : letters.slice(0, end))),
			},
		};
	}
	/** Pens with a style of their own are drawn with the nearest one that every version has. */
	#pen(style: number, width: number, color: number): Made {
		const kind = style & 15;
		return { pen: { style: kind === 6 ? 6 : kind > 6 ? (kind === 7 ? 1 : 0) : kind, width, color: color & 0xffffff } };
	}
	#select(id: number): void {
		const made = id >= STOCK ? (STOCK_OBJECTS[id - STOCK] ?? { font: FONT }) : this.#objects.get(id);
		if (made) Object.assign(this.#state, made);
	}
	#restore(level: number): void {
		const index = level < 0 ? this.#saved.length + level : level - 1;
		const state = this.#saved[index];
		if (!state) return stop('is damaged');
		const { clip } = this.#state;
		this.#saved.length = index;
		this.#state = state;
		if (clip !== state.clip) this.#canvas.clip(state.clip);
	}
	#finishPath(fill: boolean, line: boolean): void {
		const figures = this.#path ?? [];
		this.#path = undefined;
		this.#open = false;
		if (figures.length) this.#paint(figures, fill, line);
	}
	/** The path stays after it ends, until something is done with it. */
	#ended: { points: WmfPoint[]; closed: boolean }[] | undefined;
	#play(type: number): void {
		const state = this.#state;
		const place = (): WmfPoint => ({ x: this.#int(0), y: this.#int(4) });
		if (type >= EMR.polyBezier16 && type <= EMR.polyPolygon16) return this.#poly(type - SHORT, true);
		if (type >= EMR.polyBezier && type <= EMR.polyPolygon) return this.#poly(type, false);
		if (SILENT.has(type)) return;
		switch (type) {
			case EMR.windowExtent: case EMR.viewportExtent: {
				const size = { width: this.#int(0), height: this.#int(4) };
				if (type === EMR.windowExtent) state.window = { ...state.window, ...size };
				else state.viewport = { ...state.viewport, ...size };
				return;
			}
			case EMR.windowOrigin: state.window = { ...state.window, ...place() }; return;
			case EMR.viewportOrigin: state.viewport = { ...state.viewport, ...place() }; return;
			case EMR.mapMode: state.mode = this.#uint(0); return;
			case EMR.backMode: state.backMode = this.#uint(0); return;
			case EMR.fillMode: state.fillMode = this.#uint(0); return;
			case EMR.operation: state.operation = this.#uint(0); return;
			case EMR.textAlign: state.textAlign = this.#uint(0); return;
			case EMR.textColor: state.textColor = this.#uint(0) & 0xffffff; return;
			case EMR.backColor: state.backColor = this.#uint(0) & 0xffffff; return;
			case EMR.arcDirection: state.counterClockwise = this.#uint(0) !== 2; return;
			case EMR.moveTo: state.at = place(); this.#open = false; return;
			case EMR.lineTo: return this.#continue([place()]);
			case EMR.saveDc: if (this.#saved.length > 1000) stop('is damaged'); this.#saved.push({ ...state }); return;
			case EMR.restoreDc: return this.#restore(this.#int(0));
			case EMR.world: state.world = this.#matrix(0); return;
			case EMR.changeWorld: {
				const mode = this.#uint(24);
				const change = mode === 1 ? SAME : this.#matrix(0);
				state.world = mode === 2 ? combine(change, state.world) : mode === 3 ? combine(state.world, change) : change;
				return;
			}
			case EMR.select: return this.#select(this.#uint(0));
			case EMR.pen: this.#objects.set(this.#uint(0), this.#pen(this.#uint(4), this.#int(8), this.#uint(16))); return;
			case EMR.extendedPen: this.#objects.set(this.#uint(0), this.#pen(this.#uint(28) === 1 ? NO_PEN.style : this.#uint(20), this.#uint(20) & 0x10000 ? this.#uint(24) : 0, this.#uint(32))); return;
			case EMR.brush: this.#objects.set(this.#uint(0), { brush: { style: this.#uint(4), color: this.#uint(8) & 0xffffff, hatch: this.#uint(12) } }); return;
			case EMR.monoBrush: case EMR.bitmapBrush: this.#objects.set(this.#uint(0), { brush: { usage: this.#uint(4), bitmap: this.#dib(8) } }); return;
			case EMR.font: this.#objects.set(this.#uint(0), this.#font()); return;
			case EMR.remove: this.#objects.delete(this.#uint(0)); return;
			case EMR.ellipse: return this.#draw([{ points: this.#round(this.#box(0)).slice(1), closed: true }], true);
			case EMR.rectangle: {
				const { left, top, right, bottom } = this.#box(0);
				return this.#draw([{ points: [{ x: left, y: top }, { x: right, y: top }, { x: right, y: bottom }, { x: left, y: bottom }], closed: true }], true);
			}
			case EMR.roundRect: return this.#roundRect();
			case EMR.arc: case EMR.chord: case EMR.pie: case EMR.arcTo: return this.#arc(type);
			case EMR.beginPath: this.#path = []; this.#open = false; return;
			case EMR.endPath: this.#ended = this.#path; this.#path = undefined; return;
			case EMR.abortPath: this.#path = this.#ended = undefined; return;
			case EMR.closeFigure: if (this.#path?.length) this.#path.at(-1)!.closed = true; this.#open = false; return;
			case EMR.flattenPath: return;
			case EMR.fillPath: case EMR.strokePath: case EMR.strokeAndFillPath:
				this.#path = this.#ended;
				this.#ended = undefined;
				return this.#finishPath(type !== EMR.strokePath, type !== EMR.fillPath);
			case EMR.clipPath: {
				const mode = this.#uint(0);
				const figures = (this.#ended ?? []).map(({ points }) => points).filter(({ length }) => length > 1);
				this.#ended = undefined;
				return this.#clip(figures, mode);
			}
			case EMR.excludeClip: return this.#clip([this.#sides(this.#box(0)).points], 4);
			case EMR.clipRect: return this.#clip([this.#sides(this.#box(0)).points]);
			case EMR.clipRegion: return this.#clipTo(this.#uint(0), this.#uint(4));
			case EMR.gradient: return this.#gradient();
			case EMR.bitBlt: case EMR.stretchBlt: case EMR.alphaBlend: return this.#blt(type);
			case EMR.stretchBits: {
				const source = { x: this.#int(24), y: this.#int(28), width: this.#int(32), height: this.#int(36) };
				return this.#image(this.#target(16, 64), source, this.#dib(40), this.#uint(56), this.#uint(60));
			}
			case EMR.bitsToDevice: {
				const source = { x: this.#int(24), y: this.#int(28), width: this.#int(32), height: this.#int(36) };
				return this.#image(this.#target(16, 32), source, this.#dib(40), this.#uint(56), SOURCE_COPY);
			}
			case EMR.textOut: return this.#text();
			default: return stop(`has a drawing record of kind ${type} that is not supported`);
		}
	}
}
/** The rows of a bitmap that a box shows, so that every box holds only its own. Packed bitmaps stay whole. */
function rowsOf(bitmap: Uint8Array, source: { x: number; y: number; width: number; height: number }, place: { x: number; y: number; width: number; height: number }, box: WmfBox, usage: number): { bitmap: Uint8Array; source: typeof source; place: typeof place } | undefined {
	const view = new DataView(bitmap.buffer, bitmap.byteOffset, bitmap.byteLength);
	const [header, width, rows, depth, packing] = [view.getUint32(0, true), view.getInt32(4, true), view.getInt32(8, true), view.getUint16(14, true), view.getUint32(16, true)];
	const stride = Math.ceil((width * depth) / 32) * 4;
	const colors = view.getUint32(32, true) || (depth <= 8 ? 1 << depth : 0);
	const pixels = header + colors * (usage ? 2 : 4) + (packing === 3 && header === 40 ? 12 : 0);
	if ((packing !== 0 && packing !== 3) || width <= 0 || !rows || source.height <= 0 || !place.height || pixels + stride * Math.abs(rows) > bitmap.length) return undefined;
	if (rows < 0 && (source.y || source.height !== -rows)) return undefined;
	// Rows of the source count from the bottom.
	const at = (y: number): number => source.y + source.height * (1 - (y - place.y) / place.height);
	const [low, high] = [at(box.top), at(box.bottom)].sort((a, b) => a - b) as [number, number];
	const [from, to] = [Math.max(source.y, Math.floor(low)), Math.min(source.y + source.height, Math.ceil(high))];
	if (to <= from || from < 0 || to > Math.abs(rows)) return undefined;
	const next = new Uint8Array(pixels + (to - from) * stride);
	next.set(bitmap.subarray(0, pixels));
	const first = rows > 0 ? from : -rows - to;
	next.set(bitmap.subarray(pixels + first * stride, pixels + (first + to - from) * stride), pixels);
	const head = new DataView(next.buffer);
	head.setInt32(8, Math.sign(rows) * (to - from), true);
	head.setUint32(20, (to - from) * stride, true);
	const line = (row: number): number => place.y + place.height * (1 - (row - source.y) / source.height);
	return { bitmap: next, source: { ...source, y: 0, height: to - from }, place: { ...place, y: line(to), height: line(from) - line(to) } };
}
/** Windows' newer drawing library (GDI+) leaves out bitmaps of 16 bits a pixel in these files, so they get 24. */
function inFullColor(bitmap: Uint8Array): Uint8Array {
	const view = new DataView(bitmap.buffer, bitmap.byteOffset, bitmap.byteLength);
	const [header, width, rows, depth, packing] = [view.getUint32(0, true), view.getInt32(4, true), Math.abs(view.getInt32(8, true)), view.getUint16(14, true), view.getUint32(16, true)];
	const [from, to] = [Math.ceil((width * 16) / 32) * 4, Math.ceil((width * 24) / 32) * 4];
	const masked = packing === 3;
	const start = header + (masked && header === 40 ? 12 : 0) + view.getUint32(32, true) * 4;
	if (depth !== 16 || header < 40 || (packing !== 0 && !masked) || width <= 0 || start + from * rows > bitmap.length) return bitmap;
	const masks = masked ? [48, 44, 40].map((at) => view.getUint32(at, true)) : [0x1f, 0x3e0, 0x7c00];
	const next = new Uint8Array(40 + to * rows);
	next.set(bitmap.subarray(0, 40));
	const head = new DataView(next.buffer);
	head.setUint32(0, 40, true);
	head.setUint16(14, 24, true);
	[16, 20, 32, 36].forEach((at) => head.setUint32(at, at === 20 ? to * rows : 0, true));
	for (let y = 0; y < rows; y++)
		for (let x = 0; x < width; x++) {
			const value = view.getUint16(start + y * from + x * 2, true);
			masks.forEach((mask, i) => (next[40 + y * to + x * 3 + i] = mask ? Math.round((((value & mask) >>> 0) / mask) * 255) : 0));
		}
	return next;
}
/** A bitmap whose pixels are more or less transparent, as it looks on white. */
function onWhite(bitmap: Uint8Array, all: number, own: boolean): Uint8Array {
	const view = new DataView(bitmap.buffer, bitmap.byteOffset, bitmap.byteLength);
	const [header, width, height, depth] = [view.getUint32(0, true), view.getInt32(4, true), Math.abs(view.getInt32(8, true)), view.getUint16(14, true)];
	if (depth !== 32) return all === 255 ? bitmap : stop('has a transparent bitmap that is not supported');
	const start = header + (view.getUint32(16, true) === 3 && header === 40 ? 12 : 0);
	if (header < 40 || width <= 0 || start + width * height * 4 > bitmap.length) stop('has a damaged bitmap');
	const next = new Uint8Array(bitmap);
	for (let at = start; at < start + width * height * 4; at += 4) {
		const share = all / 255;
		const alpha = own ? (bitmap[at + 3]! / 255) * share : share;
		// Pixels with a transparency of their own are stored already multiplied by it.
		for (let i = 0; i < 3; i++) next[at + i] = Math.min(255, Math.round(bitmap[at + i]! * share + 255 * (1 - alpha)));
		next[at + 3] = 0;
	}
	return next;
}

/** The drawing as a metafile without the placeable header. */
export function emfToWmf(emf: Uint8Array): Uint8Array {
	if (emf.length < HEADER + 20) stop('is damaged');
	return new Converter(emf).convert();
}
