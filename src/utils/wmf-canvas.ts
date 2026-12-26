/**
 * Writes a Windows metafile ([MS-WMF]) from drawing calls. Pens, brushes and
 * fonts are created once each and selected where they are needed.
 *
 * @module utils/wmf-canvas
 */

export interface WmfPoint {
	readonly x: number;
	readonly y: number;
}
export interface WmfFigure {
	readonly points: readonly WmfPoint[];
	readonly closed: boolean;
}
export interface WmfPen {
	readonly style: number;
	readonly width: number;
	readonly color: number;
}
export type WmfBrush = { readonly style: number; readonly color: number; readonly hatch: number } | { readonly bitmap: Uint8Array; readonly usage: number };
export interface WmfFont {
	readonly height: number;
	readonly escapement: number;
	readonly weight: number;
	readonly italic: number;
	readonly underline: number;
	readonly strikeOut: number;
	readonly charset: number;
	readonly pitch: number;
	readonly name: string;
}
export interface WmfBox {
	readonly left: number;
	readonly top: number;
	readonly right: number;
	readonly bottom: number;
}
export const NO_PEN: WmfPen = { style: 5, width: 0, color: 0 };
export const NO_BRUSH: WmfBrush = { style: 1, color: 0, hatch: 0 };

const RECORD = {
	end: 0, saveDc: 0x001e, backMode: 0x0102, mapMode: 0x0103, operation: 0x0104, fillMode: 0x0106, restoreDc: 0x0127, select: 0x012d, textAlign: 0x012e, patternBrush: 0x0142,
	backColor: 0x0201, textColor: 0x0209, origin: 0x020b, extent: 0x020c, pen: 0x02fa, font: 0x02fb, brush: 0x02fc, polygon: 0x0324, polyline: 0x0325, clip: 0x0416, polyPolygon: 0x0538,
	textOut: 0x0a32, stretchBitmap: 0x0f43,
} as const;
const HEADER = 18;
const MAX_WORD = 0x7fff;
const MAX_HANDLES = 0xffff;
const DIB_PATTERN = 5;

const joined = (parts: readonly Uint8Array[]): Uint8Array => {
	const all = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) {
		all.set(part, at);
		at += part.length;
	}
	return all;
};
export const words = (...values: readonly number[]): Uint8Array => {
	const data = new Uint8Array(values.length * 2);
	values.forEach((value, i) => data.set([value & 255, (value >> 8) & 255], i * 2));
	return data;
};
const long = (value: number): readonly [number, number] => [value & 0xffff, value >>> 16];
const whole = (value: number): number => Math.max(-MAX_WORD, Math.min(MAX_WORD, Math.round(value)));
const record = (name: number, ...parts: readonly Uint8Array[]): Uint8Array => {
	const size = parts.reduce((sum, part) => sum + part.length, 0);
	return joined([words(...long(3 + Math.ceil(size / 2)), name), ...parts, new Uint8Array(size % 2)]);
};

export class WmfCanvas {
	readonly #records: Uint8Array[];
	readonly #handles = new Map<string, number>();
	/** What the last record of each kind set, so that it is not repeated. */
	#current = new Map<number, string>();

	constructor(width: number, height: number) {
		this.#records = [record(RECORD.mapMode, words(8)), record(RECORD.origin, words(0, 0)), record(RECORD.extent, words(height, width)), record(RECORD.saveDc)];
	}
	#set(name: number, value: Uint8Array): void {
		const text = value.join();
		if (this.#current.get(name) === text) return;
		this.#current.set(name, text);
		this.#records.push(record(name, value));
	}
	/** Objects take the numbers in the order in which they are made. */
	#select(kind: number, made: Uint8Array): void {
		const key = made.join();
		let handle = this.#handles.get(key);
		if (handle === undefined) {
			handle = this.#handles.size;
			if (handle >= MAX_HANDLES) throw new RangeError('The metafile has too many pens and brushes');
			this.#handles.set(key, handle);
			this.#records.push(made);
		}
		if (this.#current.get(kind) === String(handle)) return;
		this.#current.set(kind, String(handle));
		this.#records.push(record(RECORD.select, words(handle)));
	}
	#pen({ style, width, color }: WmfPen): void {
		this.#select(RECORD.pen, record(RECORD.pen, words(style, whole(width), 0, ...long(color))));
	}
	#brush(brush: WmfBrush): void {
		this.#select(RECORD.brush, 'bitmap' in brush ? record(RECORD.patternBrush, words(DIB_PATTERN, brush.usage), brush.bitmap) : record(RECORD.brush, words(brush.style, ...long(brush.color), brush.hatch)));
	}
	/** Parts of the drawing outside the box are not shown; without a box everything is. */
	clip(box: WmfBox | undefined): void {
		this.#records.push(record(RECORD.restoreDc, words(-1)), record(RECORD.saveDc));
		this.#current = new Map();
		if (box) this.#records.push(record(RECORD.clip, words(...[box.bottom, box.right, box.top, box.left].map(whole))));
	}
	operation(value: number): void {
		this.#set(RECORD.operation, words(value));
	}
	background(opaque: boolean, color: number): void {
		this.#set(RECORD.backMode, words(opaque ? 2 : 1));
		this.#set(RECORD.backColor, words(...long(color)));
	}
	paint(figures: readonly WmfFigure[], pen: WmfPen, brush: WmfBrush, winding: boolean): void {
		const points = (figure: WmfFigure): number[] => figure.points.flatMap(({ x, y }) => [whole(x), whole(y)]);
		const fits = (figure: WmfFigure): boolean => figure.points.length <= MAX_WORD;
		if (!figures.every(fits) || figures.length > MAX_WORD) throw new RangeError('The metafile has a form with too many points');
		const filled = 'bitmap' in brush || brush.style !== 1 ? figures.filter((figure) => figure.points.length > 2) : [];
		if (filled.length) {
			this.#set(RECORD.fillMode, words(winding ? 2 : 1));
			this.#pen(NO_PEN);
			this.#brush(brush);
			this.#records.push(record(RECORD.polyPolygon, words(filled.length, ...filled.map((figure) => figure.points.length)), ...filled.map((figure) => words(...points(figure)))));
		}
		if (pen.style === NO_PEN.style) return;
		this.#pen(pen);
		this.#brush(NO_BRUSH);
		for (const figure of figures) if (figure.points.length > 1) this.#records.push(record(figure.closed ? RECORD.polygon : RECORD.polyline, words(figure.points.length, ...points(figure))));
	}
	/** A bitmap with its header and colours, as in a BMP file behind the file header. */
	bitmap(target: { x: number; y: number; width: number; height: number }, source: { x: number; y: number; width: number; height: number }, bitmap: Uint8Array, usage: number, operation: number): void {
		const place = [source.height, source.width, source.y, source.x, target.height, target.width, target.y, target.x].map(whole);
		this.#records.push(record(RECORD.stretchBitmap, words(...long(operation), usage, ...place), bitmap));
	}
	text(at: WmfPoint, text: Uint8Array, advances: readonly number[], font: WmfFont, color: number, align: number): void {
		const name = Uint8Array.from(font.name.slice(0, 31), (letter) => letter.charCodeAt(0) & 255);
		const style = Uint8Array.of(font.italic, font.underline, font.strikeOut, font.charset, 0, 0, 0, font.pitch);
		this.#select(RECORD.font, record(RECORD.font, words(whole(font.height), 0, font.escapement, font.escapement, font.weight), style, name, new Uint8Array(1)));
		this.#set(RECORD.textColor, words(...long(color)));
		this.#set(RECORD.textAlign, words(align));
		this.#records.push(record(RECORD.textOut, words(whole(at.y), whole(at.x), text.length, 0), text, new Uint8Array(text.length % 2), words(...advances.map(whole))));
	}
	/** The metafile without the placeable header. */
	encode(): Uint8Array {
		const records = [...this.#records, record(RECORD.restoreDc, words(-1)), record(RECORD.end)];
		const size = records.reduce((sum, item) => sum + item.length, HEADER) / 2;
		const largest = records.reduce((most, item) => Math.max(most, item.length / 2), 0);
		return joined([words(1, 9, 0x300, ...long(size), this.#handles.size, ...long(largest), 0), ...records]);
	}
}
