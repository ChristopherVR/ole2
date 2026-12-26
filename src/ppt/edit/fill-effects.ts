/**
 * Gradient, pattern and picture fills ([MS-ODRAW] 2.3.7).
 *
 * @module ppt/edit/fill-effects
 */

import { inflateZlib } from '../../doc-inflate.js';
import { encodePngParts } from '../../utils/png-encoder.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { addStoredPicture, forgetPicture, readPicture } from './pictures.js';
import { viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { getComplexProp, getProp, PROP, setComplexProp, setProps } from './shape-props.js';
import { refuse } from './text-body.js';
import type { PptColor } from './text-format.js';
import { colorRef, inheritedProp, shapeColor } from './shape-colors.js';

/** `circle` is a round gradient. Only an OOXML copy can hold one; the binary records show a rectangular one. */
export type PptGradientShape = 'linear' | 'rectangular' | 'shape' | 'title' | 'circle';
export interface PptGradientStop {
	/** 0 (start) to 1 (end). */
	readonly position: number;
	readonly color: PptColor;
}
export interface PptGradient {
	readonly shape: PptGradientShape;
	/** Direction of a linear gradient in clockwise degrees; 0 runs from left to right. */
	readonly angle?: number;
	/** False when the angle of a linear gradient does not stretch with the shape. */
	readonly scaled?: boolean;
	/** Where a rectangular or round gradient starts, as fractions of the shape. */
	readonly center?: { readonly x: number; readonly y: number };
	readonly stops: readonly PptGradientStop[];
}
/** A gradient to write; it needs two or more stops. */
export interface PptGradientChange {
	/**
	 * `shape` follows the outline of the shape. `title` spreads from the title of a slide,
	 * but PowerPoint 2007 and later draw it as `rectangular`. `circle` needs `ooxmlMirror: 'update'`.
	 */
	readonly shape?: PptGradientShape;
	readonly angle?: number;
	/** Whether the angle of a linear gradient stretches with the shape; true by default. */
	readonly scaled?: boolean;
	readonly center?: { readonly x: number; readonly y: number };
	readonly stops: readonly PptGradientStop[];
}

/** PowerPoint's preset patterns as 8 by 8 bitmaps, one byte per row; set bits show the foreground. */
const PATTERNS = {
	percent5: '8000000008000000',
	percent10: '8000080080000800',
	percent20: '8800220088002200',
	percent25: '8822882288228822',
	percent30: 'aa44aa11aa44aa11',
	percent40: 'aa55aa51aa55aa15',
	percent50: 'aa55aa55aa55aa55',
	percent60: 'ee55bb55ee55bb55',
	percent70: '77dd77dd77dd77dd',
	percent75: '77ffddff77ffddff',
	percent80: 'effffeffeffffeff',
	percent90: 'fffffff7ffffff7f',
	darkHorizontal: 'ffff0000ffff0000',
	darkVertical: 'cccccccccccccccc',
	darkDownwardDiagonal: 'cc663399cc663399',
	darkUpwardDiagonal: '3366cc993366cc99',
	smallCheckerBoard: '9966669999666699',
	trellis: 'ff66ff99ff66ff99',
	lightHorizontal: 'ff000000ff000000',
	lightVertical: '8888888888888888',
	lightDownwardDiagonal: '8844221188442211',
	lightUpwardDiagonal: '1122448811224488',
	smallGrid: 'ff888888ff888888',
	dottedDiamond: '8000220008002200',
	wideDownwardDiagonal: 'c1e070381c0e0783',
	wideUpwardDiagonal: '83070e1c3870e0c1',
	dashedUpwardDiagonal: '0000112244880000',
	dashedDownwardDiagonal: '0000884422110000',
	narrowVertical: '5555555555555555',
	narrowHorizontal: 'ff00ff00ff00ff00',
	dashedVertical: '8080808008080808',
	dashedHorizontal: 'f00000000f000000',
	largeConfetti: 'b130031bd8c00c8d',
	largeGrid: 'ff80808080808080',
	horizontalBrick: 'ff808080ff080808',
	largeCheckerBoard: 'f0f0f0f00f0f0f0f',
	smallConfetti: '8008400210012004',
	zigZag: '8142241881422418',
	solidDiamond: '10387cfe7c381000',
	diagonalBrick: '0102040818244281',
	outlinedDiamond: '8244281028448201',
	plaid: 'aa55aa55f0f0f0f0',
	sphere: '77898f8f7798f8f8',
	weave: '8854224588142251',
	dottedGrid: 'aa00800080008000',
	divot: '0010081000800180',
	shingle: '038448300c020101',
	wave: '001825c0001825c0',
} as const;
export type PptPatternName = keyof typeof PATTERNS;

const rowsOf = (hex: string): number[] => (hex.match(/../g) ?? []).map((row) => parseInt(row, 16));
const hexOf = (rows: readonly number[]): string => rows.map((row) => row.toString(16).padStart(2, '0')).join('');
/**
 * Pattern as the 8 by 8 palette image that PowerPoint recognises; the same
 * bitmap stored as a DIB is shown as a texture.
 */
function patternFile(rows: readonly number[]): Uint8Array {
	const header = new Uint8Array([0, 0, 0, 8, 0, 0, 0, 8, 1, 3, 0, 0, 0]);
	return encodePngParts(header, Uint8Array.of(0, 0, 0, 255, 255, 255), Uint8Array.from(rows.flatMap((row) => [0, row])));
}
/** Rows of a preset pattern, one byte each; set bits show the foreground. */
export const patternRows = (name: PptPatternName): number[] => rowsOf(PATTERNS[name]);
/** Image file of a preset pattern, or undefined for an unknown name. */
export const patternImage = (name: string): Uint8Array | undefined =>
	Object.hasOwn(PATTERNS, name) ? patternFile(rowsOf(PATTERNS[name as PptPatternName])) : undefined;
/** Rows of the two colour image of a pattern, as for `patternRows`; undefined for other images. */
export const patternBits = (data: Uint8Array): number[] | undefined => (data[0] === 0x89 ? pngRows(data) : bitmapRows(data));
/** Name of the preset pattern an image shows, or undefined for a custom one. */
export function patternOf(data: Uint8Array): PptPatternName | undefined {
	const rows = patternBits(data);
	const hex = rows && hexOf(rows);
	return (Object.keys(PATTERNS) as PptPatternName[]).find((name) => PATTERNS[name] === hex);
}
/** Pattern rows of a stored bitmap, when it is an uncompressed 8 by 8 two colour image. */
function bitmapRows(data: Uint8Array): number[] | undefined {
	const view = viewOf(data);
	if (data.length < 62 || view.getUint16(0, true) !== 0x4d42 || view.getUint32(14, true) !== 40) return undefined;
	const height = view.getInt32(22, true);
	const offset = view.getUint32(10, true);
	if (view.getInt32(18, true) !== 8 || Math.abs(height) !== 8 || view.getUint32(30, true)) return undefined;
	const bits = view.getUint16(28, true);
	if (bits !== 1 || offset < 62 || offset + 32 > data.length) return undefined;
	// The brighter palette entry is the foreground.
	const luminance = (at: number): number => data[at]! + data[at + 1]! + data[at + 2]!;
	const flip = luminance(54) > luminance(58) ? 0xff : 0;
	const rows = Array.from({ length: 8 }, (_, i) => data[offset + i * 4]! ^ flip);
	return height > 0 ? rows.reverse() : rows;
}
/** Pattern rows of a small PNG; PowerPoint stores its presets as two bit images. */
function pngRows(data: Uint8Array): number[] | undefined {
	const view = viewOf(data);
	if (data.length > 1024 || data.length < 57 || view.getUint32(0, false) !== 0x89504e47) return undefined;
	if (view.getUint32(16, false) !== 8 || view.getUint32(20, false) !== 8 || data[25] !== 3 || data[28]) return undefined;
	const depth = data[24]!;
	if (depth > 8) return undefined;
	let palette: Uint8Array | undefined;
	const parts: number[] = [];
	for (let at = 8; at + 12 <= data.length; ) {
		const length = view.getUint32(at, false);
		if (length > data.length - at - 12) return undefined;
		const type = view.getUint32(at + 4, false);
		const body = data.subarray(at + 8, at + 8 + length);
		if (type === 0x504c5445) palette = body;
		else if (type === 0x49444154) parts.push(...body);
		at += 12 + length;
	}
	if (!palette) return undefined;
	const size = 8 * (depth + 1);
	const raw = inflateZlib(Uint8Array.from(parts), size);
	if (raw.length !== size) return undefined;
	const rows: number[] = [];
	const light: boolean[] = [];
	for (let at = 0; at + 2 < palette.length; at += 3)
		light.push(palette[at]! + palette[at + 1]! + palette[at + 2]! > 382);
	const previous = new Uint8Array(depth);
	for (let y = 0; y < 8; y++) {
		const at = y * (depth + 1);
		const filter = raw[at]!;
		if (filter > 2) return undefined;
		let row = 0;
		for (let i = 0; i < depth; i++) {
			const left = filter === 1 && i ? previous[i - 1]! : 0;
			const above = filter === 2 ? previous[i]! : 0;
			previous[i] = (raw[at + 1 + i]! + left + above) & 0xff;
		}
		for (let x = 0; x < 8; x++) {
			const bit = x * depth;
			const value = (previous[bit >> 3]! >> (8 - depth - (bit & 7))) & ((1 << depth) - 1);
			row = (row << 1) | (light[value] ? 1 : 0);
		}
		rows.push(row);
	}
	return rows;
}

/** Name of a stored pattern image, or undefined for a custom one. */
export function patternName(document: PptNode, pictures: Uint8Array | undefined, index: number): PptPatternName | undefined {
	try {
		const image = readPicture(document, pictures, index);
		const rows = image && (image.format === 'png' ? pngRows(image.data) : bitmapRows(image.data));
		const hex = rows && hexOf(rows);
		return (Object.keys(PATTERNS) as PptPatternName[]).find((name) => PATTERNS[name] === hex);
	} catch {
		return undefined;
	}
}

const FIXED = 65536;
const round = (value: number, digits: number): number => Math.round(value * 10 ** digits) / 10 ** digits;
const degrees = (value: number): number => ((value % 360) + 360) % 360;
/** The stored angle turns the other way, starting from top to bottom. */
const turned = (angle: number): number => degrees(90 - angle);

export function readGradient(chain: readonly PptNode[], type: number, scheme?: readonly string[]): PptGradient | undefined {
	const value = (id: number, fallback: number): number => (inheritedProp(chain, id) ?? fallback) | 0;
	const shape: PptGradientShape = type === 5 ? 'rectangular' : type === 6 ? 'shape' : type === 8 ? 'title' : 'linear';
	const stops: PptGradientStop[] = [];
	const list = chain.map((owner) => getComplexProp(owner, PROP.fillStops)).find((data) => data?.length);
	const color = (raw: number | undefined, fallback: string): PptColor | undefined => shapeColor(raw, fallback, scheme);
	if (list) {
		const view = viewOf(list);
		const count = list.length < 6 ? 0 : view.getUint16(0, true);
		if (view.getUint16(4, true) !== 8 || 6 + count * 8 > list.length) return undefined;
		for (let i = 0; i < count; i++) {
			const found = color(view.getUint32(6 + i * 8, true), '000000');
			if (!found) return undefined;
			stops.push({ position: round(view.getInt32(10 + i * 8, true) / FIXED, 4), color: found });
		}
	} else {
		const front = color(inheritedProp(chain, PROP.fillColor), 'FFFFFF');
		const back = color(inheritedProp(chain, PROP.fillBackColor), 'FFFFFF');
		if (!front || !back) return undefined;
		stops.push(...focusStops(front, back, value(PROP.fillFocus, 0)));
	}
	return {
		shape,
		...(shape === 'linear' ? { angle: round(turned(value(PROP.fillAngle, 0) / FIXED), 2), ...(type === 4 ? { scaled: false } : {}) } : {}),
		...(shape === 'rectangular' || (shape !== 'linear' && (value(PROP.fillToLeft, 0) || value(PROP.fillToTop, 0)))
			? {
					center: {
						x: round(value(PROP.fillToLeft, 0) / FIXED, 4),
						y: round(value(PROP.fillToTop, 0) / FIXED, 4),
					},
				}
			: {}),
		stops: stops.sort((a, b) => a.position - b.position),
	};
}
/**
 * The back colour sits at the focus with the front colour at both edges; a
 * negative focus swaps the colours and counts from the end (measured in PowerPoint).
 */
function focusStops(front: PptColor, back: PptColor, focus: number): PptGradientStop[] {
	const at = Math.min(1, Math.max(0, focus < 0 ? 1 + focus / 100 : focus / 100));
	const [edge, middle] = focus < 0 ? [back, front] : [front, back];
	if (at === 0) return [{ position: 0, color: middle }, { position: 1, color: edge }];
	if (at === 1) return [{ position: 0, color: edge }, { position: 1, color: middle }];
	return [
		{ position: 0, color: edge },
		{ position: at, color: middle },
		{ position: 1, color: edge },
	];
}

/** Properties that only one kind of fill uses: 387 to 421 except the opacity of the front colour. */
export const FILL_KIND_PROPS: readonly number[] = Array.from({ length: 421 - 387 + 1 }, (_, i) => 387 + i);

const GRADIENT_TYPES: Readonly<Record<PptGradientShape, number>> = { linear: 7, rectangular: 5, shape: 6, title: 8, circle: 5 };
/** Refuse a gradient that cannot be stored, and give its stops in order. */
export function checkGradient({ shape = 'linear', angle, scaled, center, stops }: PptGradientChange): PptGradientStop[] {
	if (!Object.hasOwn(GRADIENT_TYPES, shape)) refuse('A gradient must be linear, rectangular, circle, shape or title');
	if (!Array.isArray(stops) || stops.length < 2 || stops.length > 100) refuse('A gradient needs 2 to 100 stops');
	for (const { position } of stops as readonly PptGradientStop[])
		if (typeof position !== 'number' || !(position >= 0 && position <= 1)) refuse('Gradient stop positions must be 0 to 1');
	if (angle !== undefined && (shape !== 'linear' || !Number.isFinite(angle))) refuse('Only a linear gradient has an angle, in degrees');
	if (scaled !== undefined && (shape !== 'linear' || typeof scaled !== 'boolean')) refuse('Only the angle of a linear gradient is scaled or not');
	if (center !== undefined && (shape === 'linear' || ![center.x, center.y].every((v) => v >= 0 && v <= 1)))
		refuse('A linear gradient has no center; others have one as fractions of the shape');
	return [...(stops as readonly PptGradientStop[])].sort((a, b) => a.position - b.position);
}
export function writeGradient(shape: PptNode, gradient: PptGradientChange): void {
	const stops = checkGradient(gradient).map(({ position, color }) => ({ position, color: colorRef(color) }));
	const { shape: kind = 'linear', angle, scaled, center } = gradient;
	const fraction = (v: number): number | undefined => (v ? Math.round(v * FIXED) : undefined);
	setProps(
		shape,
		new Map<number, number | undefined>([
			[PROP.fillType, scaled === false ? 4 : GRADIENT_TYPES[kind]],
			[PROP.fillColor, stops[0]!.color],
			[PROP.fillBackColor, stops[stops.length - 1]!.color],
			[PROP.fillFocus, 100],
			...(kind === 'linear'
				? ([[PROP.fillAngle, Math.round(turned(angle ?? 0) * FIXED)]] as const)
				: ([
						[PROP.fillToLeft, fraction(center?.x ?? 0)],
						[PROP.fillToRight, fraction(center?.x ?? 0)],
						[PROP.fillToTop, fraction(center?.y ?? 0)],
						[PROP.fillToBottom, fraction(center?.y ?? 0)],
					] as const)),
		]),
	);
	if (stops.length === 2 && stops[0]!.position === 0 && stops[1]!.position === 1) return;
	const w = new ByteWriter().u16(stops.length).u16(stops.length).u16(8);
	for (const stop of stops) w.u32(stop.color).i32(Math.round(stop.position * FIXED));
	setComplexProp(shape, PROP.fillStops, w.toBytes());
}

/** Point a picture property at another store entry and move the use count along. */
export function setBlip(session: EditSession, shape: PptNode, id: number, index: number | undefined): void {
	const old = getProp(shape, id);
	setProps(shape, new Map([[id, index]]));
	if (old) forgetPicture(session.editDocument(), old);
}
export function writePattern(session: EditSession, shape: PptNode, name: PptPatternName): void {
	const rows = Object.hasOwn(PATTERNS, name) ? PATTERNS[name] : refuse('Unknown fill pattern');
	setBlip(session, shape, PROP.fillPicture, addStoredPicture(session, patternFile(rowsOf(rows))));
	setProps(shape, new Map([[PROP.fillType, 1]]));
}
export function writePictureFill(session: EditSession, shape: PptNode, data: Uint8Array, tile: boolean): void {
	setBlip(session, shape, PROP.fillPicture, addStoredPicture(session, data));
	setProps(shape, new Map([[PROP.fillType, tile ? 2 : 3]]));
}
