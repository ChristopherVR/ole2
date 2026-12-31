/**
 * Draws the picture that stands in for a shape in programs that do not know its
 * OOXML copy: outline, fill, line, glow, soft edges, reflection and shadow. How
 * the soft effects fade was measured on the pictures that PowerPoint 16 stores.
 *
 * @module ppt/render/shape-picture
 */

import { decodeJpeg } from '../../utils/jpeg-decoder.js';
import { convertPictureForOffice } from '../../utils/picture-convert.js';
import { decodePng } from '../../utils/png-decoder.js';
import { patternRows, type PptPatternName } from '../edit/fill-effects.js';
import { PATTERN_NAMES } from '../ooxml/drawing-xml.js';
import { readPreset } from '../ooxml/geometry-xml.js';
import { attribute, child, childrenNamed, elements, type XmlElement } from '../ooxml/xml.js';
import { customOutline } from './custom-outline.js';
import { presetOutline, type Outline, type Point } from './outlines.js';
import { pathOutline } from './preset-paths.js';
import { arrowhead, arrowRoom, type Arrowhead, type ArrowSize } from './arrowheads.js';
import { bandOutlines, blurred, Canvas, coverage, distance, strokeOutlines, type Paint } from './raster.js';
import { colorOf, gamma, linear, type Color, type Theme } from './theme.js';

const FILLS = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'];
/** Lengths of dashes and gaps as multiples of the line width. */
export const DASHES: Readonly<Record<string, readonly number[]>> = {
	dot: [1, 3], dash: [4, 3], lgDash: [8, 3], dashDot: [4, 3, 1, 3], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDash: [3, 1], sysDot: [1, 1], sysDashDot: [3, 1, 1, 1], sysDashDotDot: [3, 1, 1, 1, 1, 1],
};
/** The lines of a compound line and the gaps between them. */
const BANDS: Readonly<Record<string, readonly (readonly [from: number, to: number])[]>> = {
	dbl: [[0, 1 / 3], [2 / 3, 1]], thickThin: [[0, 0.6], [0.8, 1]], thinThick: [[0, 0.2], [0.4, 1]], tri: [[0, 1 / 6], [1 / 3, 2 / 3], [5 / 6, 1]],
};
const MAX_PIXELS = 4_000_000;

/** Pixels per EMU: PowerPoint stores these pictures with 150 pixels to the inch. */
export const PICTURE_SCALE = 150 / 914400;

export interface PictureRequest {
	/** The shape as p:sp, p:cxnSp or p:pic. */
	readonly shape: XmlElement;
	readonly theme: Theme;
	/** Clockwise degrees that the picture is turned back by, because the shape that shows it is turned. */
	readonly turned?: number;
	/** Bytes of an image by its relationship. */
	readonly image: (id: string) => Uint8Array | undefined;
}
/** Whole pixels from the corner of the slide. */
export interface PixelFrame {
	readonly x: number;
	readonly y: number;
	readonly width: number;
	readonly height: number;
}
/** Why a shape cannot be drawn here. */
export class Undrawable extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'Undrawable';
	}
}
const stop = (message: string): never => {
	throw new Undrawable(message);
};
const number = (node: XmlElement | undefined, name: string, standard = 0): number => {
	const value = node && attribute(node, name);
	return value === undefined || !Number.isFinite(Number(value)) ? standard : Number(value);
};
const on = (node: XmlElement | undefined, name: string): boolean => ['1', 'true'].includes((node && attribute(node, name)) ?? '');
export const fillIn = (owner: XmlElement | undefined): XmlElement | undefined => owner && elements(owner).find((item) => FILLS.includes(item.name));

/** A fill or line with the colour that a style reference passes on. */
export interface Styled {
	node: XmlElement | undefined;
	own?: Color | undefined;
}
export function styled(style: XmlElement | undefined, name: string, list: readonly XmlElement[], theme: Theme): Styled {
	const reference = child(style, name);
	const index = number(reference, 'idx');
	return index ? { node: list[index - 1], own: colorOf(reference, theme) } : { node: undefined };
}

/** Outlines of a shape in EMU from its top left corner. */
export function outlinesOf(properties: XmlElement, width: number, height: number): Outline[] {
	const custom = child(properties, 'a:custGeom');
	if (custom) return customOutline(custom, width, height) ?? stop('Outline of this shape is computed');
	const preset = readPreset(properties) ?? stop('Shape has no outline');
	return presetOutline(preset.name, preset.adjustments, width, height) ?? pathOutline(preset.name, preset.adjustments, width, height) ?? stop(`Outline ${preset.name} is not known here`);
}

type Place = (point: Point) => Point;
interface Frame {
	x: number;
	y: number;
	width: number;
	height: number;
}

/** Colour at every place of an area. `back` leads from pixels to the shape without its rotation. */
export function paintOf({ node, own }: Styled, theme: Theme, frame: Frame, back: Place, image: (id: string) => Uint8Array | undefined): Paint | undefined {
	if (!node || node.name === 'a:noFill') return undefined;
	if (node.name === 'a:solidFill') return colorOf(node, theme, own) ?? stop('Colour is not known here');
	if (node.name === 'a:gradFill') return gradient(node, theme, own, frame, back);
	if (node.name === 'a:pattFill') return pattern(node, theme, own, frame);
	if (node.name === 'a:blipFill') return picture(node, frame, back, image);
	return stop('Fill is not known here');
}
/** Share of a bell curve between two standard deviations on either side: how GDI+ smooths a gradient. */
function bell(share: number): number {
	const x = (share - 0.5) * 4;
	const t = 1 / (1 + 0.2316419 * Math.abs(x));
	const tail = 0.39894228 * Math.exp((-x * x) / 2) * t * (0.31938153 + t * (-0.356563782 + t * (1.781477937 + t * (-1.821255978 + t * 1.330274429))));
	return Math.max(0, Math.min(1, ((x > 0 ? 1 - tail : tail) - 0.0227501) / 0.9544998));
}
function gradient(node: XmlElement, theme: Theme, own: Color | undefined, { x, y, width, height }: Frame, back: Place): Paint {
	const stops = childrenNamed(child(node, 'a:gsLst') ?? node, 'a:gs')
		.map((item) => ({ at: number(item, 'pos') / 100000, color: colorOf(item, theme, own) ?? stop('Colour is not known here') }))
		.sort((a, b) => a.at - b.at);
	if (!stops.length) return stop('Gradient has no colours');
	const plain = stops.every((item) => item.color[3] === stops[0]!.color[3]);
	const smooth = plain && (stops.map((item) => item.at).join() === '0,1' || (stops.map((item) => item.at).join() === '0,0.5,1' && stops[0]!.color.join() === stops[2]!.color.join()));
	const colorAt = (at: number): Color => {
		const next = stops.findIndex((item) => item.at >= at);
		if (next < 0) return stops[stops.length - 1]!.color;
		const [a, b] = [stops[next - 1], stops[next]!];
		if (!a) return b.color;
		const share = b.at > a.at ? (at - a.at) / (b.at - a.at) : 1;
		// PowerPoint draws the plainest gradients as a smooth change of light, all others as one of numbers.
		if (!smooth) return a.color.map((part, i) => part + (b.color[i]! - part) * share) as unknown as Color;
		const part = bell(share);
		return a.color.map((from, i) => (i === 3 ? from + (b.color[3] - from) * part : gamma(linear(from) + (linear(b.color[i]!) - linear(from)) * part))) as unknown as Color;
	};
	const path = child(node, 'a:path');
	if (!path) {
		const line = child(node, 'a:lin');
		let angle = (number(line, 'ang') / 10800000) * Math.PI;
		// A scaled angle belongs to a square and turns with the proportions.
		if (on(line, 'scaled') && width && height) angle = Math.atan2(Math.sin(angle) * width, Math.cos(angle) * height);
		const [dx, dy] = [Math.cos(angle), Math.sin(angle)];
		const length = Math.abs(dx) * width + Math.abs(dy) * height || 1;
		return (px, py) => {
			const [u, v] = back([px, py]);
			return colorAt(((u - x - width / 2) * dx + (v - y - height / 2) * dy) / length + 0.5);
		};
	}
	const target = child(path, 'a:fillToRect');
	const side = (name: string): number => number(target, name) / 100000;
	const [left, top, right, bottom] = [side('l'), side('t'), 1 - side('r'), 1 - side('b')];
	const kind = attribute(path, 'path');
	if (kind !== 'rect' && kind !== 'circle') return stop('Gradient follows the outline');
	const reach = Math.max(...[[0, 0], [1, 0], [0, 1], [1, 1]].map(([a, b]) => Math.hypot(Math.max(left - a!, 0, a! - right), Math.max(top - b!, 0, b! - bottom)))) || 1;
	return (px, py) => {
		const [u, v] = back([px, py]);
		const [a, b] = [(u - x) / width, (v - y) / height];
		if (kind === 'circle') return colorAt(Math.hypot(Math.max(left - a, 0, a - right), Math.max(top - b, 0, b - bottom)) / reach);
		return colorAt(Math.max(left > 0 ? (left - a) / left : 0, right < 1 ? (a - right) / (1 - right) : 0, top > 0 ? (top - b) / top : 0, bottom < 1 ? (b - bottom) / (1 - bottom) : 0, 0));
	};
}
/** Dots of a pattern measure 1/96 inch and take their colour whole. */
function pattern(node: XmlElement, theme: Theme, own: Color | undefined, { x, y }: Frame): Paint {
	const name = (Object.keys(PATTERN_NAMES) as PptPatternName[]).find((item) => PATTERN_NAMES[item] === attribute(node, 'prst'));
	const rows = patternRows(name ?? stop('Pattern is not known here'));
	const [front, behind] = ['a:fgClr', 'a:bgClr'].map((item) => colorOf(child(node, item), theme, own) ?? stop('Colour is not known here')) as [Color, Color];
	const dot = (at: number): number => ((Math.floor((at * 96) / 150) % 8) + 8) % 8;
	return (px, py) => (rows[dot(py - y)]! & (0x80 >> dot(px - x)) ? front : behind);
}
function picture(node: XmlElement, { x, y, width, height }: Frame, back: Place, image: (id: string) => Uint8Array | undefined): Paint {
	const blip = child(node, 'a:blip');
	const data = image((blip && attribute(blip, 'r:embed')) ?? '') ?? stop('Image is not in the copy');
	const file = convertPictureForOffice(data)?.bytes ?? data;
	const pixels = decodePng(file) ?? (file[0] === 0xff && file[1] === 0xd8 ? decodeJpeg(file) : undefined) ?? stop('Image is damaged or of another kind than PNG, JPEG, GIF and TIFF');
	if (blip && elements(blip).some((item) => item.name !== 'a:alphaModFix' && item.name !== 'a:extLst')) stop('Image has effects of its own');
	const opacity = number(child(blip, 'a:alphaModFix'), 'amt', 100000) / 100000;
	const area = child(node, 'a:srcRect');
	const [l, t] = [number(area, 'l') / 100000, number(area, 't') / 100000];
	const [w, h] = [1 - l - number(area, 'r') / 100000, 1 - t - number(area, 'b') / 100000];
	const tile = child(node, 'a:tile');
	if (tile) {
		if ((attribute(tile, 'flip') ?? 'none') !== 'none' || number(tile, 'tx') || number(tile, 'ty') || (attribute(tile, 'algn') ?? 'tl') !== 'tl') stop('Tiles are placed in a way that is not known here');
	}
	// Without a resolution of its own an image has 96 pixels to the inch.
	const [tw, th] = [pixels.width * 9525 * PICTURE_SCALE * (number(tile, 'sx', 100000) / 100000), pixels.height * 9525 * PICTURE_SCALE * (number(tile, 'sy', 100000) / 100000)];
	const at = (px: number, py: number): Color => {
		const [u, v] = back([px, py]);
		const [a, b] = tile ? [(((u - x) / tw) % 1 + 1) % 1, (((v - y) / th) % 1 + 1) % 1] : [l + ((u - x) / width) * w, t + ((v - y) / height) * h];
		return sample(pixels, a * pixels.width - 0.5, b * pixels.height - 0.5, opacity);
	};
	// An image that is made smaller takes the mean of all of its pixels.
	const steps = Math.min(6, Math.ceil(Math.max(tile ? pixels.width / tw : (pixels.width * w) / width, tile ? pixels.height / th : (pixels.height * h) / height) - 0.1));
	if (!(steps > 1)) return at;
	return (px, py) => {
		const sum = [0, 0, 0, 0];
		for (let i = 0; i < steps * steps; i++) {
			const color = at(px - 0.5 + ((i % steps) + 0.5) / steps, py - 0.5 + (Math.floor(i / steps) + 0.5) / steps);
			for (let k = 0; k < 3; k++) sum[k]! += color[k]! * color[3];
			sum[3]! += color[3];
		}
		const alpha = sum[3]!;
		return alpha ? [sum[0]! / alpha, sum[1]! / alpha, sum[2]! / alpha, alpha / (steps * steps)] : [0, 0, 0, 0];
	};
}
function sample({ width, height, rgba }: { width: number; height: number; rgba: Uint8Array }, x: number, y: number, opacity: number): Color {
	const [cx, cy] = [Math.max(0, Math.min(width - 1, x)), Math.max(0, Math.min(height - 1, y))];
	const [x0, y0] = [Math.floor(cx), Math.floor(cy)];
	const [fx, fy] = [cx - x0, cy - y0];
	const sum = [0, 0, 0, 0];
	for (const [dx, dy, share] of [[0, 0, (1 - fx) * (1 - fy)], [1, 0, fx * (1 - fy)], [0, 1, (1 - fx) * fy], [1, 1, fx * fy]] as const) {
		if (!share) continue;
		const at = (Math.min(height - 1, y0 + dy) * width + Math.min(width - 1, x0 + dx)) * 4;
		const alpha = (rgba[at + 3]! / 255) * share;
		sum[3]! += alpha;
		for (let i = 0; i < 3; i++) sum[i]! += (rgba[at + i]! / 255) * alpha;
	}
	const alpha = sum[3]!;
	return alpha ? [sum[0]! / alpha, sum[1]! / alpha, sum[2]! / alpha, alpha * opacity] : [0, 0, 0, 0];
}

/** A closed outline as PowerPoint draws it with dashes: from the start of the line that closes it. */
function fromLastSide(points: readonly Point[]): Point[] {
	const [x, y] = points[0]!;
	const start = [...points].reverse().find(([px, py]) => Math.hypot(px - x, py - y) > 0.002) ?? points[0]!;
	return [start, ...points.slice(0, points.lastIndexOf(start) + 1)];
}
/** Ends count for the length of a dash, so the line between them is shorter. The shortest dash is a dot. */
const withinCaps = (pattern: readonly number[], width: number): number[] => pattern.map((length, i) => (i % 2 ? length + width : Math.max(0.01, length - width)));
const dot = ([x, y]: Point, radius: number): Point[] => Array.from({ length: 24 }, (_, i): Point => [x + radius * Math.cos((i * Math.PI) / 12), y + radius * Math.sin((i * Math.PI) / 12)]);
function lengthened(points: readonly Point[], by: number, first = true, end = true): Point[] {
	const beyond = ([x, y]: Point, [px, py]: Point): Point => {
		const length = Math.hypot(x - px, y - py) || 1;
		return [x + ((x - px) * by) / length, y + ((y - py) * by) / length];
	};
	const last = points.length - 1;
	return [first ? beyond(points[0]!, points[1]!) : points[0]!, ...points.slice(1, last), end ? beyond(points[last]!, points[last - 1]!) : points[last]!];
}
/** `gap` is left free at the start. */
function dashed(points: readonly Point[], closed: boolean, pattern: readonly number[], gap = 0): Point[][] {
	const result: Point[][] = [];
	const list = closed ? fromLastSide(points) : points;
	let index = gap ? -1 : 0;
	let left = gap || pattern[0]!;
	let part: Point[] = [list[0]!];
	for (let i = 1; i < list.length; i++) {
		let [x, y] = list[i - 1]!;
		const to = list[i]!;
		const [tx, ty] = to;
		let length = Math.hypot(tx - x, ty - y);
		while (length > left && result.length < 20000) {
			x += ((tx - x) * left) / length;
			y += ((ty - y) * left) / length;
			length -= left;
			part.push([x, y]);
			if (index % 2 === 0) result.push(part);
			part = [[x, y]];
			left = pattern[++index % pattern.length]!;
		}
		left -= length;
		part.push(to);
	}
	if (index % 2 === 0 && part.length > 1) result.push(part);
	return result;
}
/** Text that the binary shape does not hold and that cannot be drawn without fonts. */
const hasText = (shape: XmlElement): boolean => {
	const body = child(shape, 'p:txBody');
	return body !== undefined && childrenNamed(body, 'a:p').some((paragraph) => elements(paragraph).some((item) => item.name === 'a:r' || item.name === 'a:fld'));
};

type Sides = readonly [left: number, top: number, right: number, bottom: number];
interface Effects {
	readonly glow?: XmlElement | undefined;
	readonly soft?: XmlElement | undefined;
	readonly reflection?: XmlElement | undefined;
	readonly shadow?: XmlElement | undefined;
	readonly own?: Color | undefined;
}
interface Stroke {
	readonly styled: Styled;
	/** Whole pixels, as PowerPoint draws them. */
	readonly width: number;
	/** Whether its middle lies half a pixel off; half a pixel of width counts as a whole one here. */
	readonly odd: boolean;
	readonly round: boolean;
	readonly cap: 'flat' | 'rnd' | 'sq';
	readonly pattern: readonly number[] | undefined;
	/** Lines of a compound line as shares of its width, from the left. */
	readonly bands?: (typeof BANDS)[string] | undefined;
	readonly head?: Arrowhead | undefined;
	readonly tail?: Arrowhead | undefined;
}
/** Everything that decides how large a picture becomes, in pixels from the corner of the slide. */
interface Layout {
	readonly properties: XmlElement;
	readonly own: Frame;
	readonly angle: number;
	readonly outlines: readonly Outline[];
	readonly back: Place;
	readonly stroke: Stroke | undefined;
	readonly strokes: readonly Point[][];
	readonly effects: Effects;
	readonly body: Sides;
	readonly frame: PixelFrame;
}
function layout({ shape, theme, turned = 0 }: PictureRequest): Layout {
	const properties = child(shape, 'p:spPr') ?? stop('Shape has no properties');
	const style = child(shape, 'p:style');
	const place = child(properties, 'a:xfrm');
	const [off, ext] = [child(place, 'a:off'), child(place, 'a:ext')];
	if (!off || !ext) return stop('Shape takes its place from the layout');
	const edge = (start: string, extent?: string): number => Math.round((number(off, start) + (extent ? number(ext, extent) : 0)) * PICTURE_SCALE);
	const [x, y] = [edge('x'), edge('y')];
	const own: Frame = { x, y, width: edge('x', 'cx') - x, height: edge('y', 'cy') - y };
	const angle = ((number(place, 'rot') / 60000 - turned) / 180) * Math.PI;
	const [sin, cos] = [Math.sin(angle), Math.cos(angle)];
	const [mx, my] = [own.x + own.width / 2, own.y + own.height / 2];
	const [fx, fy] = [on(place, 'flipH') ? -1 : 1, on(place, 'flipV') ? -1 : 1];
	const forth: Place = ([px, py]) => {
		const [u, v] = [(px - own.width / 2) * fx, (py - own.height / 2) * fy];
		return [mx + u * cos - v * sin, my + u * sin + v * cos];
	};
	const back: Place = ([px, py]) => {
		const [u, v] = [px - mx, py - my];
		return [mx + (u * cos + v * sin) * fx, my + (v * cos - u * sin) * fy];
	};
	const outlines = outlinesOf(properties, own.width, own.height).map((item) => ({ ...item, points: item.points.map(forth) }));
	const stroke = strokeOf(properties, style, theme);
	// A line of an odd number of pixels lies half a pixel to the right and below.
	const shift = stroke?.odd ? 0.5 : 0;
	/** What the picture has room for although nothing is drawn there: gaps between dashes, and the squares around arrowheads. */
	const rooms: Point[] = [];
	const strokes = !stroke
		? []
		: outlines
				.filter((item) => item.stroked)
				.flatMap(({ points, closed }) => {
					const moved = shift ? points.map(([px, py]): Point => [px + shift, py + shift]) : points;
					const { cap, pattern } = stroke;
					const drawn = (part: readonly Point[], whole: boolean): Point[][] => (stroke.bands ? bandOutlines(part, whole, stroke.width, stroke.round, stroke.bands) : strokeOutlines(part, whole, stroke.width, stroke.round));
					let line: readonly Point[] = moved;
					const heads: Point[][] = [];
					if (!closed)
						for (const end of ['tail', 'head'] as const) {
							if (!stroke[end]) continue;
							const { areas, rest } = arrowhead(end === 'tail' ? line : [...line].reverse(), stroke[end], stroke.width);
							heads.push(...areas);
							const [[x, y], away] = [end === 'tail' ? moved[moved.length - 1]! : moved[0]!, arrowRoom(stroke[end], stroke.width)];
							rooms.push([x - away, y - away], [x + away, y + away]);
							line = end === 'tail' ? rest : rest.reverse();
						}
					const ended = (part: readonly Point[]): Point[][] => (cap === 'flat' ? drawn(part, false) : cap === 'sq' ? drawn(lengthened(part, stroke.width / 2), false) : [...drawn(part, false), ...[part[0]!, part[part.length - 1]!].map((end) => dot(end, stroke.width / 2))]);
					const whole = (): Point[][] => (closed ? drawn(line, true) : ended(line));
					if (!pattern) return [...whole(), ...heads];
					rooms.push(...whole().flat());
					if (cap === 'rnd') return [...dashed(line, closed, withinCaps(pattern, stroke.width), closed ? stroke.width : 0).flatMap(ended), ...heads];
					// Square caps are at the ends of the line, not of its dashes.
					const parts = dashed(line, closed, pattern);
					const outer = (part: readonly Point[]): readonly Point[] => (cap === 'flat' || closed ? part : lengthened(part, stroke.width / 2, part[0] === line[0], part[part.length - 1] === line[line.length - 1]));
					return [...parts.flatMap((part) => drawn(outer(part), false)), ...heads];
				});
	let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
	for (const part of [...outlines.map((item) => item.points), ...strokes, rooms])
		for (const [px, py] of part) {
			left = Math.min(left, px);
			top = Math.min(top, py);
			right = Math.max(right, px);
			bottom = Math.max(bottom, py);
		}
	if (![left, top, right, bottom].every(Number.isFinite)) stop('Shape has no extent');
	const body: Sides = [left, top, right, bottom].map(Math.round) as unknown as Sides;
	const effects = effectsOf(properties, style, theme);
	const around = margins(effects, body[3] - body[1], angle);
	const frame = { x: body[0] - around[0], y: body[1] - around[1], width: body[2] - body[0] + around[0] + around[2], height: body[3] - body[1] + around[1] + around[3] };
	return { properties, own, angle, outlines, back, stroke, strokes, effects, body, frame };
}
/**
 * Pixels that effects need on each side. A shadow falls from the glow too. The rule
 * agrees with the pictures of PowerPoint for all but one of 45 rectangles.
 */
function margins({ glow, reflection, shadow }: Effects, height: number, angle: number): Sides {
	let sides: Sides = [0, 0, 0, 0];
	const size = (node: XmlElement, name: string): number => number(node, name) * PICTURE_SCALE;
	if (glow) sides = [0, 0, 0, 0].map(() => size(glow, 'rad')) as unknown as Sides;
	if (shadow) {
		const [dx, dy] = shadowShift(shadow, angle);
		const blur = size(shadow, 'blurRad');
		sides = sides.map((side, i) => Math.max(side, side + blur + [-dx, -dy, dx, dy][i]!)) as unknown as Sides;
	}
	if (reflection) {
		const blur = size(reflection, 'blurRad');
		sides = [sides[0] + blur, sides[1], sides[2] + blur, sides[1] + sides[3] * 2 + height + size(reflection, 'dist') + blur];
	}
	return sides.map((side) => Math.max(0, Math.ceil(side - 1e-6))) as unknown as Sides;
}
function shadowShift(shadow: XmlElement, angle: number): Point {
	const turn = (number(shadow, 'dir') / 10800000) * Math.PI + (on(shadow, 'rotWithShape') || attribute(shadow, 'rotWithShape') === undefined ? angle : 0);
	const away = number(shadow, 'dist') * PICTURE_SCALE;
	return [Math.cos(turn) * away, Math.sin(turn) * away];
}
/** The line of a shape; what it does not state itself comes from the style. */
function strokeOf(properties: XmlElement, style: XmlElement | undefined, theme: Theme): Stroke | undefined {
	const line = child(properties, 'a:ln');
	const themed = styled(style, 'a:lnRef', theme.lines, theme);
	const fill: Styled = fillIn(line) ? { node: fillIn(line) } : { node: fillIn(themed.node), own: themed.own };
	if (!fill.node || fill.node.name === 'a:noFill') return undefined;
	const exact = number(line, 'w', number(themed.node, 'w', 9525)) * PICTURE_SCALE;
	const width = Math.max(1, Math.round(exact - 1e-4));
	const source = [line, themed.node];
	const kind = (line && attribute(line, 'cmpd')) ?? (themed.node && attribute(themed.node, 'cmpd')) ?? 'sng';
	const bands = kind === 'sng' ? undefined : BANDS[kind] ?? stop('Line has a form that is not known here');
	const dash = source.map((node) => child(node, 'a:prstDash') ?? child(node, 'a:custDash')).find(Boolean);
	const lengths = dash?.name === 'a:custDash' ? childrenNamed(dash, 'a:ds').flatMap((item) => [number(item, 'd') / 100000, number(item, 'sp') / 100000]) : DASHES[(dash && attribute(dash, 'val')) ?? 'solid'];
	const round = source.map((node) => child(node, 'a:round') ?? child(node, 'a:miter') ?? child(node, 'a:bevel')).find(Boolean)?.name !== 'a:miter';
	const arrow = (name: string): Arrowhead | undefined => {
		const end = source.map((node) => child(node, name)).find(Boolean);
		const type = (end && attribute(end, 'type')) ?? 'none';
		if (!end || type === 'none') return undefined;
		const size = (key: string): ArrowSize => (attribute(end, key) ?? 'med') as ArrowSize;
		return { kind: type as Arrowhead['kind'], width: size('w'), length: size('len') };
	};
	const cap = ((line && attribute(line, 'cap')) ?? (themed.node && attribute(themed.node, 'cap')) ?? 'flat') as Stroke['cap'];
	return { styled: fill, width, odd: Math.max(1, Math.round(exact)) % 2 === 1, round, cap, bands, head: arrow('a:headEnd'), tail: arrow('a:tailEnd'), pattern: lengths?.length ? lengths.map((length) => length * width) : undefined };
}
function effectsOf(properties: XmlElement, style: XmlElement | undefined, theme: Theme): Effects {
	if (child(properties, 'a:sp3d') || child(properties, 'a:scene3d')) stop('Shape is drawn as a solid body');
	if (child(properties, 'a:effectDag')) stop('Shape has a chain of effects');
	const themed = styled(style, 'a:effectRef', theme.effects, theme);
	const own = child(properties, 'a:effectLst');
	const list = own ?? child(themed.node, 'a:effectLst');
	if (!own && (child(themed.node, 'a:scene3d') || child(themed.node, 'a:sp3d'))) stop('Shape is drawn as a solid body');
	const known = ['a:glow', 'a:softEdge', 'a:reflection', 'a:outerShdw'];
	if (list && elements(list).some((item) => !known.includes(item.name))) stop('Shape has an effect that is not known here');
	const [glow, soft, reflection, shadow] = known.map((name) => child(list, name));
	if (shadow && (number(shadow, 'sx', 100000) !== 100000 || number(shadow, 'sy', 100000) !== 100000 || number(shadow, 'kx') || number(shadow, 'ky'))) stop('Shadow is distorted');
	if (reflection && (number(reflection, 'dir') !== 5400000 || number(reflection, 'sy', 100000) !== -100000 || number(reflection, 'sx', 100000) !== 100000 || number(reflection, 'kx') || number(reflection, 'ky') || number(reflection, 'stPos') || attribute(reflection, 'algn') !== 'bl' || number(reflection, 'fadeDir', 5400000) !== 5400000)) stop('Reflection has a form that is not known here');
	return { glow, soft, reflection, shadow, own: themed.own };
}
/** Where PowerPoint puts the picture of a shape, in pixels from the corner of the slide. */
export const pictureFrame = (request: PictureRequest): PixelFrame => layout(request).frame;

/** The picture of a shape. Throws {@link Undrawable} for a look that this module does not know. */
export function drawShape(request: PictureRequest, textShown: boolean): { frame: PixelFrame; canvas: Canvas } {
	const { shape, theme, image } = request;
	const { properties, own: place, outlines: shapes, back: turnBack, stroke, strokes, effects, body: extent, frame, angle } = layout(request);
	const { width, height } = frame;
	if (!(width > 0 && height > 0 && width * height <= MAX_PIXELS)) stop('Picture is too large to draw');
	if (!textShown && hasText(shape)) stop('Shape shows text');
	const own: Frame = { ...place, x: place.x - frame.x, y: place.y - frame.y };
	const move = ([x, y]: Point): Point => [x - frame.x, y - frame.y];
	const back: Place = ([x, y]) => move(turnBack([x + frame.x, y + frame.y]));
	const outlines = shapes.map((item) => ({ ...item, points: item.points.map(move) }));

	const body = new Canvas(width, height);
	const main = fillIn(properties);
	const fill: Styled = main ? { node: main } : styled(child(shape, 'p:style'), 'a:fillRef', theme.fills, theme);
	const areas = outlines.filter((item) => item.filled);
	const whole = coverage(areas.filter((item) => item.shade === undefined).map((item) => item.points), width, height, true);
	const paint = paintOf(fill, theme, own, back, image);
	if (paint && areas.length) body.paint(whole, paint);
	const shown = shape.name === 'p:pic' ? child(shape, 'p:blipFill') : undefined;
	if (shown) body.paint(whole, paintOf({ node: { ...shown, name: 'a:blipFill' } }, theme, own, back, image)!);
	for (const item of areas) {
		if (item.shade === undefined || !paint) continue;
		const [light, mask] = [item.shade, coverage([item.points], width, height)];
		const brighter = ([r, g, b, a]: Color): Color => light < 1 ? [r * light, g * light, b * light, a] : [r + (1 - r) * (light - 1), g + (1 - g) * (light - 1), b + (1 - b) * (light - 1), a];
		body.paint(mask, typeof paint === 'function' ? (x, y) => brighter(paint(x, y)) : brighter(paint));
	}
	const line = stroke && paintOf(stroke.styled, theme, own, back, image);
	if (line) body.paint(coverage(strokes.map((part) => part.map(move)), width, height), line);
	return { frame, canvas: soften(body, effects, theme, extent[3] - frame.y, angle) };
}

/** Coverage of a shape made larger (or, for a negative size, smaller) by some pixels. */
function grown(mask: Float32Array, width: number, height: number, by: number): Float32Array {
	const away = distance(mask, width, height, by < 0);
	/** What lies beyond the canvas is not covered. */
	const rim = (i: number): number => Math.min(i % width, width - 1 - (i % width), Math.floor(i / width), height - 1 - Math.floor(i / width)) + 1;
	return away.map((value, i) => (by < 0 ? Math.max(0, Math.min(1, Math.min(value, rim(i)) + by + 0.5)) : Math.max(0, Math.min(1, by + 0.5 - value))));
}
function soften(body: Canvas, { glow, soft, reflection, shadow, own }: Effects, theme: Theme, floor: number, angle: number): Canvas {
	const { width, height } = body;
	const size = (node: XmlElement, name: string): number => number(node, name) * PICTURE_SCALE;
	const solid = (canvas: Canvas): Float32Array => canvas.opacity.map((value) => Math.min(1, value));
	let result = body;
	if (soft) {
		const radius = size(soft, 'rad');
		const inner = blurred(grown(solid(body).map((value) => Math.min(1, value * 2)), width, height, -radius * SOFT.shrink), width, height, radius * SOFT.blur);
		for (let i = 0; i < inner.length; i++) for (let k = 0; k < 4; k++) result.pixels[i * 4 + k]! *= inner[i]!;
	}
	if (glow) {
		const radius = size(glow, 'rad');
		const under = new Canvas(width, height);
		under.paint(blurred(grown(solid(result), width, height, radius * GLOW.grow), width, height, radius * GLOW.blur), colorOf(glow, theme, own) ?? stop('Colour is not known here'));
		under.draw(result);
		result = under;
	}
	if (shadow) {
		const under = new Canvas(width, height);
		under.paint(shifted(blurred(solid(result), width, height, size(shadow, 'blurRad') * SHADOW.blur), width, height, ...shadowShift(shadow, angle)), colorOf(shadow, theme, own) ?? stop('Colour is not known here'));
		under.draw(result);
		result = under;
	}
	return reflection ? reflected(result, reflection, floor + (glow ? size(glow, 'rad') : 0)) : result;
}
/** Shares of the radius of an effect. */
export const GLOW = { grow: 0.49, blur: 0.155 };
export const SOFT = { shrink: 0.94, blur: 1 / 3 };
export const SHADOW = { blur: 1 / 3 };

function shifted(mask: Float32Array, width: number, height: number, dx: number, dy: number): Float32Array {
	const [ix, iy] = [Math.floor(dx), Math.floor(dy)];
	const [fx, fy] = [dx - ix, dy - iy];
	const at = (x: number, y: number): number => (x < 0 || y < 0 || x >= width || y >= height ? 0 : mask[y * width + x]!);
	return mask.map((_, i) => {
		const [x, y] = [(i % width) - ix, Math.floor(i / width) - iy];
		return at(x, y) * (1 - fx) * (1 - fy) + at(x - 1, y) * fx * (1 - fy) + at(x, y - 1) * (1 - fx) * fy + at(x - 1, y - 1) * fx * fy;
	});
}
function reflected(source: Canvas, node: XmlElement, floor: number): Canvas {
	const { width, height } = source;
	const { opacity } = source;
	const top = Math.max(0, Math.floor(opacity.findIndex((value) => value > 0.004) / width));
	// The mirror lies at the lower edge; the share that fades counts from there.
	const bottom = Math.min(height, Math.ceil(floor));
	const edge = Math.round(bottom + number(node, 'dist') * PICTURE_SCALE);
	const [start, end, reach] = [number(node, 'stA', 100000) / 100000, number(node, 'endA') / 100000, (number(node, 'endPos', 100000) / 100000) * (bottom - top)];
	const result = new Canvas(width, height);
	for (let y = edge; y < height && y - edge < Math.min(reach, bottom); y++) {
		const strength = start + (end - start) * Math.min(1, (y + 0.5 - edge) / reach);
		const from = (bottom - 1 - (y - edge)) * width * 4;
		for (let i = 0; i < width * 4; i++) result.pixels[y * width * 4 + i] = source.pixels[from + i]! * strength;
	}
	const deviation = (number(node, 'blurRad') * PICTURE_SCALE) / 3;
	if (deviation > 0.5)
		for (let k = 0; k < 4; k++) {
			const channel = blurred(Float32Array.from({ length: width * height }, (_, i) => result.pixels[i * 4 + k]!), width, height, deviation);
			channel.forEach((value, i) => (result.pixels[i * 4 + k] = value));
		}
	result.draw(source);
	return result;
}
