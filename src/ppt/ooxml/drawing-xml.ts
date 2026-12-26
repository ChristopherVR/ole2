/**
 * Fill, line and colours of DrawingML (ECMA-376 part 1, 20.1), read and changed
 * inside the shape properties of an OOXML copy.
 *
 * @module ppt/ooxml/drawing-xml
 */

import { checkGradient, type PptGradientChange, type PptPatternName } from '../edit/fill-effects.js';
import type { PptArrowhead, PptArrowSize, PptFillChange, PptFillFormat, PptLineChange, PptLineDash, PptLineEnd, PptLineEndChange, PptLineFormat } from '../edit/shape-format.js';
import { refuse } from '../edit/text-body.js';
import { checkColor, type PptColor } from '../edit/text-format.js';
import { rgbOf } from '../edit/text-styles.js';
import { attribute, child, childrenNamed, cloneElement, element, elements, placeChild, removeChildren, setAttribute, type XmlElement } from './xml.js';

export const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** Children of p:spPr in schema order. */
export const FILLS = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'];
export const SHAPE_ORDER = ['a:xfrm', 'a:custGeom', 'a:prstGeom', ...FILLS, 'a:ln', 'a:effectLst', 'a:effectDag', 'a:scene3d', 'a:sp3d', 'a:extLst'];
const LINE_ORDER = [...FILLS, 'a:prstDash', 'a:custDash', 'a:round', 'a:bevel', 'a:miter', 'a:headEnd', 'a:tailEnd', 'a:extLst'];

/** An element that can stand under one of another namespace. */
export const drawing = (name: string, attributes: Readonly<Record<string, string | number | undefined>> = {}, children: Array<XmlElement | string> = []): XmlElement =>
	element(name, { 'xmlns:a': DRAWING, ...attributes }, children);

/** Scheme colours in the order of the binary colour scheme. */
const SCHEME = ['bg1', 'tx1', 'bg2', 'tx2', 'accent1', 'accent2', 'hlink', 'folHlink'];
const SCHEME_ALIASES: Readonly<Record<string, number>> = { lt1: 0, dk1: 1, lt2: 2, dk2: 3 };

export function colorXml(color: PptColor, opacity = 1): XmlElement {
	const { scheme, bgr } = checkColor(color);
	const alpha = opacity < 1 ? [element('a:alpha', { val: Math.round(opacity * 100000) })] : [];
	return scheme === undefined ? element('a:srgbClr', { val: rgbOf(bgr) }, alpha) : element('a:schemeClr', { val: SCHEME[scheme]! }, alpha);
}
export const solidXml = (color: PptColor, opacity = 1): XmlElement => drawing('a:solidFill', {}, [colorXml(color, opacity)]);

/** Colour and opacity of an element that holds one colour; no colour when it is computed or a system one. */
function readColor(owner: XmlElement | undefined, scheme?: readonly string[]): { color?: PptColor; opacity: number } {
	const node = owner && elements(owner)[0];
	if (!node) return { opacity: 1 };
	const alpha = attribute(child(node, 'a:alpha') ?? node, 'val');
	const opacity = child(node, 'a:alpha') && alpha ? Math.min(1, Math.max(0, Number(alpha) / 100000)) : 1;
	const value = attribute(node, 'val') ?? '';
	if (elements(node).some((item) => item.name !== 'a:alpha')) return { opacity };
	if (node.name === 'a:srgbClr' && /^[\da-f]{6}$/i.test(value)) return { color: { rgb: value.toUpperCase() }, opacity };
	const index = node.name === 'a:schemeClr' ? (SCHEME_ALIASES[value] ?? SCHEME.indexOf(value)) : -1;
	if (index < 0) return { opacity };
	const rgb = scheme?.[index];
	return { color: rgb ? { scheme: index, rgb } : { scheme: index }, opacity };
}

/** OOXML names of the preset patterns. */
export const PATTERN_NAMES: Readonly<Record<PptPatternName, string>> = {
	percent5: 'pct5', percent10: 'pct10', percent20: 'pct20', percent25: 'pct25', percent30: 'pct30', percent40: 'pct40', percent50: 'pct50',
	percent60: 'pct60', percent70: 'pct70', percent75: 'pct75', percent80: 'pct80', percent90: 'pct90',
	darkHorizontal: 'dkHorz', darkVertical: 'dkVert', darkDownwardDiagonal: 'dkDnDiag', darkUpwardDiagonal: 'dkUpDiag',
	smallCheckerBoard: 'smCheck', trellis: 'trellis', lightHorizontal: 'ltHorz', lightVertical: 'ltVert',
	lightDownwardDiagonal: 'ltDnDiag', lightUpwardDiagonal: 'ltUpDiag', smallGrid: 'smGrid', dottedDiamond: 'dotDmnd',
	wideDownwardDiagonal: 'wdDnDiag', wideUpwardDiagonal: 'wdUpDiag', dashedUpwardDiagonal: 'dashUpDiag', dashedDownwardDiagonal: 'dashDnDiag',
	narrowVertical: 'narVert', narrowHorizontal: 'narHorz', dashedVertical: 'dashVert', dashedHorizontal: 'dashHorz',
	largeConfetti: 'lgConfetti', largeGrid: 'lgGrid', horizontalBrick: 'horzBrick', largeCheckerBoard: 'lgCheck', smallConfetti: 'smConfetti',
	zigZag: 'zigZag', solidDiamond: 'solidDmnd', diagonalBrick: 'diagBrick', outlinedDiamond: 'openDmnd', plaid: 'plaid', sphere: 'sphere',
	weave: 'weave', dottedGrid: 'dotGrid', divot: 'divot', shingle: 'shingle', wave: 'wave',
};

/**
 * The binary format gives its one opacity to the start colour of a plain gradient of
 * two colours, and to the last stop of one with a list of stops. It fades along the
 * others (measured in PowerPoint).
 */
function gradientXml(gradient: PptGradientChange, opacity: number): XmlElement {
	const stops = checkGradient(gradient);
	const { shape = 'linear', angle = 0, scaled = true, center } = gradient;
	const edge = (value: number): number => Math.round(value * 100000);
	const plain = stops.length === 2 && stops.some(({ position }) => position === 0) && stops.some(({ position }) => position === 1);
	const strength = (at: number): number => 1 - (1 - opacity) * (plain ? 1 - at : at);
	const { x, y } = center ?? { x: 0, y: 0 };
	return drawing('a:gradFill', { rotWithShape: 1 }, [
		element('a:gsLst', {}, stops.map((stop) => element('a:gs', { pos: edge(stop.position) }, [colorXml(stop.color, strength(stop.position))]))),
		shape === 'linear'
			? element('a:lin', { ang: Math.round((((angle % 360) + 360) % 360) * 60000), scaled: scaled ? 1 : 0 })
			: element('a:path', { path: shape === 'shape' || shape === 'circle' ? shape : 'rect' }, [element('a:fillToRect', { l: edge(x), t: edge(y), r: edge(1 - x), b: edge(1 - y) })]),
	]);
}

const fillOf = (owner: XmlElement): XmlElement | undefined => elements(owner).find((item) => FILLS.includes(item.name));
/** Colour that the theme gives through the style of the shape. */
function styleColor(style: XmlElement | undefined, reference: string): XmlElement | undefined {
	const node = child(style, reference);
	return node && attribute(node, 'idx') !== '0' ? node : undefined;
}
function placeFill(owner: XmlElement, fill: XmlElement, order: readonly string[]): void {
	const old = fillOf(owner);
	if (old) owner.children[owner.children.indexOf(old)] = fill;
	else placeChild(owner, fill, order);
}
/** Set the opacity of the solid colour that applies now. */
function fade(owner: XmlElement, style: XmlElement | undefined, opacity: number, order: readonly string[]): void {
	const current = fillOf(owner);
	if (current && current.name !== 'a:solidFill') refuse('Only a solid colour of an OOXML copy can take an opacity');
	const color = elements(current ?? style ?? refuse('OOXML copy states no colour to fade'))[0];
	if (!color) refuse('OOXML copy states no colour to fade');
	const next = cloneElement(color!);
	removeChildren(next, ['a:alpha']);
	if (opacity < 1) next.children.push(element('a:alpha', { val: Math.round(opacity * 100000) }));
	placeFill(owner, drawing('a:solidFill', {}, [next]), order);
}
/** PowerPoint fades both colours of a pattern alike. */
function fadePattern(pattern: XmlElement, opacity: number): void {
	for (const color of elements(pattern).flatMap(elements)) {
		removeChildren(color, ['a:alpha']);
		if (opacity < 1) color.children.push(element('a:alpha', { val: Math.round(opacity * 100000) }));
		color.empty = false;
	}
}
const opacityOf = (owner: XmlElement | undefined): number => readColor(owner).opacity;
const checkOpacity = (value: number): number => (typeof value === 'number' && value >= 0 && value <= 1 ? value : refuse('Opacity must be 0 to 1'));

/** Apply a fill change to p:spPr or a:tcPr. A picture needs its relationship identifier. */
export function writeFillXml(owner: XmlElement, style: XmlElement | undefined, change: PptFillChange, picture?: string, order: readonly string[] = SHAPE_ORDER): void {
	const { visible, type, color, backColor, opacity, gradient, pattern } = change;
	if (opacity !== undefined) checkOpacity(opacity);
	const old = fillOf(owner);
	if (gradient) placeFill(owner, gradientXml(gradient, opacity ?? 1), order);
	else if (pattern || backColor || (color && old?.name === 'a:pattFill' && type === undefined)) {
		if (!pattern && old?.name !== 'a:pattFill') refuse('Only a pattern has a background colour');
		const name = pattern ? PATTERN_NAMES[pattern] : attribute(old!, 'prst');
		if (!name) refuse('Unknown pattern');
		const colorOf = (key: string, value: PptColor | undefined, fallback: string): XmlElement =>
			element(key, {}, value ? [colorXml(value, opacity ?? opacityOf(old && child(old, key)))] : (old && child(old, key)?.children) || [colorXml({ rgb: fallback }, opacity)]);
		const next = drawing('a:pattFill', { prst: name }, [colorOf('a:fgClr', color, '000000'), colorOf('a:bgClr', backColor, 'FFFFFF')]);
		if (opacity !== undefined) fadePattern(next, opacity);
		placeFill(owner, next, order);
	} else if (picture) {
		const image = element('a:blip', { 'xmlns:r': RELATIONSHIPS, 'r:embed': picture }, opacity !== undefined && opacity < 1 ? [element('a:alphaModFix', { amt: Math.round(opacity * 100000) })] : []);
		placeFill(owner, drawing('a:blipFill', { dpi: 0, rotWithShape: 1 }, [image, element('a:srcRect'), change.picture?.tile ? element('a:tile', { tx: 0, ty: 0, sx: 100000, sy: 100000, flip: 'none', algn: 'tl' }) : element('a:stretch', {}, [element('a:fillRect')])]), order);
	} else if (color || type === 'solid') {
		const now = old?.name === 'a:solidFill' ? readColor(old) : { opacity: 1 };
		placeFill(owner, solidXml(color ?? now.color ?? { rgb: 'FFFFFF' }, opacity ?? now.opacity), order);
	} else if (visible && old?.name === 'a:noFill') {
		owner.children = owner.children.filter((item) => item !== old);
		if (!styleColor(style, 'a:fillRef')) placeFill(owner, solidXml({ rgb: 'FFFFFF' }), order);
	}
	const faded = fillOf(owner);
	if (opacity !== undefined && !color && !backColor && !picture && !pattern && !gradient && type === undefined && faded?.name === 'a:pattFill') fadePattern(faded, opacity);
	else if (opacity !== undefined && !color && !backColor && !picture && !pattern && !gradient && type === undefined) fade(owner, styleColor(style, 'a:fillRef'), opacity, order);
	if (visible === false) placeFill(owner, drawing('a:noFill'), order);
}
export function readFillXml(owner: XmlElement, style: XmlElement | undefined, scheme?: readonly string[]): PptFillFormat {
	const fill = fillOf(owner);
	if (!fill) {
		const themed = styleColor(style, 'a:fillRef');
		return Object.freeze({ visible: themed !== undefined, type: 'solid', ...readColor(themed, scheme) });
	}
	if (fill.name === 'a:gradFill') {
		const stops = childrenNamed(child(fill, 'a:gsLst') ?? fill, 'a:gs').map((stop) => ({ position: Number(attribute(stop, 'pos')) / 100000, ...readColor(stop, scheme) }));
		const linear = child(fill, 'a:lin');
		const target = child(child(fill, 'a:path'), 'a:fillToRect');
		const complete = stops.every((stop) => stop.color);
		const path = attribute(child(fill, 'a:path') ?? fill, 'path');
		const center = target && { center: { x: Number(attribute(target, 'l') ?? 0) / 100000, y: Number(attribute(target, 't') ?? 0) / 100000 } };
		const shape = linear ? ({ shape: 'linear', angle: Number(attribute(linear, 'ang') ?? 0) / 60000, ...(attribute(linear, 'scaled') === '1' ? {} : { scaled: false }) } as const)
			: path === 'rect' ? ({ shape: 'rectangular', ...center } as const) : path === 'shape' || path === 'circle' ? ({ shape: path, ...center } as const) : undefined;
		return Object.freeze({ visible: true, type: 'gradient', opacity: 1, ...(shape && complete && stops.length ? { gradient: Object.freeze({ ...shape, stops: stops.map(({ position, color }) => ({ position, color: color! })) }) } : {}) });
	}
	if (fill.name === 'a:pattFill') {
		const name = (Object.keys(PATTERN_NAMES) as PptPatternName[]).find((key) => PATTERN_NAMES[key] === attribute(fill, 'prst'));
		const { color, opacity } = readColor(child(fill, 'a:fgClr'), scheme);
		const back = readColor(child(fill, 'a:bgClr'), scheme).color;
		return Object.freeze({ visible: true, type: 'pattern', opacity, ...(color ? { color } : {}), ...(back ? { backColor: back } : {}), ...(name ? { pattern: name } : {}) });
	}
	if (fill.name === 'a:blipFill') return Object.freeze({ visible: true, type: child(fill, 'a:tile') ? 'texture' : 'picture', opacity: 1 });
	return Object.freeze({ visible: fill.name === 'a:solidFill', type: 'solid', ...readColor(fill.name === 'a:solidFill' ? fill : undefined, scheme) });
}

const DASHES: Readonly<Record<PptLineDash, string>> = {
	solid: 'solid', systemDash: 'sysDash', systemDot: 'sysDot', systemDashDot: 'sysDashDot', systemDashDotDot: 'sysDashDotDot', dot: 'dot', dash: 'dash',
	longDash: 'lgDash', dashDot: 'dashDot', longDashDot: 'lgDashDot', longDashDotDot: 'lgDashDotDot',
};
const ARROWS: Readonly<Record<PptArrowhead, string>> = { none: 'none', triangle: 'triangle', stealth: 'stealth', diamond: 'diamond', oval: 'oval', open: 'arrow' };
const SIZES: Readonly<Record<PptArrowSize, string>> = { small: 'sm', medium: 'med', large: 'lg' };
const known = <T extends string>(names: Readonly<Record<T, string>>, value: T, what: string): string => (Object.hasOwn(names, value) ? names[value] : refuse(`Unknown ${what}`));
const named = <T extends string>(names: Readonly<Record<T, string>>, value: string | undefined): T | undefined => (Object.keys(names) as T[]).find((key) => names[key] === value);

/** Apply a line change to a:ln, or to a border of a table cell with the same content. */
export function writeLineXml(line: XmlElement, style: XmlElement | undefined, change: PptLineChange): void {
	const { visible, color, widthPoints, dash, opacity, start, end } = change;
	if (widthPoints !== undefined) setAttribute(line, 'w', typeof widthPoints === 'number' && widthPoints >= 0 && widthPoints <= 1584 ? Math.round(widthPoints * 12700) : refuse('Line width must be 0 to 1584 points'));
	const old = fillOf(line);
	if (color) placeFill(line, solidXml(color, opacity === undefined ? (old?.name === 'a:solidFill' ? readColor(old).opacity : 1) : checkOpacity(opacity)), LINE_ORDER);
	else if (visible && old?.name === 'a:noFill') {
		line.children = line.children.filter((item) => item !== old);
		if (!styleColor(style, 'a:lnRef')) placeFill(line, solidXml({ rgb: '000000' }), LINE_ORDER);
	}
	if (opacity !== undefined && !color) fade(line, styleColor(style, 'a:lnRef'), checkOpacity(opacity), LINE_ORDER);
	if (dash !== undefined) {
		removeChildren(line, ['a:custDash']);
		placeChild(line, drawing('a:prstDash', { val: known(DASHES, dash, 'line dash') }), LINE_ORDER);
	}
	for (const [name, next] of [['a:headEnd', start], ['a:tailEnd', end]] as const) if (next !== undefined) writeEnd(line, name, next);
	if (visible === false) placeFill(line, drawing('a:noFill'), LINE_ORDER);
}
function writeEnd(line: XmlElement, name: string, change: PptLineEndChange | null): void {
	const node = child(line, name) ?? drawing(name);
	const { type, width, length } = change ?? { type: 'none' as const };
	if (type !== undefined) setAttribute(node, 'type', known(ARROWS, type, 'arrowhead'));
	if (width !== undefined) setAttribute(node, 'w', known(SIZES, width, 'arrowhead size'));
	if (length !== undefined) setAttribute(node, 'len', known(SIZES, length, 'arrowhead size'));
	placeChild(line, node, LINE_ORDER);
}
function readEnd(line: XmlElement | undefined, name: string): PptLineEnd | undefined {
	const node = child(line, name);
	const type = node && named(ARROWS, attribute(node, 'type'));
	if (!type || type === 'none') return undefined;
	return Object.freeze({ type, width: named(SIZES, attribute(node, 'w')) ?? 'medium', length: named(SIZES, attribute(node, 'len')) ?? 'medium' });
}
/** `widths` are the line widths of the theme in EMU. */
export function readLineXml(line: XmlElement | undefined, style: XmlElement | undefined, scheme?: readonly string[], widths: readonly number[] = []): PptLineFormat {
	const themed = styleColor(style, 'a:lnRef');
	const fill = line && fillOf(line);
	const width = line && attribute(line, 'w');
	const start = readEnd(line, 'a:headEnd');
	const end = readEnd(line, 'a:tailEnd');
	const source = fill ? (fill.name === 'a:solidFill' ? fill : undefined) : themed;
	return Object.freeze({
		visible: fill ? fill.name !== 'a:noFill' : themed !== undefined,
		...readColor(source, scheme),
		widthPoints: (width ? Number(width) : (widths[Number(themed && attribute(themed, 'idx')) - 1] ?? 9525)) / 12700,
		dash: named(DASHES, attribute(child(line, 'a:prstDash') ?? element('a:prstDash'), 'val')) ?? 'solid',
		...(start ? { start } : {}),
		...(end ? { end } : {}),
	});
}
