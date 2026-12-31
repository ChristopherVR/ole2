/**
 * Draws SmartArt from its drawing part as an enhanced metafile, which keeps
 * the text as text. Shadows, glow, soft edges and bevels are drawn as in charts;
 * reflections, turned views and the depth of solid bodies are left out.
 *
 * @module ppt/render/diagram-picture
 */

import { boundsOf, isStyled, styled as withEffects, type Fill, type PlainFill } from '../../chart-picture/paint.js';
import { EmfCanvas, lineHeight, type Stroke, type TextStyle } from '../../chart-picture/emf-canvas.js';
import { effectsOf, type XlsChartEffects } from '../../legacy-excel-chart-effects.js';
import { linesOf, style as styleOf, widthOf, type Look, type Piece } from '../../object-picture/text-lines.js';
import { patternRows, type PptPatternName } from '../edit/fill-effects.js';
import { PATTERN_NAMES } from '../ooxml/drawing-xml.js';
import { attribute, child, childrenNamed, element, elements, textOf, type XmlElement } from '../ooxml/xml.js';
import { arrowhead, type ArrowSize, type Arrowhead } from './arrowheads.js';
import type { Point } from './outlines.js';
import { DASHES, drawShape, fillIn, outlinesOf, PICTURE_SCALE, styled, Undrawable, type Styled } from './shape-picture.js';
import { colorOf, hexOf, type Color, type Theme } from './theme.js';

const POINT = 12700;
const number = (node: XmlElement | undefined, name: string, standard = 0): number => {
	const value = node && attribute(node, name);
	return value === undefined || !Number.isFinite(Number(value)) ? standard : Number(value);
};
/** A metafile has no transparency, so a colour is mixed with white. */
const onWhite = ([r, g, b, a]: Color): string => hexOf([1 - a + r * a, 1 - a + g * a, 1 - a + b * a, 1]);

interface Box {
	x: number;
	y: number;
	width: number;
	height: number;
	/** Clockwise degrees. */
	rotation: number;
}
const boxOf = (frame: XmlElement | undefined): Box => {
	const [off, ext] = [child(frame, 'a:off'), child(frame, 'a:ext')];
	return { x: number(off, 'x') / POINT, y: number(off, 'y') / POINT, width: number(ext, 'cx') / POINT, height: number(ext, 'cy') / POINT, rotation: number(frame, 'rot') / 60000 };
};

function fillOf({ node, own }: Styled, theme: Theme): PlainFill | undefined {
	if (!node || node.name === 'a:noFill') return undefined;
	const hex = (owner: XmlElement | undefined): string => {
		const color = colorOf(owner, theme, own);
		return color ? onWhite(color) : 'C0C0C0';
	};
	if (node.name === 'a:gradFill') {
		const stops = childrenNamed(child(node, 'a:gsLst') ?? node, 'a:gs').map((item) => ({ position: number(item, 'pos') / 100000, rgb: hex(item) })).sort((a, b) => a.position - b.position);
		if (!stops.length) return undefined;
		const line = child(node, 'a:lin');
		if (line) return { stops, angle: number(line, 'ang') / 60000 };
		const target = child(child(node, 'a:path'), 'a:fillToRect');
		return { stops, center: { x: number(target, 'l') / 100000, y: number(target, 't') / 100000 } };
	}
	if (node.name === 'a:pattFill') {
		const name = (Object.keys(PATTERN_NAMES) as PptPatternName[]).find((item) => PATTERN_NAMES[item] === attribute(node, 'prst'));
		return name ? { rows: patternRows(name), rgb: hex(child(node, 'a:fgClr')), back: hex(child(node, 'a:bgClr')) } : hex(child(node, 'a:fgClr'));
	}
	return node.name === 'a:solidFill' ? hex(node) : 'E0E0E0';
}
function strokeOf(properties: XmlElement, style: XmlElement | undefined, theme: Theme): Stroke | undefined {
	const line = child(properties, 'a:ln');
	const themed = styled(style, 'a:lnRef', theme.lines, theme);
	const own = fillIn(line);
	const fill = fillOf(own ? { node: own } : { node: fillIn(themed.node), own: themed.own }, theme);
	if (fill === undefined) return undefined;
	const width = Math.max(0.25, number(line, 'w', number(themed.node, 'w', 9525)) / POINT);
	const dash = DASHES[attribute(child(line, 'a:prstDash') ?? properties, 'val') ?? ''];
	return { rgb: typeof fill === 'string' ? fill : 'stops' in fill ? fill.stops[0]!.rgb : '808080', width, ...(dash ? { dash: dash.map((length) => length * width) } : {}) };
}

const heads = (properties: XmlElement, style: XmlElement | undefined, theme: Theme): { head: Arrowhead | undefined; tail: Arrowhead | undefined } => {
	const lines = [child(properties, 'a:ln'), styled(style, 'a:lnRef', theme.lines, theme).node];
	const read = (name: string): Arrowhead | undefined => {
		const end = lines.map((line) => child(line, name)).find(Boolean);
		const type = (end && attribute(end, 'type')) ?? 'none';
		const size = (key: string): ArrowSize => ((end && attribute(end, key)) ?? 'med') as ArrowSize;
		return type === 'none' ? undefined : { kind: type as Arrowhead['kind'], width: size('w'), length: size('len') };
	};
	return { head: read('a:headEnd'), tail: read('a:tailEnd') };
};

/** Effects of a shape in the form of the chart pictures, and whether these leave something out. */
function effectsIn(properties: XmlElement, style: XmlElement | undefined, theme: Theme): { effects: XlsChartEffects | undefined; complete: boolean } {
	const themed = styled(style, 'a:effectRef', theme.effects, theme);
	const find = (name: string): XmlElement | undefined => child(properties, name) ?? child(themed.node, name);
	/** Colours of the theme and of the reference as plain ones. */
	const plain = (node: XmlElement): XmlElement => {
		const color = colorOf(node, theme, themed.own);
		return color ? { ...node, children: [element('a:srgbClr', { val: hexOf(color) }, [element('a:alpha', { val: Math.round(color[3] * 100000) })])] } : node;
	};
	const [list, scene, solid] = [find('a:effectLst'), find('a:scene3d'), find('a:sp3d')];
	const camera = child(scene, 'a:camera');
	const size = (name: string): number => number(solid, name);
	const complete = !(child(properties, 'a:effectDag') || child(list, 'a:reflection') || (camera && (attribute(camera, 'prst') !== 'orthographicFront' || child(camera, 'a:rot'))) || size('extrusionH') || size('contourW') || size('z'));
	const known = elements(list ?? properties).filter((item) => ['a:outerShdw', 'a:innerShdw', 'a:glow', 'a:softEdge'].includes(item.name));
	const effects = effectsOf(element('a:spPr', {}, [element('a:effectLst', {}, list ? known.map((item) => (item.name === 'a:softEdge' ? item : plain(item))) : []), ...(scene ? [scene] : []), ...(solid ? [solid] : [])]), []);
	return { effects, complete };
}

interface Line {
	pieces: Piece[];
	x: number;
	/** Distance of the baseline from the top of the text. */
	baseline: number;
}
/** Lines of a text body with their places inside its box, and the height that they need. */
function layoutText(body: XmlElement, box: Box, font: { face: string; rgb: string }, theme: Theme): { lines: Line[]; height: number; cut: boolean } {
	const settings = child(body, 'a:bodyPr');
	const inset = (name: string, standard: number): number => number(settings, name, standard) / POINT;
	const [left, right] = [inset('lIns', 91440), inset('rIns', 91440)];
	const room = attribute(settings ?? body, 'wrap') === 'none' ? undefined : Math.max(1, box.width - left - right);
	const lines: Line[] = [];
	let cut = false;
	let y = 0;
	for (const [index, paragraph] of childrenNamed(body, 'a:p').entries()) {
		const format = child(paragraph, 'a:pPr');
		const looks = (properties: XmlElement | undefined): Look => {
			const face = child(properties, 'a:latin');
			const name = face && attribute(face, 'typeface');
			const color = fillIn(properties);
			const rgb = color && colorOf(color, theme);
			const flag = (key: string): boolean => ['1', 'true'].includes((properties && attribute(properties, key)) ?? '');
			return {
				name: name && !name.startsWith('+') ? name : name === '+mj-lt' ? (theme.fonts.major ?? font.face) : font.face,
				size: number(properties, 'sz', 1800) / 100,
				bold: flag('b'),
				italic: flag('i'),
				underline: ['none', undefined].includes((properties && attribute(properties, 'u')) ?? undefined) ? 'none' : 'single',
				strike: false,
				script: 'none',
				rgb: rgb ? onWhite(rgb) : font.rgb,
			};
		};
		const pieces = elements(paragraph).flatMap((item): Piece[] => {
			if (item.name === 'a:br') return [{ text: '\n', look: looks(child(item, 'a:rPr')) }];
			return item.name === 'a:r' || item.name === 'a:fld' ? [{ text: childrenNamed(item, 'a:t').map(textOf).join(''), look: looks(child(item, 'a:rPr')) }] : [];
		});
		const look = pieces[0]?.look ?? looks(child(paragraph, 'a:endParaRPr'));
		const spacing = (name: string): number => {
			const value = child(format, name);
			const points = child(value, 'a:spcPts');
			return points ? number(points, 'val') / 100 : (number(child(value, 'a:spcPct'), 'val') / 100000) * look.size * lineHeight(look.name);
		};
		const [margin, indent] = [number(format, 'marL') / POINT, number(format, 'indent') / POINT];
		const share = child(format, 'a:lnSpc') ? number(child(child(format, 'a:lnSpc'), 'a:spcPct'), 'val', 100000) / 100000 : 1;
		if (index) y += spacing('a:spcBef');
		const bullet = child(format, 'a:buChar');
		cut ||= room !== undefined && pieces.some((item) => item.text.split(/[\s\u2e80-\uffff]+/).some((word) => widthOf(word, item.look) > room - margin));
		for (const [i, line] of linesOf(pieces, room === undefined ? undefined : Math.max(1, room - margin)).entries()) {
			const size = Math.max(...line.map((item) => item.look.size), line.length ? 0 : look.size);
			const height = size * lineHeight(look.name) * share;
			const width = line.reduce((sum, item) => sum + widthOf(item.text, item.look), 0);
			const align = attribute(format ?? paragraph, 'algn') ?? 'l';
			const free = Math.max(0, (room ?? width) - margin - width);
			const x = left + margin + (align === 'ctr' ? free / 2 : align === 'r' ? free : 0);
			const baseline = y + height * 0.8;
			if (bullet && !i) lines.push({ pieces: [{ text: attribute(bullet, 'char') ?? '•', look }], x: x + indent, baseline });
			lines.push({ pieces: line, x, baseline });
			y += height;
		}
		y += spacing('a:spcAft');
	}
	// The space after the last paragraph does not count.
	const last = childrenNamed(body, 'a:p').at(-1);
	const after = number(child(child(child(last, 'a:pPr'), 'a:spcAft'), 'a:spcPct'), 'val') / 100000;
	const tail = after ? after * (number(child(elements(last ?? body).find((item) => item.name === 'a:r'), 'a:rPr'), 'sz', 1800) / 100) * lineHeight(font.face) : 0;
	return { lines, height: Math.max(0, y - tail), cut };
}
/** Whether the text of a drawn shape has room in it, with every word on one line. */
export function textFits(shape: XmlElement, theme: Theme): boolean {
	const body = child(shape, 'dsp:txBody');
	if (!body) return true;
	const box = boxOf(child(shape, 'dsp:txXfrm') ?? child(child(shape, 'dsp:spPr'), 'a:xfrm'));
	const settings = child(body, 'a:bodyPr');
	const { height, cut } = layoutText(body, box, { face: theme.fonts.minor ?? 'Arial', rgb: '000000' }, theme);
	return !cut && height <= box.height - (number(settings, 'tIns', 45720) + number(settings, 'bIns', 45720)) / POINT + 0.5;
}

/** Width in points of the outline of a drawn shape; 0 without one. */
export const outlineWidth = (shape: XmlElement, theme: Theme): number => {
	const properties = child(shape, 'dsp:spPr');
	return (properties && strokeOf(properties, child(shape, 'dsp:style'), theme)?.width) || 0;
};

/**
 * The drawing as an EMF file. `area` is what the picture shows, in points from
 * the corner of the graphic. `exact` is false when something was left out.
 */
export function drawDiagram(shapes: readonly XmlElement[], theme: Theme, area: { x: number; y: number; width: number; height: number }, image: (id: string) => Uint8Array | undefined = () => undefined): { file: Uint8Array; exact: boolean } {
	if (!(area.width > 0 && area.height > 0 && area.width < 10000 && area.height < 10000)) throw new Undrawable('Graphic has no usable size');
	const canvas = new EmfCanvas(area.width, area.height);
	let exact = true;
	for (const shape of shapes) {
		const properties = child(shape, 'dsp:spPr');
		if (!properties) continue;
		const style = child(shape, 'dsp:style');
		const box = boxOf(child(properties, 'a:xfrm'));
		const own = fillIn(properties);
		if (own?.name === 'a:blipFill' && drawPicture(canvas, properties, style, theme, area, image)) {
			drawText(canvas, shape, box, area, style, theme);
			continue;
		}
		if (own?.name === 'a:blipFill') exact = false;
		const { effects, complete } = effectsIn(properties, style, theme);
		exact &&= complete;
		const flips = ['flipH', 'flipV'].map((name) => (['1', 'true'].includes(attribute(child(properties, 'a:xfrm')!, name) ?? '') ? -1 : 1)) as [number, number];
		const place = turned(box, area, flips);
		const base = fillOf(own ? { node: own } : styled(style, 'a:fillRef', theme.fills, theme), theme);
		const fill: Fill | undefined = base === undefined ? undefined : withEffects(base, 1, effects);
		const stroke = strokeOf(properties, style, theme);
		const ends = heads(properties, style, theme);
		let outlines;
		try {
			outlines = outlinesOf(properties, box.width, box.height);
		} catch (error) {
			if (!(error instanceof Undrawable)) throw error;
			exact = false;
			outlines = outlinesOf({ ...properties, children: [RECTANGLE] }, box.width, box.height);
		}
		// The shadows of all parts of a shape lie behind it.
		canvas.layered(() => { for (const outline of outlines) {
			const points = outline.points.map(place);
			const line = outline.stroked ? stroke : undefined;
			if (outline.filled && fill !== undefined) canvas.polygon(points, fill, isStyled(fill) && outline.closed ? line : undefined, boundsOf(points));
			if (!line || (outline.filled && fill !== undefined && isStyled(fill) && outline.closed)) continue;
			if (outline.closed) {
				canvas.polygon(points, undefined, line);
				continue;
			}
			let rest: readonly Point[] = points;
			const tips: Point[][] = [];
			for (const [end, back] of [[ends.tail, false], [ends.head, true]] as const) {
				if (!end || rest.length < 2) continue;
				const found = arrowhead(back ? [...rest].reverse() : rest, end, line.width);
				tips.push(...found.areas);
				rest = back ? found.rest.reverse() : found.rest;
			}
			canvas.polyline(rest, line);
			for (const tip of tips) canvas.polygon(tip, line.rgb);
		} });
		drawText(canvas, shape, box, area, style, theme);
	}
	return { file: canvas.toBytes(), exact };
}
/** Lay a shape that is filled with a picture over the metafile, as pixels. False when it cannot be drawn. */
function drawPicture(canvas: EmfCanvas, properties: XmlElement, style: XmlElement | undefined, theme: Theme, area: { x: number; y: number }, image: (id: string) => Uint8Array | undefined): boolean {
	const shape = element('p:sp', {}, [{ ...properties, name: 'p:spPr', head: properties.head.replace(/^[^\s/]+/, 'p:spPr') }, ...(style ? [{ ...style, name: 'p:style', head: style.head.replace(/^[^\s/]+/, 'p:style') }] : [])]);
	try {
		const { frame, canvas: drawn } = drawShape({ shape, theme, image }, true);
		const scale = PICTURE_SCALE * POINT;
		return canvas.laid({ width: drawn.width, height: drawn.height, rgba: drawn.toRgba() }, { x: frame.x / scale - area.x, y: frame.y / scale - area.y, w: drawn.width / scale, h: drawn.height / scale });
	} catch (error) {
		if (error instanceof Undrawable) return false;
		throw error;
	}
}
const RECTANGLE: XmlElement = { name: 'a:prstGeom', head: 'a:prstGeom prst="rect"', children: [], empty: true };
/** Leads from inside an upright box to its place on the picture. */
function turned({ x, y, width, height, rotation }: Box, area: { x: number; y: number }, [fx, fy]: readonly [number, number] = [1, 1]): (point: Point) => Point {
	const angle = (rotation * Math.PI) / 180;
	const [sin, cos] = [Math.sin(angle), Math.cos(angle)];
	return ([px, py]) => {
		const [u, v] = [(px - width / 2) * fx, (py - height / 2) * fy];
		return [x + width / 2 + u * cos - v * sin - area.x, y + height / 2 + u * sin + v * cos - area.y];
	};
}
function drawText(canvas: EmfCanvas, shape: XmlElement, box: Box, area: { x: number; y: number }, style: XmlElement | undefined, theme: Theme): void {
	const body = child(shape, 'dsp:txBody');
	if (!body) return;
	const frame = child(shape, 'dsp:txXfrm');
	const text = frame ? boxOf(frame) : box;
	// The box of the text turns back what the shape turned.
	const rotation = frame ? text.rotation + box.rotation : box.rotation;
	const reference = child(style, 'a:fontRef');
	const color = colorOf(reference, theme);
	const dark = theme.colors.get('tx1') ?? '000000';
	const font = { face: (reference && attribute(reference, 'idx') === 'major' ? theme.fonts.major : theme.fonts.minor) ?? 'Arial', rgb: color ? onWhite(color) : dark };
	const { lines, height } = layoutText(body, text, font, theme);
	const settings = child(body, 'a:bodyPr');
	const [top, bottom] = [number(settings, 'tIns', 45720) / POINT, number(settings, 'bIns', 45720) / POINT];
	const anchor = (settings && attribute(settings, 'anchor')) ?? 't';
	const free = text.height - top - bottom - height;
	const start = top + (anchor === 'ctr' ? free / 2 : anchor === 'b' ? free : 0);
	const place = turned({ ...text, rotation }, area);
	for (const { pieces, x, baseline } of lines) {
		let at = x;
		for (const { text: value, look } of pieces) {
			const [px, py] = place([at, start + baseline]);
			const how: TextStyle = { ...styleOf(look), ...(rotation % 360 ? { angle: -rotation } : {}) };
			canvas.text(value, px, py, how);
			at += widthOf(value, look);
		}
	}
}
