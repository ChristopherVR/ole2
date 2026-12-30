/**
 * What the pictures of worksheets need to know about shapes beyond the public
 * model: shadows ([MS-ODRAW] 2.3.13), glow, soft edges, and the picture of a fill.
 * Excel 2007 and later keep the finer points in a copy of the shape as DrawingML.
 *
 * @module object-picture/shape-looks
 */

import { effectsOf, type XlsChartGlow, type XlsChartShadow } from '../legacy-excel-chart-effects.js';
import type { ArtNode, XlsDrawingGroup } from '../legacy-excel-drawing.js';
import { readStoredPicture } from '../legacy-excel-object-read.js';
import { copyInUse } from '../legacy-excel-shape-copy.js';
import { resolved } from '../legacy-excel-shape-read.js';
import type { XlsRec } from '../legacy-excel-stream-model.js';
import { readFill, readLine, type PptLineFormat } from '../ppt/edit/shape-format.js';
import { shapeColor } from '../ppt/edit/shape-colors.js';
import { getProp, getProps, PROP } from '../ppt/edit/shape-props.js';
import { attribute, child, type XmlElement } from '../ppt/ooxml/xml.js';
import type { PictureChange } from './picture-paint.js';
import type { Shadow } from './shadows.js';

/** A picture in a fill, or the settings of a picture that only the copy holds. */
export interface FillPicture {
	readonly data: Uint8Array;
	readonly change: PictureChange;
	/** Repeated from a corner, edge or the middle of the shape, instead of stretched over it. */
	readonly tile?: { readonly scaleX: number; readonly scaleY: number; readonly x: number; readonly y: number; readonly align: string };
	/** Distances from the edges of the shape, in parts of its size. */
	readonly inset?: Sides;
	/** Parts of the picture that are cut off. */
	readonly crop?: Sides;
}
export interface Sides {
	readonly left: number;
	readonly top: number;
	readonly right: number;
	readonly bottom: number;
}
export interface ShapeLooks {
	/** From the back to the front. */
	readonly shadows: readonly Shadow[];
	readonly inner?: XlsChartShadow;
	readonly glow?: XlsChartGlow;
	/** Points along the edges that fade out. */
	readonly softEdge?: number;
	readonly picture?: FillPicture;
	/** Outline of a picture, which other shapes state in the public model. */
	readonly frame?: PptLineFormat;
	/** The outline has round corners and ends. Excel draws pointed ones unless a file asks for these. */
	readonly roundLine?: boolean;
	/** Opacity of a picture. */
	readonly opacity?: number;
}
/** Whether the looks need more than what an empty picture has behind it. */
export const isSeeThrough = ({ shadows, inner, glow, softEdge }: ShapeLooks): boolean => shadows.length > 0 || !!(inner ?? glow ?? softEdge);
export interface LooksContext {
	readonly globals: readonly XlsRec[];
	readonly group: XlsDrawingGroup;
	readonly palette: readonly string[];
	readonly theme: readonly string[] | undefined;
}

const EMU = 12700;
const FIXED = 65536;
const DEFAULT_OFFSET = 25400;
const S = { type: 0x200, color: 0x201, second: 0x202, opacity: 0x204, x: 0x205, y: 0x206, secondX: 0x207, secondY: 0x208, scaleX: 0x209, skewX: 0x20a, skewY: 0x20b, scaleY: 0x20c, perspectiveY: 0x20e, originX: 0x210, originY: 0x211, blur: 0x21c, flags: 0x23f } as const;
const ON = 2;
const DOUBLE = 1;
const EMBOSSED = 5;
/** Shadows in perspective, which Excel 2007 and later draw without it. */
const FLATTENED = { perspective: -16, skew: 0.866, scale: 0.5 } as const;
const LINE_JOIN = 0x1d6;
const ROUND = 2;
const LINE_ON = 0x00080008;

/** A property of a shape. Excel does not use the shadow that the workbook states for all of its shapes. */
type Values = (id: number) => number | undefined;

/** A colour that starts from that of the shadow and gets a share of grey ([MS-ODRAW] 2.2.2). */
function colorOf(values: Values, id: number, fallback: string, palette: readonly string[], base = '000000'): string {
	const value = values(id);
	if (value !== undefined && value >>> 24 === 0x08) {
		const index = value & 0xffff;
		return index === 0x40 ? '000000' : index === 0x41 ? 'FFFFFF' : (palette[index] ?? fallback);
	}
	if (value !== undefined && value >>> 24 === 0x10) {
		const [kind, grey] = [(value >>> 8) & 0x0f, (value >>> 16) & 0xff];
		const change = kind === 3 ? grey : kind === 4 ? -grey : 0;
		return (base.match(/../g) ?? []).map((part) => Math.max(0, Math.min(255, Number.parseInt(part, 16) + change)).toString(16).padStart(2, '0')).join('').toUpperCase();
	}
	return shapeColor(value, fallback, undefined)?.rgb ?? fallback;
}
function shadowsOf(node: ArtNode, values: Values, palette: readonly string[], turns: boolean): Shadow[] {
	const flags = getProps(node, S.flags).find((value) => value & (ON << 16));
	if (flags === undefined || !(flags & ON)) return [];
	const signed = (id: number, fallback: number): number => (values(id) ?? fallback) | 0;
	const kind = values(S.type) ?? 0;
	const flattened = signed(S.perspectiveY, 0) === FLATTENED.perspective;
	const [scaleY, skewX] = [signed(S.scaleY, FIXED) / FIXED, signed(S.skewX, 0) / FIXED];
	const shadow: Shadow = {
		rgb: colorOf(values, S.color, '808080', palette),
		opacity: Math.min(1, signed(S.opacity, FIXED) / FIXED),
		blur: Math.max(0, signed(S.blur, 0) / EMU),
		x: signed(S.x, DEFAULT_OFFSET) / EMU,
		y: signed(S.y, DEFAULT_OFFSET) / EMU,
		scaleX: signed(S.scaleX, FIXED) / FIXED,
		scaleY: flattened ? Math.sign(scaleY) * FLATTENED.scale : scaleY,
		skewX: flattened ? Math.sign(skewX) * FLATTENED.skew : skewX,
		skewY: signed(S.skewY, 0) / FIXED,
		originX: signed(S.originX, 0) / FIXED,
		originY: signed(S.originY, 0) / FIXED,
		turns,
	};
	if (kind !== DOUBLE && kind !== EMBOSSED) return [shadow];
	const second = { ...shadow, rgb: colorOf(values, S.second, 'CBCBCB', palette, shadow.rgb), x: signed(S.secondX, -DEFAULT_OFFSET) / EMU, y: signed(S.secondY, -DEFAULT_OFFSET) / EMU };
	return [second, shadow];
}

const share = (node: XmlElement | undefined, name: string, fallback = 0): number => {
	const value = Number((node && attribute(node, name)) ?? fallback);
	return Number.isFinite(value) ? value / 100000 : fallback / 100000;
};
const sidesOf = (node: XmlElement | undefined): Sides | undefined => {
	const sides = { left: share(node, 'l'), top: share(node, 't'), right: share(node, 'r'), bottom: share(node, 'b') };
	return Object.values(sides).some((value) => value !== 0) ? sides : undefined;
};
/** Where a copy of the shape places the picture of its fill, and what it changes of it. */
function placementOf(fill: XmlElement): Omit<FillPicture, 'data'> {
	const image = child(fill, 'a:blip');
	const light = child(image, 'a:lum');
	const alpha = child(image, 'a:alphaModFix');
	const [brightness, contrast] = [share(light, 'bright'), share(light, 'contrast')];
	const change: PictureChange = {
		...(brightness ? { brightness } : {}),
		...(contrast ? { contrast } : {}),
		...(child(image, 'a:biLevel') ? { colorMode: 'blackAndWhite' } : child(image, 'a:grayscl') ? { colorMode: 'grayscale' } : {}),
		...(alpha ? { opacity: share(alpha, 'amt', 100000) } : {}),
	};
	const tiles = child(fill, 'a:tile');
	const [inset, crop] = [sidesOf(child(child(fill, 'a:stretch'), 'a:fillRect')), sidesOf(child(fill, 'a:srcRect'))];
	const points = (name: string): number => share(tiles, name) * (100000 / EMU);
	return {
		change,
		...(tiles ? { tile: { scaleX: share(tiles, 'sx', 100000), scaleY: share(tiles, 'sy', 100000), x: points('tx'), y: points('ty'), align: attribute(tiles, 'algn') ?? 'tl' } } : {}),
		...(inset ? { inset } : {}),
		...(crop ? { crop } : {}),
	};
}

/** Looks of a shape or picture that this package draws and its model does not state. */
export function looksOf(node: ArtNode, { globals, group, palette, theme }: LooksContext): ShapeLooks {
	const values: Values = (id) => getProp(node, id);
	const copy = copyInUse(globals, node);
	const properties = copy?.properties;
	const effects = effectsOf(properties, theme);
	const outer = child(child(properties, 'a:effectLst'), 'a:outerShdw');
	const shadows = shadowsOf(node, values, palette, !!outer && !['0', 'false'].includes(attribute(outer, 'rotWithShape') ?? '1'));
	const fill = readFill([node, group.root].map((owner) => resolved(owner, palette)));
	const entry = fill.type === 'picture' || fill.type === 'texture' ? group.entries()[(fill.pictureIndex ?? 0) - 1] : undefined;
	const data = entry && readStoredPicture(entry);
	const own = copy?.kind === 'picture' ? copy.section('blipFill') : undefined;
	const inCopy = child(properties, 'a:blipFill');
	const opacity = fill.opacity < 1 ? { opacity: fill.opacity } : {};
	const placed: Omit<FillPicture, 'data'> = inCopy ? placementOf(inCopy) : fill.type === 'texture' ? { change: opacity, tile: { scaleX: 1, scaleY: 1, x: 0, y: 0, align: 'tl' } } : { change: opacity };
	const hasLine = getProps(node, PROP.lineFlags).some((value) => (value & LINE_ON) === LINE_ON);
	return {
		shadows,
		...(effects?.shadow?.inner ? { inner: effects.shadow } : {}),
		...(effects?.glow ? { glow: effects.glow } : {}),
		...(effects?.softEdge ? { softEdge: effects.softEdge } : {}),
		...(data ? { picture: { data, ...placed } } : {}),
		...(hasLine ? { frame: readLine([resolved(node, palette), resolved(group.root, palette)]) } : {}),
		...(values(LINE_JOIN) === ROUND || child(child(properties, 'a:ln'), 'a:round') ? { roundLine: true } : {}),
		...(own ? { opacity: placementOf(own).change.opacity ?? 1 } : {}),
	};
}
