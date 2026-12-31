/**
 * What Excel 2007 and later add to the looks of chart elements: transparency,
 * shadows, glow, soft edges, bevels, materials and lights. The older records
 * have no place for them, so files keep them as DrawingML in a
 * `ShapePropsStream` or, for texts, in a `RichTextStream` ([MS-XLS] 2.4.269).
 *
 * @module legacy-excel-chart-effects
 */
import { CH, field, type ChartNode } from './legacy-excel-chart-records.js';
import { DEFAULT_THEME, THEME_NAMES } from './legacy-excel-theme.js';
import { attribute, child, childrenNamed, elements, parseXml, type XmlElement } from './ppt/ooxml/xml.js';

export interface XlsChartShadow {
	/** The shadow falls into the shape instead of behind it. */
	inner?: true;
	/** Points. */
	blur: number;
	distance: number;
	/** Clockwise degrees, 0 to the right. */
	direction: number;
	/** `RRGGBB` */
	rgb: string;
	/** 0 (solid) to 1. */
	transparency: number;
}
export interface XlsChartGlow {
	/** Points. */
	radius: number;
	rgb: string;
	transparency: number;
}
export interface XlsChartBevel {
	/** Name in DrawingML, such as `circle` or `relaxedInset`. */
	type: string;
	/** Points. */
	width: number;
	height: number;
}
export interface XlsChartEffects {
	shadow?: XlsChartShadow;
	glow?: XlsChartGlow;
	/** Points along the edges that fade out. */
	softEdge?: number;
	bevel?: XlsChartBevel;
	/** Bevel of the back, which only 3-D charts show. */
	bottomBevel?: XlsChartBevel;
	/** Name in DrawingML, such as `metal`; `warmMatte` when only a bevel is stored. */
	material?: string;
	/** Name of the lights in DrawingML, such as `threePt`. */
	light?: string;
	/** Degrees by which the lights are turned clockwise; left out when they are not. */
	lightTurn?: number;
}
export interface XlsChartTextEffects {
	shadow?: XlsChartShadow;
	glow?: XlsChartGlow;
	transparency?: number;
}

const MAX_XML = 1 << 16;
const EMU = 12700;
/** The most Excel lets one enter, in points. */
const MAX_LENGTH = 1584;
const number = (item: XmlElement | undefined, name: string, fallback: number): number => {
	const text = item && attribute(item, name);
	const value = text === undefined ? fallback : Number(text);
	return Number.isFinite(value) ? value : fallback;
};
const points = (item: XmlElement | undefined, name: string, fallback = 0): number => Math.max(0, Math.min(MAX_LENGTH, number(item, name, fallback) / EMU));

/** The XML of a stream for one part (`context`) of an element. */
function streamXml(list: readonly ChartNode[] | undefined, op: number, header: number, context?: number): XmlElement | undefined {
	const stream = list?.find((item) => item.rec.op === op && (context === undefined || field(item, 12) === context));
	if (!stream || stream.rec.data.length <= header) return undefined;
	const parts = [stream.rec.data.subarray(header), ...stream.tail.map(({ op: kind, data }) => (kind === CH.continueFrt12 ? data.subarray(12) : data))];
	const size = parts.reduce((sum, part) => sum + part.length, 0);
	if (size > MAX_XML) return undefined;
	const bytes = new Uint8Array(size);
	let at = 0;
	for (const part of parts) {
		bytes.set(part, at);
		at += part.length;
	}
	try {
		return parseXml(new TextDecoder().decode(bytes).replace(/\0+$/, '')).root;
	} catch {
		// Damaged XML says nothing; the older records still hold the plain look.
		return undefined;
	}
}
const shapeXml = (list: readonly ChartNode[] | undefined, context = 0): XmlElement | undefined => streamXml(list, CH.shapeProperties, 24, context);

/** Whether the XML adds effects only and leaves lines and fills to the older records. */
export const hasEffectsOnly = (list: readonly ChartNode[] | undefined, context = 0): boolean => {
	const xml = shapeXml(list, context);
	return !!xml && !elements(xml).some(({ name }) => name === 'a:ln' || name.endsWith('Fill'));
};
/** Whether the XML is there and says nothing about lines and fills, so that they are those of the theme. */
export const isAutomaticLook = (list: readonly ChartNode[] | undefined): boolean => {
	const streams = list?.filter((item) => item.rec.op === CH.shapeProperties) ?? [];
	return streams.length > 0 && (streams.every((item) => item.rec.data.length <= 24) || hasEffectsOnly(list));
};
/** The same for the markers of a series. */
export const isAutomaticMarker = (list: readonly ChartNode[] | undefined): boolean => {
	const stream = list?.find((item) => item.rec.op === CH.shapeProperties && field(item, 12) === 1);
	return stream !== undefined && (stream.rec.data.length <= 24 || hasEffectsOnly(list, 1));
};

// --- colours ------------------------------------------------------------------

const SCHEME: Readonly<Record<string, number>> = { ...Object.fromEntries(THEME_NAMES.map((name, i) => [name, i])), tx1: 0, bg1: 1, tx2: 2, bg2: 3 };
const PRESETS: Readonly<Record<string, string>> = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080' };
const hexOf = (values: readonly number[]): string =>
	values
		.map((value) => Math.round(Math.max(0, Math.min(1, value)) * 255).toString(16).padStart(2, '0'))
		.join('')
		.toUpperCase();
const partsOf = (rgb: string): number[] => [0, 2, 4].map((at) => Number.parseInt(rgb.slice(at, at + 2), 16) / 255);
const linear = (value: number): number => (value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4);
const encoded = (value: number): number => (value <= 0.0031308 ? value * 12.92 : 1.055 * value ** (1 / 2.4) - 0.055);

/** Change luminance (`mod`, `off`) or saturation of a colour. */
function adjusted(rgb: string, change: (hsl: [number, number, number]) => void): string {
	const [r, g, b] = partsOf(rgb) as [number, number, number];
	const [top, low] = [Math.max(r, g, b), Math.min(r, g, b)];
	const span = top - low;
	const light = (top + low) / 2;
	const hue = !span ? 0 : top === r ? ((g - b) / span + 6) % 6 : top === g ? (b - r) / span + 2 : (r - g) / span + 4;
	const hsl: [number, number, number] = [hue, span ? span / (1 - Math.abs(2 * light - 1)) : 0, light];
	change(hsl);
	const [h, s, l] = [hsl[0], Math.max(0, Math.min(1, hsl[1])), Math.max(0, Math.min(1, hsl[2]))];
	const reach = s * Math.min(l, 1 - l);
	return hexOf([0, 8, 4].map((n) => {
		const k = (n + h * 2) % 12;
		return l - reach * Math.max(-1, Math.min(k - 3, 9 - k, 1));
	}));
}
interface Color {
	rgb: string;
	transparency: number;
	/** The colour is written out and not computed. */
	plain: boolean;
}
/** The colour an element such as `a:solidFill` or `a:glow` holds. */
function colorOf(owner: XmlElement | undefined, theme: readonly string[]): Color | undefined {
	const item = owner && elements(owner).find(({ name }) => name.endsWith('Clr'));
	if (!item) return undefined;
	const value = attribute(item, 'val') ?? '';
	let rgb: string | undefined;
	if (item.name === 'a:srgbClr') rgb = /^[\da-f]{6}$/i.test(value) ? value.toUpperCase() : undefined;
	else if (item.name === 'a:scrgbClr') rgb = hexOf(['r', 'g', 'b'].map((key) => encoded(number(item, key, 0) / 100000)));
	else if (item.name === 'a:schemeClr') rgb = theme[SCHEME[value] ?? -1];
	else if (item.name === 'a:sysClr') rgb = /^[\da-f]{6}$/i.test(attribute(item, 'lastClr') ?? '') ? attribute(item, 'lastClr')!.toUpperCase() : undefined;
	else if (item.name === 'a:prstClr') rgb = PRESETS[value];
	if (!rgb) return undefined;
	let transparency = 0;
	let plain = item.name === 'a:srgbClr';
	for (const change of elements(item)) {
		const by = number(change, 'val', 100000) / 100000;
		if (change.name === 'a:alpha') {
			transparency = 1 - Math.max(0, Math.min(1, by));
			continue;
		}
		plain = false;
		if (change.name === 'a:lumMod') rgb = adjusted(rgb, (hsl) => (hsl[2] *= by));
		else if (change.name === 'a:lumOff') rgb = adjusted(rgb, (hsl) => (hsl[2] += by));
		else if (change.name === 'a:satMod') rgb = adjusted(rgb, (hsl) => (hsl[1] *= by));
		else if (change.name === 'a:shade') rgb = hexOf(partsOf(rgb).map((part) => encoded(linear(part) * by)));
		else if (change.name === 'a:tint') rgb = hexOf(partsOf(rgb).map((part) => encoded(1 - (1 - linear(part)) * by)));
	}
	return { rgb, transparency, plain };
}
/** Whether a colour of the palette can stand for one of the theme. */
export const nearColor = (a: string, b: string, slack = 64): boolean => partsOf(a).every((part, i) => Math.abs(part - partsOf(b)[i]!) * 255 <= slack);
/** Whether a colour of the XML can stand for that of the older records, which name palette colours at times. */
const alike = (color: Color, rgb: string | undefined, slack: number): boolean =>
	!color.plain || !rgb || nearColor(color.rgb, rgb, slack);

// --- reading ------------------------------------------------------------------

/** Transparency of a plain fill of colour `rgb`, or of each stop of a gradient. */
export function fillTransparency(list: readonly ChartNode[] | undefined, rgb: string | undefined, context = 0): { all?: number; stops?: number[] } {
	const xml = shapeXml(list, context);
	const solid = colorOf(child(xml, 'a:solidFill'), DEFAULT_THEME);
	// Other programs change the older records only, and then the XML is out of date.
	if (solid) return solid.transparency > 0 && alike(solid, rgb, 2) ? { all: solid.transparency } : {};
	const stops = child(child(xml, 'a:gradFill'), 'a:gsLst');
	if (!stops) return {};
	const list2 = childrenNamed(stops, 'a:gs').map((item) => ({ at: number(item, 'pos', 0), clear: colorOf(item, DEFAULT_THEME)?.transparency ?? 0 }));
	return list2.some(({ clear }) => clear > 0) ? { stops: list2.sort((a, b) => a.at - b.at).map(({ clear }) => clear) } : {};
}
/** What the XML of Excel 2007 and later says about a line whose older record holds the nearest colour of the palette, width and dashes. */
export interface ExactLine {
	rgb?: string;
	/** Points. */
	width?: number;
	/** Name of a preset dash in DrawingML. */
	dash?: string;
}
/** The palette has a colour within this distance in each part. */
const PALETTE_SLACK = 96;
export function exactLine(list: readonly ChartNode[] | undefined, rgb: string, theme: readonly string[] = DEFAULT_THEME, context = 0): ExactLine {
	const line = child(shapeXml(list, context), 'a:ln');
	const color = colorOf(child(line, 'a:solidFill'), theme);
	// Other programs change the older records only, and then the XML is out of date.
	if (!line || !color || !nearColor(color.rgb, rgb, PALETTE_SLACK)) return {};
	const dash = attribute(child(line, 'a:prstDash') ?? line, 'val');
	const width = points(line, 'w', 0);
	return { rgb: color.rgb, ...(width > 0 ? { width } : {}), ...(dash && dash !== 'solid' ? { dash } : {}) };
}
export function lineTransparency(list: readonly ChartNode[] | undefined, rgb: string | undefined, context = 0): number {
	const color = colorOf(child(child(shapeXml(list, context), 'a:ln'), 'a:solidFill'), DEFAULT_THEME);
	return color && alike(color, rgb, 64) ? color.transparency : 0;
}

function shadowOf(list: XmlElement | undefined, theme: readonly string[]): XlsChartShadow | undefined {
	const inner = child(list, 'a:innerShdw');
	const item = child(list, 'a:outerShdw') ?? inner;
	const color = colorOf(item, theme);
	if (!item || !color) return undefined;
	const { rgb, transparency } = color;
	return { ...(item === inner ? { inner: true } : {}), blur: points(item, 'blurRad'), distance: points(item, 'dist'), direction: (((number(item, 'dir', 0) / 60000) % 360) + 360) % 360, rgb, transparency };
}
function glowOf(list: XmlElement | undefined, theme: readonly string[]): XlsChartGlow | undefined {
	const item = child(list, 'a:glow');
	const color = colorOf(item, theme);
	const radius = points(item, 'rad');
	return color && radius > 0 ? { radius, rgb: color.rgb, transparency: color.transparency } : undefined;
}
const bevelOf = (owner: XmlElement | undefined, name: string): XlsChartBevel | undefined => {
	const item = child(owner, name);
	return item && { type: attribute(item, 'prst') ?? 'circle', width: points(item, 'w', 6 * EMU), height: points(item, 'h', 6 * EMU) };
};

/** `context` is the part of the element, such as the markers (1) of a series. */
export function readEffects(list: readonly ChartNode[] | undefined, theme: readonly string[] = DEFAULT_THEME, context = 0): XlsChartEffects | undefined {
	return effectsOf(shapeXml(list, context), theme);
}
/** Where lights come from, as degrees from the top. */
const SIDES: Readonly<Record<string, number>> = { t: 0, tr: 45, r: 90, br: 135, b: 180, bl: 225, l: 270, tl: 315 };
/** Degrees by which lights are turned clockwise. An angle of their own counts instead of a side. */
function turnOf(rig: XmlElement): number {
	const own = child(rig, 'a:rot');
	const side = attribute(rig, 'dir') ?? 't';
	const turn = own ? number(own, 'rev', 0) / 60000 : Object.hasOwn(SIDES, side) ? SIDES[side]! : 0;
	return Number.isFinite(turn) ? ((turn % 360) + 360) % 360 : 0;
}
/** Effects among the properties of a shape in DrawingML. */
export function effectsOf(xml: XmlElement | undefined, theme: readonly string[] = DEFAULT_THEME): XlsChartEffects | undefined {
	if (!xml) return undefined;
	const effects = child(xml, 'a:effectLst');
	const shadow = shadowOf(effects, theme);
	const glow = glowOf(effects, theme);
	const softEdge = points(child(effects, 'a:softEdge'), 'rad');
	const solid = child(xml, 'a:sp3d');
	const [bevel, bottomBevel] = [bevelOf(solid, 'a:bevelT'), bevelOf(solid, 'a:bevelB')];
	const material = solid && (attribute(solid, 'prstMaterial') ?? 'warmMatte');
	const rig = child(child(xml, 'a:scene3d'), 'a:lightRig');
	const light = rig && attribute(rig, 'rig');
	const lightTurn = rig ? turnOf(rig) : 0;
	const out: XlsChartEffects = {
		...(shadow ? { shadow } : {}),
		...(glow ? { glow } : {}),
		...(softEdge ? { softEdge } : {}),
		...(bevel ? { bevel } : {}),
		...(bottomBevel ? { bottomBevel } : {}),
		...(material ? { material } : {}),
		...(light ? { light } : {}),
		...(lightTurn ? { lightTurn } : {}),
	};
	return Object.keys(out).length ? out : undefined;
}
/** Look of a text whose letters are all alike. */
function textLook(list: readonly ChartNode[] | undefined): XmlElement | undefined {
	const paragraph = child(streamXml(list, CH.richText, 20) ?? streamXml(list, CH.textProperties, 20), 'a:p');
	return child(child(paragraph, 'a:r'), 'a:rPr') ?? child(child(paragraph, 'a:pPr'), 'a:defRPr');
}
/** Exact colour of a text whose older records hold the nearest one of the palette, if the XML has one. */
export function exactTextColor(list: readonly ChartNode[] | undefined, rgb: string, theme: readonly string[] = DEFAULT_THEME): string | undefined {
	const color = colorOf(child(textLook(list), 'a:solidFill'), theme);
	return color && nearColor(color.rgb, rgb, PALETTE_SLACK) ? color.rgb : undefined;
}
/** Effects of the letters of a text with one look, as titles have. */
export function readTextEffects(list: readonly ChartNode[] | undefined, theme: readonly string[] = DEFAULT_THEME): XlsChartTextEffects | undefined {
	const run = textLook(list);
	if (!run) return undefined;
	const effects = child(run, 'a:effectLst');
	const shadow = shadowOf(effects, theme);
	const glow = glowOf(effects, theme);
	const transparency = colorOf(child(run, 'a:solidFill'), theme)?.transparency;
	return shadow || glow || transparency ? { ...(shadow ? { shadow } : {}), ...(glow ? { glow } : {}), ...(transparency ? { transparency } : {}) } : undefined;
}
