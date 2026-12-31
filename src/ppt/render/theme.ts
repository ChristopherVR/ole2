/**
 * Colours and style lists of the theme that belongs to a sheet, and the colours
 * that DrawingML computes from them (ECMA-376 part 1, 20.1.2.3).
 *
 * @module ppt/render/theme
 */

import { readFonts } from '../edit/fonts.js';
import { entryOf, LIST_MASTERS, listEntries } from '../edit/outline.js';
import { childOf, childrenOf, type PptNode } from '../edit/record-node.js';
import type { EditSession } from '../edit/session.js';
import { masterIdOf } from '../edit/slide-structure.js';
import { readMasterStyle } from '../edit/text-styles.js';
import { attribute, child, elements, parseXml, XmlError, type XmlElement } from '../ooxml/xml.js';
import { ZipError, ZipPackage } from '../ooxml/zip.js';
import { RT, TEXT_TYPE } from '../record-types.js';
import { plainTheme } from './plain-theme.js';

const RT_THEME = 0x040e;
const RT_COLOR_MAP = 0x040f;

/** Red, green, blue and opacity from 0 to 1. */
export type Color = readonly [red: number, green: number, blue: number, alpha: number];
export interface Theme {
	/** Colours by their names in the theme, and by the names of the slide's colour map. */
	readonly colors: ReadonlyMap<string, string>;
	readonly fills: readonly XmlElement[];
	readonly lines: readonly XmlElement[];
	readonly effects: readonly XmlElement[];
	readonly fonts: { readonly major?: string; readonly minor?: string };
}
const MAP: Readonly<Record<string, string>> = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
const NONE: Theme = { colors: new Map(), fills: [], lines: [], effects: [], fonts: {} };

/** Theme of the master that a sheet belongs to. `scheme` holds the eight colours of the binary scheme. */
export function readTheme(session: EditSession, sheetId: number, scheme: readonly string[] = []): Theme {
	const master = masterOf(session, sheetId);
	const fontOf = (type: number): string | undefined => {
		const style = master && childrenOf(master, RT.TextMasterStyleAtom).find((node) => node.instance === type);
		const { font } = (style && readMasterStyle(style)[0]?.cf) ?? {};
		return font === undefined ? undefined : readFonts(session.document).get(font);
	};
	const standard = scheme.length < 8 ? undefined : plainTheme(scheme, { major: fontOf(TEXT_TYPE.title), minor: fontOf(TEXT_TYPE.body) });
	return themeOf(master && childOf(master, RT_THEME)?.data, master && childOf(master, RT_COLOR_MAP)?.data, standard);
}
/** The theme in a package, with the colour map that belongs to it. `standard` is what holds without one. */
export function themeOf(data: Uint8Array | undefined, mapping: Uint8Array | undefined, standard: Theme = NONE): Theme {
	if (!data) return standard;
	try {
		const pack = new ZipPackage(data);
		const name = pack.names.find((item) => /\/theme\d*\.xml$/.test(item));
		const { root } = parseXml(new TextDecoder().decode(pack.read(name ?? '')));
		const parts = child(root, 'a:themeElements');
		const colors = new Map<string, string>();
		for (const item of elements(child(parts, 'a:clrScheme') ?? root)) {
			const own = elements(item)[0];
			const value = own && attribute(own, own.name === 'a:sysClr' ? 'lastClr' : 'val');
			if (value && /^[\da-f]{6}$/i.test(value)) colors.set(item.name.slice(2), value.toUpperCase());
		}
		const map = mapping && parseXml(new TextDecoder().decode(mapping)).root;
		for (const [key, usual] of Object.entries(MAP)) {
			const value = colors.get((map && attribute(map, key)) ?? usual) ?? standard.colors.get(key);
			if (value) colors.set(key, value);
		}
		const styles = child(parts, 'a:fmtScheme');
		const list = (key: string): XmlElement[] => elements(child(styles, key) ?? { name: '', head: '', children: [], empty: true });
		const font = (key: string): string | undefined => {
			const face = child(child(child(parts, 'a:fontScheme'), key), 'a:latin');
			return (face && attribute(face, 'typeface')) || undefined;
		};
		const [major, minor] = [font('a:majorFont'), font('a:minorFont')];
		return { colors, fills: list('a:fillStyleLst'), lines: list('a:lnStyleLst'), effects: list('a:effectStyleLst'), fonts: { ...(major ? { major } : {}), ...(minor ? { minor } : {}) } };
	} catch (error) {
		if (error instanceof ZipError || error instanceof XmlError) return standard;
		throw error;
	}
}
function masterOf(session: EditSession, sheetId: number): PptNode | undefined {
	const sheet = session.read(sheetId);
	const entries = listEntries(session.document, LIST_MASTERS);
	const entry = sheet.type === RT.MainMaster ? entryOf(session.document, LIST_MASTERS, sheetId) : entries.find((item) => item.id === masterIdOf(sheet));
	return entry && session.read(entry.persistId);
}

export const linear = (value: number): number => (value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4);
export const gamma = (value: number): number => (value <= 0.0031308 ? value * 12.92 : 1.055 * value ** (1 / 2.4) - 0.055);
const limit = (value: number): number => Math.min(1, Math.max(0, value));

type Hsl = [hue: number, saturation: number, luminance: number];
/** Hue in turns, saturation and lightness of a colour. */
export const hslOf = (color: Color): Hsl => toHsl(color);
function toHsl([r, g, b]: readonly number[]): Hsl {
	const [high, low] = [Math.max(r!, g!, b!), Math.min(r!, g!, b!)];
	const [spread, l] = [high - low, (high + low) / 2];
	if (!spread) return [0, 0, l];
	const h = high === r ? ((g! - b!) / spread + 6) % 6 : high === g ? (b! - r!) / spread + 2 : (r! - g!) / spread + 4;
	return [h / 6, spread / (1 - Math.abs(2 * l - 1)), l];
}
function fromHsl([hue, s, l]: Hsl): [number, number, number] {
	const [h, chroma] = [(((hue % 1) + 1) % 1) * 6, (1 - Math.abs(2 * limit(l) - 1)) * limit(s)];
	const low = limit(l) - chroma / 2;
	return [0, 4, 2].map((shift) => low + chroma * limit(Math.abs(((h + shift) % 6) - 3) - 1)) as [number, number, number];
}
const PRESETS: Readonly<Record<string, string>> = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', lime: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', orange: 'FFA500' };

/** Colour that an element holds; undefined for one that is not known. `own` stands for the colour of a style reference. */
export function colorOf(owner: XmlElement | undefined, theme: Theme, own?: Color): Color | undefined {
	const node = owner && elements(owner)[0];
	return node && computed(node, theme, own);
}
export function computed(node: XmlElement, theme: Theme, own?: Color): Color | undefined {
	const value = attribute(node, 'val') ?? '';
	const share = (name: string): number => Number(attribute(node, name) ?? 0) / 100000;
	let rgb: [number, number, number];
	let alpha = 1;
	if (node.name === 'a:schemeClr' && value === 'phClr') {
		if (!own) return undefined;
		rgb = [own[0], own[1], own[2]];
		alpha = own[3];
	} else if (node.name === 'a:scrgbClr') rgb = [gamma(share('r')), gamma(share('g')), gamma(share('b'))];
	else if (node.name === 'a:hslClr') rgb = fromHsl([Number(attribute(node, 'hue') ?? 0) / 21600000, share('sat'), share('lum')]);
	else {
		const text = node.name === 'a:srgbClr' ? value : node.name === 'a:sysClr' ? attribute(node, 'lastClr') : node.name === 'a:schemeClr' ? theme.colors.get(value) : node.name === 'a:prstClr' ? PRESETS[value] : undefined;
		if (!text || !/^[\da-f]{6}$/i.test(text)) return undefined;
		rgb = [0, 2, 4].map((at) => Number.parseInt(text.slice(at, at + 2), 16) / 255) as [number, number, number];
	}
	for (const change of elements(node)) {
		const by = Number(attribute(change, 'val') ?? 0) / 100000;
		const name = change.name.slice(2);
		if (name === 'alpha') alpha = by;
		else if (name === 'alphaMod') alpha *= by;
		else if (name === 'alphaOff') alpha += by;
		else if (name === 'tint') rgb = rgb.map((part) => gamma(limit(linear(part) * by + 1 - by))) as typeof rgb;
		else if (name === 'shade') rgb = rgb.map((part) => gamma(limit(linear(part) * by))) as typeof rgb;
		else if (/^(?:hue|sat|lum)(?:Mod|Off)?$/.test(name)) {
			const hsl = toHsl(rgb);
			const at = ['hue', 'sat', 'lum'].indexOf(name.slice(0, 3));
			const amount = at === 0 && !name.endsWith('Mod') ? (by * 100000) / 21600000 : by;
			hsl[at] = name.endsWith('Mod') ? hsl[at]! * amount : name.endsWith('Off') ? hsl[at]! + amount : amount;
			rgb = fromHsl(hsl);
		} else return undefined;
	}
	return [limit(rgb[0]), limit(rgb[1]), limit(rgb[2]), limit(alpha)];
}
export const hexOf = (color: Color): string => color.slice(0, 3).map((part) => Math.round(part * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
