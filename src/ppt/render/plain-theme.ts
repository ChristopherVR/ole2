/**
 * The theme that PowerPoint makes for presentations without one: those of versions
 * before 2007, and new ones that name none. Its colours come from the eight colours
 * of the binary scheme and its fonts from the styles of titles and texts. The rest is
 * the same for all of them.
 *
 * @module ppt/render/plain-theme
 */

import { element, type XmlElement } from '../ooxml/xml.js';
import { gamma, linear, type Theme } from './theme.js';

const channels = (rgb: string): number[] => [0, 2, 4].map((at) => Number.parseInt(rgb.slice(at, at + 2), 16) / 255);
const changed = (rgb: string, by: (light: number) => number): string =>
	channels(rgb).map((value) => Math.round(gamma(by(linear(value))) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
const brightness = (rgb: string): number => channels(rgb).reduce((sum, value, i) => sum + value * [0.2126, 0.7152, 0.0722][i]!, 0);
/** Colours by their names in the theme and in the colour map. Measured with 52 schemes, all of them equal. */
function colorsOf([back, text, shadow, title, fill, accent, link, visited]: readonly string[]): Map<string, string> {
	const dark = brightness(text!) > brightness(back!);
	const own: Record<string, string> = {
		dk1: dark ? shadow! : text!, lt1: dark ? text! : back!, dk2: dark ? back! : title!, lt2: dark ? title! : shadow!,
		accent1: fill!, accent2: accent!, hlink: link!, folHlink: visited!,
		accent3: changed(back!, (light) => light * 0.6 + 0.4), accent4: changed(text!, (light) => light * 0.7),
		accent5: changed(fill!, (light) => light * 0.6 + 0.4), accent6: changed(accent!, (light) => light * 0.8),
	};
	return new Map(Object.entries({ ...own, bg1: back!, tx1: text!, bg2: shadow!, tx2: title! }));
}

/** Percentages of the changes to the shape's colour, in the order in which they happen. */
type Changes = Readonly<Record<string, number>>;
const solid = (): XmlElement => element('a:solidFill', {}, [element('a:schemeClr', { val: 'phClr' })]);
const gradient = (...stops: readonly Changes[]): XmlElement =>
	element('a:gradFill', { rotWithShape: 1 }, [
		element('a:gsLst', {}, stops.map((changes, i) => element('a:gs', { pos: (i * 100000) / (stops.length - 1) }, [element('a:schemeClr', { val: 'phClr' }, Object.entries(changes).map(([name, by]) => element(`a:${name}`, { val: by * 1000 })))]))),
		element('a:lin', { ang: 5400000, scaled: 0 }),
	]);
const line = (width: number): XmlElement => element('a:ln', { w: width, cap: 'flat', cmpd: 'sng', algn: 'ctr' }, [solid(), element('a:prstDash', { val: 'solid' }), element('a:miter', { lim: 800000 })]);
const effects = (...list: XmlElement[]): XmlElement => element('a:effectStyle', {}, [element('a:effectLst', {}, list)]);

/** `scheme` has eight colours as RRGGBB. */
export const plainTheme = (scheme: readonly string[], { major = 'Arial', minor = 'Arial' }: { readonly major?: string | undefined; readonly minor?: string | undefined } = {}): Theme => ({
	colors: colorsOf(scheme),
	fills: [
		solid(),
		gradient({ lumMod: 110, satMod: 105, tint: 67 }, { lumMod: 105, satMod: 103, tint: 73 }, { lumMod: 105, satMod: 109, tint: 81 }),
		gradient({ satMod: 103, lumMod: 102, tint: 94 }, { satMod: 110, lumMod: 100, shade: 100 }, { lumMod: 99, satMod: 120, shade: 78 }),
	],
	lines: [line(12700), line(19050), line(25400)],
	effects: [effects(), effects(), effects(element('a:outerShdw', { blurRad: 57150, dist: 19050, dir: 5400000, algn: 'ctr', rotWithShape: 0 }, [element('a:srgbClr', { val: '000000' }, [element('a:alpha', { val: 63000 })])]))],
	fonts: { major, minor },
});
