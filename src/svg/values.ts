/**
 * Numbers, lengths, colours, transforms and path data of SVG and CSS.
 *
 * @module svg/values
 */

import type { Rgb } from './emf-writer.js';
import { apply, IDENTITY, multiply, type Matrix, type Segment } from './geometry.js';

const NUMBER = /[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?/iy;
const UNITS: Readonly<Record<string, number>> = { '': 1, px: 1, pt: 4 / 3, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, q: 96 / 101.6 };

const ANGLES: Readonly<Record<string, number>> = { '': 1, deg: 1, rad: 180 / Math.PI, grad: 0.9, turn: 360 };

export function numbers(text: string): number[] {
	return (text.match(/[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?/gi) ?? []).map(Number).filter(Number.isFinite);
}

/** What relative lengths refer to. */
export interface Lengths { readonly font: number; readonly percent: number }
/** A length in pixels; undefined when it is none, such as `auto`. */
export function length(text: string | undefined, { font, percent }: Lengths): number | undefined {
	const match = /^\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)\s*([a-z]*|%)\s*$/i.exec(text ?? '');
	if (!match) return undefined;
	const value = Number(match[1]), unit = match[2]!.toLowerCase();
	const factor = unit === '%' ? percent / 100 : unit === 'em' ? font : unit === 'ex' || unit === 'ch' ? font / 2 : unit === 'rem' ? 16 : UNITS[unit];
	return factor === undefined || !Number.isFinite(value) || Math.abs(value) > 1e9 ? undefined : value * factor;
}
/** A share from 0 to 1. */
export function share(text: string | undefined, fallback: number): number {
	const match = /^\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)\s*(%?)\s*$/i.exec(text ?? '');
	return match ? Math.max(0, Math.min(1, Number(match[1]) / (match[2] ? 100 : 1))) : fallback;
}

const NAMES =
	'aliceblue f0f8ff antiquewhite faebd7 aqua 00ffff aquamarine 7fffd4 azure f0ffff beige f5f5dc bisque ffe4c4 black 000000 blanchedalmond ffebcd blue 0000ff blueviolet 8a2be2 brown a52a2a burlywood deb887 cadetblue 5f9ea0 chartreuse 7fff00 chocolate d2691e coral ff7f50 cornflowerblue 6495ed cornsilk fff8dc crimson dc143c cyan 00ffff darkblue 00008b darkcyan 008b8b darkgoldenrod b8860b darkgray a9a9a9 darkgreen 006400 darkgrey a9a9a9 darkkhaki bdb76b darkmagenta 8b008b darkolivegreen 556b2f darkorange ff8c00 darkorchid 9932cc darkred 8b0000 darksalmon e9967a darkseagreen 8fbc8f darkslateblue 483d8b darkslategray 2f4f4f darkslategrey 2f4f4f darkturquoise 00ced1 darkviolet 9400d3 deeppink ff1493 deepskyblue 00bfff dimgray 696969 dimgrey 696969 dodgerblue 1e90ff firebrick b22222 floralwhite fffaf0 forestgreen 228b22 fuchsia ff00ff gainsboro dcdcdc ghostwhite f8f8ff gold ffd700 goldenrod daa520 gray 808080 green 008000 greenyellow adff2f grey 808080 honeydew f0fff0 hotpink ff69b4 indianred cd5c5c indigo 4b0082 ivory fffff0 khaki f0e68c lavender e6e6fa lavenderblush fff0f5 lawngreen 7cfc00 lemonchiffon fffacd lightblue add8e6 lightcoral f08080 lightcyan e0ffff lightgoldenrodyellow fafad2 lightgray d3d3d3 lightgreen 90ee90 lightgrey d3d3d3 lightpink ffb6c1 lightsalmon ffa07a lightseagreen 20b2aa lightskyblue 87cefa lightslategray 778899 lightslategrey 778899 lightsteelblue b0c4de lightyellow ffffe0 lime 00ff00 limegreen 32cd32 linen faf0e6 magenta ff00ff maroon 800000 mediumaquamarine 66cdaa mediumblue 0000cd mediumorchid ba55d3 mediumpurple 9370db mediumseagreen 3cb371 mediumslateblue 7b68ee mediumspringgreen 00fa9a mediumturquoise 48d1cc mediumvioletred c71585 midnightblue 191970 mintcream f5fffa mistyrose ffe4e1 moccasin ffe4b5 navajowhite ffdead navy 000080 oldlace fdf5e6 olive 808000 olivedrab 6b8e23 orange ffa500 orangered ff4500 orchid da70d6 palegoldenrod eee8aa palegreen 98fb98 paleturquoise afeeee palevioletred db7093 papayawhip ffefd5 peachpuff ffdab9 peru cd853f pink ffc0cb plum dda0dd powderblue b0e0e6 purple 800080 rebeccapurple 663399 red ff0000 rosybrown bc8f8f royalblue 4169e1 saddlebrown 8b4513 salmon fa8072 sandybrown f4a460 seagreen 2e8b57 seashell fff5ee sienna a0522d silver c0c0c0 skyblue 87ceeb slateblue 6a5acd slategray 708090 slategrey 708090 snow fffafa springgreen 00ff7f steelblue 4682b4 tan d2b48c teal 008080 thistle d8bfd8 tomato ff6347 turquoise 40e0d0 violet ee82ee wheat f5deb3 white ffffff whitesmoke f5f5f5 yellow ffff00 yellowgreen 9acd32';
const NAMED = new Map([...NAMES.matchAll(/(\w+) (\w+)/g)].map(([, name, hex]) => [name!, hex!]));

export interface Color { readonly rgb: Rgb; readonly alpha: number }
/** A colour; undefined for text that is none, and `refuse` for the colour spaces of CSS 4. */
export function color(text: string, refuse: (what: string) => never): Color | undefined {
	const value = text.trim().toLowerCase(), hex = NAMED.get(value) ?? /^#([\da-f]{3,8})$/.exec(value)?.[1];
	if (value === 'transparent') return { rgb: [0, 0, 0], alpha: 0 };
	if (hex) {
		if (hex.length === 5 || hex.length === 7) return undefined;
		const step = hex.length < 6 ? 1 : 2, parts = Array.from({ length: hex.length / step }, (_, i) => Number.parseInt(hex.slice(i * step, (i + 1) * step).repeat(3 - step), 16));
		return { rgb: [parts[0]!, parts[1]!, parts[2]!], alpha: (parts[3] ?? 255) / 255 };
	}
	const call = /^([\w-]+)\((.*)\)$/s.exec(value);
	if (!call) return undefined;
	const kind = call[1]!, parts = call[2]!.split(/[\s,/]+/).filter(Boolean), byte = (part: string, whole = 255): number => Math.max(0, Math.min(255, Math.round((Number.parseFloat(part) * (part.endsWith('%') ? 2.55 : 255 / whole)) || 0)));
	if (!/^(rgb|hsl)a?$/.test(kind)) return refuse(`the colour function ${kind}()`);
	if (parts.length < 3) return undefined;
	const alpha = share(parts[3], 1);
	if (kind.startsWith('rgb')) return { rgb: [byte(parts[0]!), byte(parts[1]!), byte(parts[2]!)], alpha };
	const hue = (((Number.parseFloat(parts[0]!) * (ANGLES[/[a-z]*$/.exec(parts[0]!)![0]] ?? NaN)) % 360) + 360) % 360 || 0, [s, l] = [parts[1]!, parts[2]!].map((part) => Math.max(0, Math.min(1, Number.parseFloat(part) / 100 || 0))) as [number, number];
	const channel = (n: number): number => { const k = (n + hue / 30) % 12; return Math.round(255 * (l - s * Math.min(l, 1 - l) * Math.max(-1, Math.min(k - 3, 9 - k, 1)))); };
	return { rgb: [channel(0), channel(8), channel(4)], alpha };
}

const ARGUMENTS: Readonly<Record<string, readonly number[]>> = { matrix: [6], translate: [1, 2], translateX: [1], translateY: [1], scale: [1, 2], scaleX: [1], scaleY: [1], rotate: [1, 3], skewX: [1], skewY: [1] };
/** An angle in degrees. */
export function angle(text: string): number {
	const match = /^\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)([a-z]*)\s*$/i.exec(text);
	return match ? Number(match[1]) * (ANGLES[match[2]!.toLowerCase()] ?? 0) : 0;
}

/** A list of transforms, as the attribute and the CSS property have it. Undefined when it is damaged. */
export function transform(text: string | undefined): Matrix | undefined {
	let result = IDENTITY, rest = (text ?? '').trim();
	if (rest === 'none') return IDENTITY;
	while (rest) {
		const call = /^([a-zA-Z]+)\s*\(([^()]*)\)[\s,]*/.exec(rest);
		if (!call) return undefined;
		rest = rest.slice(call[0].length);
		const angles = /rotate|skew/i.test(call[1]!), values: number[] = [];
		const left = call[2]!.replace(/([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)([a-z%]*)/gi, (_, value: string, unit: string) => {
			const factor = (angles ? ANGLES : UNITS)[unit.toLowerCase()];
			values.push(Number(value) * (factor ?? NaN));
			return ' ';
		});
		if (/[^\s,]/.test(left) || !values.every(Number.isFinite)) return undefined;
		if (!(ARGUMENTS[call[1]!] ?? []).includes(values.length)) return undefined;
		const [a = 0, b, c, d, e, f] = values, rad = (a * Math.PI) / 180;
		let next: Matrix;
		switch (call[1]) {
			case 'matrix': next = [a, b!, c!, d!, e!, f!]; break;
			case 'translate': next = [1, 0, 0, 1, a, b ?? 0]; break;
			case 'translateX': next = [1, 0, 0, 1, a, 0]; break;
			case 'translateY': next = [1, 0, 0, 1, 0, a]; break;
			case 'scale': next = [a, 0, 0, b ?? a, 0, 0]; break;
			case 'scaleX': next = [a, 0, 0, 1, 0, 0]; break;
			case 'scaleY': next = [1, 0, 0, a, 0, 0]; break;
			case 'rotate': {
				const turn: Matrix = [Math.cos(rad), Math.sin(rad), -Math.sin(rad), Math.cos(rad), 0, 0];
				next = c === undefined ? turn : multiply(multiply([1, 0, 0, 1, b!, c], turn), [1, 0, 0, 1, -b!, -c]);
				break;
			}
			case 'skewX': next = [1, 0, Math.tan(rad), 1, 0, 0]; break;
			case 'skewY': next = [1, Math.tan(rad), 0, 1, 0, 0]; break;
			default: return undefined;
		}
		result = multiply(result, next);
	}
	return result.every((value) => Number.isFinite(value) && Math.abs(value) < 1e9) ? result : undefined;
}

/** An elliptical arc as cubic curves (SVG 2, appendix B.2). */
export function arc(x0: number, y0: number, rx: number, ry: number, turn: number, large: boolean, sweep: boolean, x: number, y: number): Segment[] {
	if (x0 === x && y0 === y) return [];
	[rx, ry] = [Math.abs(rx), Math.abs(ry)];
	if (!rx || !ry) return [['L', x, y]];
	const phi = (turn * Math.PI) / 180, [cos, sin] = [Math.cos(phi), Math.sin(phi)];
	const px = (cos * (x0 - x) + sin * (y0 - y)) / 2, py = (cos * (y0 - y) - sin * (x0 - x)) / 2, fit = Math.sqrt((px / rx) ** 2 + (py / ry) ** 2);
	if (fit > 1) [rx, ry] = [rx * fit, ry * fit];
	const part = (rx * py) ** 2 + (ry * px) ** 2, root = Math.sqrt(Math.max(0, ((rx * ry) ** 2 - part) / part)) * (large === sweep ? -1 : 1);
	const cx = (root * rx * py) / ry, cy = (-root * ry * px) / rx, from = Math.atan2((py - cy) / ry, (px - cx) / rx);
	let angle = Math.atan2((-py - cy) / ry, (-px - cx) / rx) - from;
	if (sweep && angle < 0) angle += 2 * Math.PI;
	else if (!sweep && angle > 0) angle -= 2 * Math.PI;
	const count = Math.max(1, Math.ceil(Math.abs(angle) / (Math.PI / 2) - 1e-9)), step = angle / count, k = (4 / 3) * Math.tan(step / 4);
	const place: Matrix = [cos * rx, sin * rx, -sin * ry, cos * ry, cos * cx - sin * cy + (x0 + x) / 2, sin * cx + cos * cy + (y0 + y) / 2];
	return Array.from({ length: count }, (_, i): Segment => {
		const a = from + i * step, b = a + step, end = i === count - 1 ? ([x, y] as const) : apply(place, Math.cos(b), Math.sin(b));
		return ['C', ...apply(place, Math.cos(a) - k * Math.sin(a), Math.sin(a) + k * Math.cos(a)), ...apply(place, Math.cos(b) + k * Math.sin(b), Math.sin(b) - k * Math.cos(b)), end[0], end[1]];
	});
}

const COUNTS: Readonly<Record<string, number>> = { m: 2, l: 2, h: 1, v: 1, c: 6, s: 4, q: 4, t: 2, a: 7, z: 0 };
/** Path data; as SVG asks, what comes before a mistake is kept. */
export function pathData(text: string): Segment[] {
	const out: Segment[] = [];
	let at = 0, x = 0, y = 0, startX = 0, startY = 0, command = '', last = '', bendX = 0, bendY = 0;
	const space = (): void => { while (at < text.length && /[\s,]/.test(text[at]!)) at++; };
	const number = (flag: boolean): number | undefined => {
		space();
		if (flag) return text[at] === '0' || text[at] === '1' ? Number(text[at++]) : undefined;
		NUMBER.lastIndex = at;
		const match = NUMBER.exec(text);
		if (!match) return undefined;
		at = NUMBER.lastIndex;
		const value = Number(match[0]);
		return Math.abs(value) < 1e12 ? value : undefined;
	};
	for (;;) {
		space();
		if (at >= text.length) break;
		if (/[a-z]/i.test(text[at]!)) command = text[at++]!;
		else if (!command || /z/i.test(command)) break;
		const kind = command.toLowerCase(), count = COUNTS[kind], relative = command === kind;
		if (count === undefined || (!out.length && kind !== 'm')) break;
		const v: number[] = [];
		while (v.length < count) {
			const value = number(kind === 'a' && (v.length === 3 || v.length === 4));
			if (value === undefined) return out;
			v.push(value);
		}
		const [ox, oy] = relative ? [x, y] : [0, 0];
		if (kind !== 'm' && kind !== 'z' && out[out.length - 1]![0] === 'Z') out.push(['M', x, y]);
		if (kind === 'z') {
			if (out[out.length - 1]![0] !== 'Z') out.push(['Z']);
			[x, y] = [startX, startY];
		} else if (kind === 'a') {
			const [toX, toY] = [v[5]! + ox, v[6]! + oy];
			out.push(...arc(x, y, v[0]!, v[1]!, v[2]!, v[3] === 1, v[4] === 1, toX, toY));
			[x, y] = [toX, toY];
		} else if (kind === 'c' || kind === 's') {
			const [ax, ay] = kind === 'c' ? [v[0]! + ox, v[1]! + oy] : /[cs]/.test(last) ? [2 * x - bendX, 2 * y - bendY] : [x, y], rest = kind === 'c' ? v.slice(2) : v;
			[bendX, bendY] = [rest[0]! + ox, rest[1]! + oy];
			[x, y] = [rest[2]! + ox, rest[3]! + oy];
			out.push(['C', ax, ay, bendX, bendY, x, y]);
		} else if (kind === 'q' || kind === 't') {
			[bendX, bendY] = kind === 'q' ? [v[0]! + ox, v[1]! + oy] : /[qt]/.test(last) ? [2 * x - bendX, 2 * y - bendY] : [x, y];
			const [toX, toY] = [v[count - 2]! + ox, v[count - 1]! + oy];
			out.push(['C', x + (2 * (bendX - x)) / 3, y + (2 * (bendY - y)) / 3, toX + (2 * (bendX - toX)) / 3, toY + (2 * (bendY - toY)) / 3, toX, toY]);
			[x, y] = [toX, toY];
		} else {
			if (kind === 'h') x = v[0]! + ox;
			else if (kind === 'v') y = v[0]! + oy;
			else [x, y] = [v[0]! + ox, v[1]! + oy];
			if (kind === 'm') {
				[startX, startY] = [x, y];
				out.push(['M', x, y]);
				// Further pairs are lines.
				command = relative ? 'l' : 'L';
			} else out.push(['L', x, y]);
		}
		last = kind;
	}
	return out;
}
