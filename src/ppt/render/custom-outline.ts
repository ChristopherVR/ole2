/**
 * Outlines that a shape states itself (`a:custGeom`, ECMA-376 part 1, 20.1.9.8),
 * including the formulas of their guides.
 *
 * @module ppt/render/custom-outline
 */

import { attribute, child, elements, type XmlElement } from '../ooxml/xml.js';
import { Pen, type Outline } from './outlines.js';

const MAX_GUIDES = 5000;
const radians = (angle: number): number => (angle / 10800000) * Math.PI;
const FORMULAS: Readonly<Record<string, (x: number, y: number, z: number) => number>> = {
	val: (x) => x,
	'*/': (x, y, z) => (x * y) / z,
	'+-': (x, y, z) => x + y - z,
	'+/': (x, y, z) => (x + y) / z,
	'?:': (x, y, z) => (x > 0 ? y : z),
	abs: (x) => Math.abs(x),
	at2: (x, y) => (Math.atan2(y, x) / Math.PI) * 10800000,
	cat2: (x, y, z) => x * Math.cos(Math.atan2(z, y)),
	sat2: (x, y, z) => x * Math.sin(Math.atan2(z, y)),
	cos: (x, y) => x * Math.cos(radians(y)),
	sin: (x, y) => x * Math.sin(radians(y)),
	tan: (x, y) => x * Math.tan(radians(y)),
	max: Math.max,
	min: Math.min,
	mod: Math.hypot,
	pin: (x, y, z) => (y < x ? x : y > z ? z : y),
	sqrt: (x) => Math.sqrt(x),
};
/** Outline of a shape with paths of its own; undefined when it cannot be read. */
export function customOutline(geometry: XmlElement, width: number, height: number): Outline[] | undefined {
	const [w, h, s] = [width, height, Math.min(width, height)];
	const values = new Map<string, number>(Object.entries({ w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss: s, ls: Math.max(w, h), cd2: 10800000, cd4: 5400000, cd8: 2700000, '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000 }));
	for (const part of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) values.set(`wd${part}`, w / part).set(`hd${part}`, h / part).set(`ssd${part}`, s / part);
	const get = (text: string | undefined): number => (text === undefined ? NaN : (values.get(text) ?? Number(text)));
	const guides = ['a:avLst', 'a:gdLst'].flatMap((name) => elements(child(geometry, name) ?? { name, head: name, children: [], empty: true }));
	if (guides.length > MAX_GUIDES) return undefined;
	for (const guide of guides) {
		const [name = '', x, y, z] = (attribute(guide, 'fmla') ?? '').trim().split(/\s+/);
		const formula = Object.hasOwn(FORMULAS, name) ? FORMULAS[name] : undefined;
		const key = attribute(guide, 'name');
		if (!formula || !key) return undefined;
		values.set(key, formula(get(x), get(y), get(z)));
	}
	const outlines: Outline[] = [];
	let sound = true;
	for (const path of elements(child(geometry, 'a:pathLst') ?? geometry)) {
		if (path.name !== 'a:path') continue;
		const size = (name: string): number => Number(attribute(path, name) ?? 0);
		const [sx, sy] = [size('w') ? w / size('w') : 1, size('h') ? h / size('h') : 1];
		const at = (point: XmlElement | undefined): [number, number] => {
			const [x, y] = [get(point && attribute(point, 'x')) * sx, get(point && attribute(point, 'y')) * sy];
			sound &&= Number.isFinite(x) && Number.isFinite(y);
			return [x, y];
		};
		const pen = new Pen();
		let start: [number, number] = [0, 0];
		let now = start;
		let open = false;
		for (const step of elements(path)) {
			const points = elements(step);
			if (step.name === 'a:moveTo') {
				pen.end(false);
				start = now = at(points[0]);
				pen.to(...now);
				open = true;
				continue;
			}
			if (step.name === 'a:close') {
				pen.end(true);
				now = start;
				open = false;
				continue;
			}
			// A step after a closed part goes on from its start.
			if (!open) pen.to(...now);
			open = true;
			if (step.name === 'a:lnTo') pen.to(...(now = at(points[0])));
			else if (step.name === 'a:arcTo') {
				const [rx, ry, from, by] = ['wR', 'hR', 'stAng', 'swAng'].map((name) => get(attribute(step, name))) as [number, number, number, number];
				sound &&= [rx, ry, from, by].every(Number.isFinite);
				if (sound) now = pen.arc(rx * sx, ry * sy, from, by).last;
			} else if (step.name === 'a:cubicBezTo' || step.name === 'a:quadBezTo') {
				const list = points.map(at);
				const [a, b, c] = list;
				if (!a || !b || (step.name === 'a:cubicBezTo' && !c)) return undefined;
				if (c) pen.curve(...a, ...b, ...c);
				else pen.curve(now[0] + ((a[0] - now[0]) * 2) / 3, now[1] + ((a[1] - now[1]) * 2) / 3, b[0] + ((a[0] - b[0]) * 2) / 3, b[1] + ((a[1] - b[1]) * 2) / 3, ...b);
				now = c ?? b;
			} else return undefined;
			if (!sound) return undefined;
		}
		const filled = (attribute(path, 'fill') ?? 'norm') !== 'none';
		const stroked = !['0', 'false'].includes(attribute(path, 'stroke') ?? '1');
		// An open part is filled as if it were closed.
		outlines.push(...pen.all.map((item) => ({ ...item, filled, stroked })));
	}
	return sound && outlines.length ? outlines : undefined;
}
