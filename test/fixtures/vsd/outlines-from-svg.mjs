// Collects the outlines of the shapes in Visio's SVG exports, in inches from the lower left corner of the page.
// usage: node outlines-from-svg.mjs <folder of <drawing>-<page id>.svg> <output.json>
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const [folder, output] = process.argv.slice(2);
const CURVE = 48;
const CONTAINERS = new Set(['g', 'defs', 'mask', 'marker', 'a', 'pattern', 'switch', 'clipPath']);
const DRAWN = new Set(['rect', 'path', 'ellipse', 'circle', 'polygon', 'polyline', 'line']);
const HIDDEN = new Set(['defs', 'mask', 'marker', 'pattern', 'clipPath']);

const multiply = (a, b) => [
	a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1],
	a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3],
	a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5],
];

function matrixOf(text = '') {
	let matrix = [1, 0, 0, 1, 0, 0];
	for (const [, name, list] of text.matchAll(/(\w+)\(([^)]*)\)/g)) {
		const v = list.split(/[ ,]+/).map(Number);
		const angle = (v[0] * Math.PI) / 180;
		const next = {
			translate: [1, 0, 0, 1, v[0], v[1] ?? 0],
			scale: [v[0], 0, 0, v[1] ?? v[0], 0, 0],
			rotate: [Math.cos(angle), Math.sin(angle), -Math.sin(angle), Math.cos(angle), 0, 0],
			matrix: v,
		}[name];
		if (!next) throw new Error(`transform ${name}`);
		matrix = multiply(matrix, next);
	}
	return matrix;
}

/** Points of an elliptical arc, after the notes on arcs in the SVG recommendation. */
function arc([x1, y1], rx, ry, degrees, large, sweep, [x2, y2]) {
	const [c, s] = [Math.cos((degrees * Math.PI) / 180), Math.sin((degrees * Math.PI) / 180)];
	const [dx, dy] = [(x1 - x2) / 2, (y1 - y2) / 2];
	const [x, y] = [c * dx + s * dy, c * dy - s * dx];
	const grow = Math.sqrt(Math.max(1, (x / rx) ** 2 + (y / ry) ** 2));
	const [a, b] = [rx * grow, ry * grow];
	const part = (a * y) ** 2 + (b * x) ** 2;
	const k = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, ((a * b) ** 2 - part) / part));
	const [cx, cy] = [(k * a * y) / b, (-k * b * x) / a];
	const from = Math.atan2((y - cy) / b, (x - cx) / a);
	let turn = Math.atan2((-y - cy) / b, (-x - cx) / a) - from;
	if (sweep && turn < 0) turn += 2 * Math.PI;
	if (!sweep && turn > 0) turn -= 2 * Math.PI;
	return Array.from({ length: CURVE }, (_, i) => {
		const t = from + (turn * (i + 1)) / CURVE;
		const [u, v] = [cx + a * Math.cos(t), cy + b * Math.sin(t)];
		return [c * u - s * v + (x1 + x2) / 2, s * u + c * v + (y1 + y2) / 2];
	});
}

function pathLines(text) {
	const tokens = text.match(/[A-Za-z]|-?[\d.]+(?:[eE][-+]?\d+)?/g) ?? [];
	const lines = [];
	let [i, command] = [0, ''];
	const next = () => Number(tokens[i++]);
	const point = () => [next(), next()];
	while (i < tokens.length) {
		if (/[A-Za-z]/.test(tokens[i])) command = tokens[i++];
		const line = lines.at(-1);
		const last = line?.at(-1);
		if (command === 'M') {
			lines.push([point()]);
			command = 'L';
		} else if (command === 'L') line.push(point());
		else if (command === 'Z' || command === 'z') line.push(line[0]);
		else if (command === 'A') line.push(...arc(last, next(), next(), next(), next(), next(), point()));
		else if (command === 'C') {
			const [p, q, end] = [point(), point(), point()];
			for (let n = 1; n <= CURVE; n++) {
				const [u, v] = [n / CURVE, 1 - n / CURVE];
				line.push([0, 1].map((k) => v ** 3 * last[k] + 3 * v * v * u * p[k] + 3 * v * u * u * q[k] + u ** 3 * end[k]));
			}
		} else throw new Error(`path ${command}`);
	}
	return lines;
}

function linesOf(tag, attributes) {
	const v = (name) => Number(attributes[name] ?? 0);
	if (tag === 'path') return pathLines(attributes.d);
	if (tag === 'line') return [[[v('x1'), v('y1')], [v('x2'), v('y2')]]];
	if (tag === 'rect') {
		const [x, y, right, low] = [v('x'), v('y'), v('x') + v('width'), v('y') + v('height')];
		return [[[x, y], [right, y], [right, low], [x, low], [x, y]]];
	}
	if (tag === 'polygon' || tag === 'polyline') {
		const points = attributes.points.trim().split(/\s+/).map((pair) => pair.split(',').map(Number));
		return [tag === 'polygon' ? [...points, points[0]] : points];
	}
	const [rx, ry] = [v('rx') || v('r'), v('ry') || v('r')];
	return [Array.from({ length: 4 * CURVE + 1 }, (_, i) => {
		const t = (i * Math.PI) / 2 / CURVE;
		return [v('cx') + rx * Math.cos(t), v('cy') + ry * Math.sin(t)];
	})];
}

function outlines(source) {
	const height = Number(/viewBox="0 0 [\d.]+ ([\d.]+)"/.exec(source)[1]);
	const hidden = new Set([...source.matchAll(/\.(st\d+) \{[^}]*visibility:hidden/g)].map(([, name]) => name));
	const text = source.replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, '').replace(/<!--[\s\S]*?-->/g, '');
	const stack = [{ matrix: [1, 0, 0, 1, 0, 0] }];
	const result = {};
	for (const [, close, tag, rest, self] of text.matchAll(/<(\/?)([a-zA-Z:]+)((?:\s+[\w:-]+="[^"]*")*)\s*(\/?)>/g)) {
		if (!CONTAINERS.has(tag) && !DRAWN.has(tag)) continue;
		if (close) {
			stack.pop();
			continue;
		}
		const a = Object.fromEntries([...rest.matchAll(/([\w:-]+)="([^"]*)"/g)].map(([, name, value]) => [name, value]));
		const top = stack.at(-1);
		const context = a['v:groupContext'];
		const own = (context === 'shape' || context === 'group') && a['v:mID'] !== undefined;
		const item = {
			matrix: multiply(top.matrix, matrixOf(a.transform)),
			id: own ? Number(a['v:mID']) : top.id,
			skip: top.skip || HIDDEN.has(tag) || ['shadow', 'backgroundPage', 'localMenu'].includes(context) || /^shadow/.test(a.id ?? ''),
		};
		if (!self) stack.push(item);
		if (!DRAWN.has(tag) || item.skip || item.id === undefined || a['v:rectContext'] || hidden.has(a.class)) continue;
		const m = item.matrix;
		// A corner rounded by the line format has no points of its own in the drawing.
		const lines = a.rx && tag === 'rect' ? [] : linesOf(tag, a);
		(result[item.id] ??= []).push(...lines.map((line) => line.flatMap(([x, y]) => [
			+((m[0] * x + m[2] * y + m[4]) / 72).toFixed(4),
			+((height - (m[1] * x + m[3] * y + m[5])) / 72).toFixed(4),
		])));
	}
	for (const [id, lines] of Object.entries(result)) if (!lines.length) delete result[id];
	return result;
}

const pages = {};
for (const file of readdirSync(folder).filter((name) => name.endsWith('.svg')).sort()) {
	const source = readFileSync(join(folder, file), 'utf8');
	const shown = /v:mID="(\d+)"[^>]*v:groupContext="foregroundPage"/.exec(source)?.[1];
	const [, name, id] = /^(.*)-(\d+)\.svg$/.exec(file);
	// A background page is exported as the page in front of it.
	if (shown === id) pages[`${name}/${id}`] = outlines(source);
}
writeFileSync(output, `{\n${Object.entries(pages).map(([name, shapes]) => `${JSON.stringify(name)}:${JSON.stringify(shapes)}`).join(',\n')}\n}\n`);
