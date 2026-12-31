/**
 * Turns the elements of an SVG document into shapes, texts and pictures at
 * their places on the page.
 *
 * @module svg/scene
 */

import { srgbByte } from '../utils/tiff-samples.js';
import { dataAddress, decodePicture, placePicture } from './bitmap.js';
import { applies, parseSvg, Styles, type Refuse, type Style, type SvgElement } from './document.js';
import type { Pen } from './emf-writer.js';
import { apply, boundsOf, cornersOf, determinant, flattened, IDENTITY, invert, joinBoxes, keepsShape, multiply, polygonOf, transformed, type Box, type Matrix, type Outline, type Segment } from './geometry.js';
import type { Gradient, Stop } from './gradient.js';
import { boundsOfItems, boxRegion, type Item, type Leaf, type Paint, type Region } from './render.js';
import { strokeArea } from './stroke.js';
import { angleOf, dashed, shapeOf, verticesOf } from './shapes.js';
import { layoutText } from './text-layout.js';
import { MeasuredPath, type TextLine } from './text-path.js';
import { isSvg, svgText } from './sniff.js';
import { clipShape } from './clip-shape.js';
import { angle, color, length, numbers, share, transform } from './values.js';

export type LoadImage = (address: string) => Uint8Array | undefined;
type View = readonly [width: number, height: number];
interface Context {
	readonly m: Matrix;
	readonly view: View;
	/** Paints of the shape that a marker belongs to. */
	readonly around?: { readonly fill: Paint | undefined; readonly stroke: Paint | undefined };
	/** Only the areas count: inside a clip path. */
	readonly clipping?: boolean;
}

const MAX_ITEMS = 200_000, MAX_DEPTH = 100, MAX_PATH_PARTS = 1_000_000;
/** A transform that says something; others are taken from the element that is referred to. */
const given = (text: string): boolean => /\S/.test(text) && text.trim() !== 'none' && transform(text) !== undefined;
const NOTHING: Region = { outline: polygonOf([[-1, -1], [-1, -1]]), evenOdd: false };
const DRAWN = /^(svg|g|a|use|switch|path|rect|circle|ellipse|line|polyline|polygon|text|image)$/;
const UNSUPPORTED = new Set(['foreignObject', 'video', 'audio', 'canvas', 'iframe', 'hatch', 'meshgradient', 'mesh']);
const about = (list: Iterable<readonly [number, number]>, m: Matrix): Box | undefined => boundsOf([...list].map(([x, y]) => apply(m, x, y)));
const scaleOf = (m: Matrix): number => Math.sqrt(Math.abs(determinant(m)));
/** Whether anything drawn with a transform can be seen; damaged files have numbers without end. */
const usable = (m: Matrix): boolean => m.every((value) => Math.abs(value) < 1e12) && Math.abs(determinant(m)) >= 1e-18;
const translated = (x: number, y: number): Matrix => [1, 0, 0, 1, x, y];
const grown = (box: Box, by: number): Box => ({ left: box.left - by, top: box.top - by, right: box.right + by, bottom: box.bottom + by });

/** From the coordinates of a `viewBox` to a viewport at the origin. */
export function viewMatrix(box: readonly number[], fit: string | undefined, width: number, height: number): Matrix {
	const [x, y, w, h] = box as [number, number, number, number], match = /x(Min|Mid|Max)Y(Min|Mid|Max)(?:\s+(meet|slice))?/.exec(fit ?? '') ?? [];
	if (/^\s*(defer\s+)?none/.test(fit ?? '')) return [width / w, 0, 0, height / h, (-x * width) / w, (-y * height) / h];
	const scale = match[3] === 'slice' ? Math.max(width / w, height / h) : Math.min(width / w, height / h), part = (word: string | undefined): number => (word === 'Min' ? 0 : word === 'Max' ? 1 : 0.5);
	return [scale, 0, 0, scale, (width - w * scale) * part(match[1]) - x * scale, (height - h * scale) * part(match[2]) - y * scale];
}
export function viewBox(element: SvgElement): readonly number[] | undefined {
	const list = numbers(element.attributes.get('viewBox') ?? '');
	return list.length === 4 && list[2]! > 0 && list[3]! > 0 ? list : undefined;
}

/** One area for several, where a metafile can say that. */
function union(regions: readonly { readonly region: Region; readonly bounds: Box }[], refuse: Refuse): Region {
	if (!regions.length) return NOTHING;
	if (regions.length === 1) return regions[0]!.region;
	const outlines = regions.map(({ region }) => (!('outline' in region) ? refuse('a clip path or mask of several texts') : region.pen ? { outline: strokeArea(flattened(region.outline, 0.05), region.pen, 0.05), evenOdd: false } : region));
	const apart = regions.every(({ bounds: a }, i) => regions.every(({ bounds: b }, k) => k <= i || a.right <= b.left || b.right <= a.left || a.bottom <= b.top || b.bottom <= a.top));
	const evenOdd = outlines[0]!.evenOdd;
	if (apart && outlines.every((region) => region.evenOdd === evenOdd)) return { outline: outlines.flatMap(({ outline }) => outline), evenOdd };
	if (outlines.some((region) => region.evenOdd)) refuse('a clip path or mask of several shapes with the even-odd rule');
	// All in the same sense, so that none takes away from another.
	return {
		evenOdd: false,
		outline: outlines.flatMap(({ outline }) => {
			let area = 0;
			for (const { points } of flattened(outline, 1)) points.forEach(([x, y], i) => { const [a, b] = points[(i + 1) % points.length]!; area += x * b - a * y; });
			return area < 0 ? reversed(outline) : outline;
		}),
	};
}
function reversed(outline: Outline): Segment[] {
	const out: Segment[] = [];
	let part: Segment[] = [];
	const finish = (): void => {
		if (!part.length) return;
		const ends = part.map((item) => (item[0] === 'C' ? [item[5], item[6]] : [item[1], item[2]]) as [number, number]);
		out.push(['M', ...ends[ends.length - 1]!]);
		for (let i = part.length - 1; i > 0; i--) { const item = part[i]!; out.push(item[0] === 'C' ? ['C', item[3], item[4], item[1], item[2], ...ends[i - 1]!] : ['L', ...ends[i - 1]!]); }
		out.push(['Z']);
		part = [];
	};
	for (const item of outline) {
		if (item[0] === 'M' || item[0] === 'Z') finish();
		if (item[0] !== 'Z') part.push(item);
	}
	finish();
	return out;
}

/** What documents inside of each other count together. */
interface Budget { items: number; /** Straight parts of the paths that texts stand on. */ parts: number; readonly level: number }

/** Colours in between that mix as light does. */
function linear(stops: readonly Stop[]): Stop[] {
	const light = (value: number): number => (value <= 10.31475 ? value / 3294.6 : ((value / 255 + 0.055) / 1.055) ** 2.4);
	return stops.flatMap((stop, i): Stop[] => {
		const next = stops[i + 1];
		if (!next || next.at === stop.at) return [stop];
		return Array.from({ length: 32 }, (_, k): Stop => {
			const part = k / 32;
			return { at: stop.at + (next.at - stop.at) * part, alpha: stop.alpha + (next.alpha - stop.alpha) * part, rgb: [0, 1, 2].map((c) => srgbByte(light(stop.rgb[c]!) * (1 - part) + light(next.rgb[c]!) * part)) as unknown as Stop['rgb'] };
		});
	});
}

export class Scene {
	readonly #styles: Styles;
	readonly #natural = new Map<SvgElement, Style>();
	readonly #pictures = new Map<string, ReturnType<typeof decodePicture>>();
	/** Paths under texts by the element that has them, then by direction and by the size that their transforms refer to. */
	readonly #paths = new Map<SvgElement, Map<string, MeasuredPath>>();
	#depth = 0;
	constructor(private readonly root: SvgElement, private readonly refuse: Refuse, private readonly load: LoadImage | undefined, private readonly budget: Budget = { items: 0, parts: 0, level: 0 }) {
		this.#styles = new Styles(root, refuse);
	}
	/** Style at the element's own place in the document. */
	#styleOf(element: SvgElement): Style {
		let style = this.#natural.get(element);
		if (!style) this.#natural.set(element, (style = this.#styles.of(element, element.parent ? this.#styleOf(element.parent) : {})));
		return style;
	}
	/** Size of the picture, in pixels. */
	size(): View {
		const style = this.#styleOf(this.root), box = viewBox(this.root), of = (name: string): number | undefined => (/%\s*$/.test(style[name] ?? '') ? undefined : length(style[name], { font: 16, percent: 0 }));
		const [width, height] = [of('width'), of('height')];
		if (width !== undefined && height !== undefined) return [width, height];
		if (!box) return [width ?? 300, height ?? 150];
		if (width !== undefined) return [width, (width * box[3]!) / box[2]!];
		return height === undefined ? [box[2]!, box[3]!] : [(height * box[2]!) / box[3]!, height];
	}
	draw(m: Matrix = IDENTITY): Item[] {
		const view = this.size(), items = this.#element(this.root, {}, { m, view }, view);
		if (m !== IDENTITY) return items;
		const page: Box = { left: 0, top: 0, right: view[0], bottom: view[1] }, style = this.#styleOf(this.root), back = style['background-color'] ?? style.background;
		if (back && !/^(none|transparent)$/i.test(back)) {
			const found = color(back, this.refuse) ?? this.refuse('a background that is not one colour');
			items.unshift({ region: boxRegion(page), paint: found, bounds: page });
		}
		const outside = boundsOfItems(items).some((box) => box.left < 0 || box.top < 0 || box.right > page.right || box.bottom > page.bottom);
		return outside ? [{ items, opacity: 1, clips: [boxRegion(page)] }] : items;
	}
	#count1(): void {
		if (++this.budget.items > MAX_ITEMS) this.refuse('more than 200,000 parts');
	}

	/** Contents of an element with a viewport of its own. */
	#viewport(element: SvgElement, style: Style, { m, ...rest }: Context, [width, height]: View, cut = !/^(visible|auto)$/.test(style.overflow ?? '')): Item[] {
		if (!(width > 0 && height > 0)) return [];
		// The edges of the picture itself are cut afterwards, and only where something is outside.
		if (!element.parent) cut = false;
		const box = viewBox(element), inner = box ? multiply(m, viewMatrix(box, element.attributes.get('preserveAspectRatio'), width, height)) : m;
		const items = this.#children(element, style, { ...rest, m: inner, view: box ? [box[2]!, box[3]!] : [width, height] });
		if (!cut || !items.length) return items;
		return [{ items, opacity: 1, clips: [{ outline: transformed(polygonOf([[0, 0], [width, 0], [width, height], [0, height]]), m), evenOdd: false }] }];
	}
	#children(element: SvgElement, style: Style, context: Context): Item[] {
		return element.children.flatMap((child) => (typeof child === 'string' ? [] : this.#element(child, style, context)));
	}

	/** Whether something in an element takes its paint from around it. */
	#mentions(element: SvgElement): boolean {
		return [...element.attributes.values()].some((value) => /context-(fill|stroke)/.test(value)) || element.children.some((child) => typeof child !== 'string' && this.#mentions(child));
	}
	#transform(element: SvgElement, style: Style, view: View): Matrix {
		if (!style.transform) return IDENTITY;
		const own = transform(style.transform) ?? (element.attributes.get('transform') === style.transform ? IDENTITY : this.refuse('a transform with an unknown form')), origin = style['transform-origin'];
		// The picture itself turns around its middle, as boxes do in CSS.
		return this.#about(own, origin ?? (element.parent ? undefined : 'center'), style, element.parent ? view : this.size());
	}
	#about(own: Matrix, origin: string | undefined, style: Style, view: View): Matrix {
		if (!origin) return own;
		if (style['transform-box'] && style['transform-box'] !== 'view-box') this.refuse('a transform box other than the view box');
		const words = origin.trim().split(/\s+/), turned = /^(top|bottom)$/.test(words[0]!) || /^(left|right)$/.test(words[1] ?? ''), [first = 'center', second = 'center'] = turned ? [words[1], words[0]] : words;
		const [x, y] = [first, second].map((part, i) => length(({ left: '0', top: '0', center: '50%', right: '100%', bottom: '100%' } as Record<string, string>)[part] ?? part, { font: Number(style['font-size']), percent: view[i]! }) ?? this.refuse('a transform origin of an unknown form')) as [number, number];
		return multiply(multiply(translated(x, y), own), translated(-x, -y));
	}

	#element(element: SvgElement, parent: Style, context: Context, instance?: View): Item[] {
		const { name, attributes } = element;
		if (!DRAWN.test(name) && !(name === 'symbol' && instance) && !UNSUPPORTED.has(name)) return [];
		this.#count1();
		if (!applies(element)) return [];
		const style = this.#styles.of(element, parent);
		if (style.display === 'none') return [];
		if (UNSUPPORTED.has(name)) return this.refuse(`the element ${name}`);
		if (style.filter && style.filter !== 'none') this.refuse('a filter');
		if (style['mix-blend-mode'] && style['mix-blend-mode'] !== 'normal') this.refuse('a blend mode');
		if (this.#depth > MAX_DEPTH) this.refuse('elements that use each other in a circle, or more than 100 levels');
		let { m } = context;
		if (style.transform) m = multiply(m, this.#transform(element, style, context.view));
		if (!usable(m)) return [];
		const inside: Context = { ...context, m };
		this.#depth++;
		const items = this.#content(element, style, inside, instance);
		this.#depth--;
		if (!items.length) return items;
		const mask = context.clipping ? undefined : this.#mask(style, items, inside), opacity = context.clipping ? 1 : share(style.opacity, 1) * (mask?.share ?? 1), clips = [...this.#clips(style, items, inside, new Set()), ...(mask?.regions ?? [])];
		return opacity >= 0.998 && !clips.length ? items : [{ items, opacity, clips }];
	}

	#content(element: SvgElement, style: Style, context: Context, instance?: View): Item[] {
		const { name, attributes } = element, { m, view } = context, lengths = { font: Number(style['font-size'] ?? 16) }, sides = [view[0], view[1], Math.hypot(...view) / Math.SQRT2];
		const get = (key: string, side: 0 | 1 | 2): number | undefined => length(style[key] ?? attributes.get(key), { ...lengths, percent: sides[side]! });
		switch (name) {
			case 'g':
			case 'a': return this.#children(element, style, context);
			case 'switch': {
				const chosen = element.children.find((child): child is SvgElement => typeof child !== 'string' && DRAWN.test(child.name) && applies(child));
				return chosen ? this.#element(chosen, style, context) : [];
			}
			case 'svg':
			case 'symbol': {
				const size: View = instance ?? [get('width', 0) ?? view[0], get('height', 1) ?? view[1]];
				return this.#viewport(element, style, { ...context, m: multiply(m, translated(get('x', 0) ?? 0, get('y', 1) ?? 0)) }, size);
			}
			case 'use': {
				const target = this.#styles.byId(attributes.get('href'));
				if (!target) return /^\s*#/.test(attributes.get('href') ?? '#') ? [] : this.refuse('an element of another file');
				const taken = (kind: 'fill' | 'stroke'): Paint | undefined => {
					if (!/^\s*url\(/.test(style[kind] ?? '')) return this.#paint(style, kind, { left: 0, top: 0, right: 1, bottom: 1 }, context);
					return target && this.#mentions(target) ? this.refuse('a context paint that is a gradient or pattern') : undefined;
				};
				const place = { ...context, around: { fill: taken('fill'), stroke: taken('stroke') }, m: multiply(m, translated(get('x', 0) ?? 0, get('y', 1) ?? 0)) }, own = this.#styles.of(target, style);
				const size = (key: 'width' | 'height', side: 0 | 1): number => get(key, side) ?? length(own[key], { ...lengths, percent: sides[side]! }) ?? view[side];
				return this.#element(target, style, place, target.name === 'symbol' || target.name === 'svg' ? [size('width', 0), size('height', 1)] : undefined);
			}
			case 'image': return this.#image(element, style, context, get);
			case 'text': return this.#text(element, style, context);
			default: return this.#shape(shapeOf(name, (key) => style[key] ?? attributes.get(key), get) ?? [], element, style, context, get);
		}
	}

	#shape(outline: Outline, element: SvgElement, style: Style, context: Context, get: (key: string, side: 0 | 1 | 2) => number | undefined): Item[] {
		const { m, view, clipping } = context, size = scaleOf(m), fine = 0.1 / Math.max(size, 1e-9), points = flattened(outline, fine), box = boundsOf(points.flatMap((part) => part.points)), hidden = /^(hidden|collapse)$/.test(style.visibility ?? '');
		if (!box || !outline.length || (hidden && clipping)) return [];
		const page = transformed(outline, m), bounds = about(points.flatMap((part) => part.points), m), evenOdd = style[clipping ? 'clip-rule' : 'fill-rule'] === 'evenodd' && points.length + (points[0]!.points.length > 4 ? 1 : 0) > 1;
		if (!bounds) return [];
		if (clipping) return element.name === 'line' ? [] : [{ region: { outline: page, evenOdd }, paint: { rgb: [0, 0, 0], alpha: 1 }, bounds }];
		const ghost: Item = { region: { outline: page, evenOdd: false }, paint: { rgb: [0, 0, 0], alpha: 0 }, bounds };
		if (hidden) return [ghost];
		const fill = this.#paint(style, 'fill', box, context), stroke = this.#paint(style, 'stroke', box, context), parts: Record<string, Item[]> = { fill: [], stroke: [], markers: [] };
		if (fill && element.name !== 'line') parts.fill!.push({ region: { outline: page, evenOdd }, paint: fill, bounds });
		const width = length(style['stroke-width'] ?? '1', { font: Number(style['font-size'] ?? 16), percent: Math.hypot(...view) / Math.SQRT2 }) ?? 1;
		if (stroke && width > 0) {
			const leaf = this.#stroke(outline, points, style, m, width, stroke, bounds, element, fine, Math.hypot(...view) / Math.SQRT2);
			if (leaf) parts.stroke!.push(leaf);
		}
		if (/^(path|line|polyline|polygon)$/.test(element.name)) parts.markers = this.#markers(outline, style, context, width, { fill, stroke });
		const words = (style['paint-order'] ?? '').split(/\s+/), order = words.every((word) => word in parts) && new Set(words).size === words.length ? words : [];
		if (!parts.fill!.length) parts.fill!.push(ghost);
		return [...new Set([...order, 'fill', 'stroke', 'markers'])].flatMap((word) => parts[word]!);
	}
	#stroke(outline: Outline, points: ReturnType<typeof flattened>, style: Style, m: Matrix, width: number, paint: Paint, bounds: Box, element: SvgElement, fine: number, diagonal: number): Leaf | undefined {
		const fixed = style['vector-effect'] === 'non-scaling-stroke', given = style['stroke-linecap'], corner = style['stroke-linejoin'], miter = Math.max(1, Number(style['stroke-miterlimit'] ?? 4) || 4);
		const cap = given === 'round' || given === 'square' ? given : 'butt', join = corner === 'round' || corner === 'bevel' ? corner : 'miter', size = scaleOf(m);
		let line = fixed ? transformed(outline, m) : outline;
		const at = fixed ? IDENTITY : m;
		const list = /^\s*(none)?\s*$/.test(style['stroke-dasharray'] ?? '') ? [] : style['stroke-dasharray']!.split(/[\s,]+/).filter(Boolean).map((part) => length(part, { font: Number(style['font-size'] ?? 16), percent: diagonal }) ?? -1);
		if (list.length && list.every((value) => value >= 0) && list.some((value) => value > 0)) {
			const stated = Number(element.attributes.get('pathLength')), real = stated > 0 ? points.reduce((sum, { points: p, closed }) => sum + p.reduce((all, [x, y], i) => { const next = p[i + 1] ?? (closed ? p[0]! : undefined); return all + (next ? Math.hypot(next[0] - x, next[1] - y) : 0); }, 0), 0) / stated : 1;
			line = dashed(line, list.map((value) => value * real), (length(style['stroke-dashoffset'], { font: Number(style['font-size'] ?? 16), percent: diagonal }) ?? 0) * real, fixed ? 0.1 : fine) ?? this.refuse('a line of more than 100,000 dashes');
			if (!line.length) return undefined;
		}
		// A part without length shows its caps, which need a direction.
		else if (cap !== 'butt' && points.some(({ points: part }) => part.every(([x, y]) => x === part[0]![0] && y === part[0]![1]))) {
			const dots = points.filter(({ points: part, closed }) => (part.length > 1 || closed) && part.every(([x, y]) => x === part[0]![0] && y === part[0]![1]));
			line = [...line, ...dots.flatMap(({ points: [first] }): Segment[] => { const [x, y] = fixed ? apply(m, ...first!) : first!; return [['M', x, y], ['L', x + (fixed ? 0.1 : fine), y]]; })];
		}
		const spread = (width / 2) * (join === 'miter' && outline.length > 2 ? Math.min(miter, 4) : 1.5) * (fixed ? 1 : Math.max(Math.hypot(m[0], m[1]), Math.hypot(m[2], m[3])));
		const pen = (scale: number): Pen => ({ width: width * scale, cap, join, miter });
		if (keepsShape(at)) return { region: { outline: transformed(line, at), evenOdd: false, pen: pen(fixed ? 1 : size) }, paint, bounds: grown(bounds, spread) };
		// Pens are round; a transform that is not even makes something else of them.
		return { region: { outline: transformed(strokeArea(flattened(line, fine), { width, cap, join, miter }, fine), at), evenOdd: false, line: true }, paint, bounds: grown(bounds, spread) };
	}
	#markers(outline: Outline, style: Style, context: Context, width: number, around: Context['around']): Item[] {
		if (context.clipping || !['start', 'mid', 'end'].some((place) => /url\(/.test(style[`marker-${place}`] ?? ''))) return [];
		const vertices = verticesOf(outline), last = vertices.length - 1;
		return vertices.flatMap((vertex, i): Item[] => {
			// A line of one point has both a start and an end.
			const places = [...(i === 0 ? ['start'] : []), ...(i > 0 && i < last ? ['mid'] : []), ...(i === last ? ['end'] : [])];
			return places.flatMap((place): Item[] => {
				const marker = this.#target(style[`marker-${place}`]);
				if (marker?.name !== 'marker') return [];
				this.#count1();
				const own = this.#styleOf(marker), read = (key: string, side: 0 | 1): number => length(marker.attributes.get(key), { font: 16, percent: context.view[side] }) ?? 3;
				const [mw, mh] = [read('markerWidth', 0), read('markerHeight', 1)], box = viewBox(marker), orient = marker.attributes.get('orient') ?? '0';
				if (!(mw > 0 && mh > 0)) return [];
				const turn = /^auto/.test(orient) ? angleOf(vertex) + (orient === 'auto-start-reverse' && place === 'start' ? 180 : 0) : angle(orient), scale = marker.attributes.get('markerUnits') === 'userSpaceOnUse' ? 1 : width, rad = (turn * Math.PI) / 180;
				const inner = box ? viewMatrix(box, marker.attributes.get('preserveAspectRatio'), mw, mh) : IDENTITY, word = (value: string | undefined, all: number): string => ({ left: '0', top: '0', center: String(all / 2), right: String(all), bottom: String(all) })[value ?? ''] ?? value ?? '0';
				const [rx, ry] = apply(inner, length(word(marker.attributes.get('refX'), box?.[2] ?? mw), { font: 16, percent: box?.[2] ?? mw }) ?? 0, length(word(marker.attributes.get('refY'), box?.[3] ?? mh), { font: 16, percent: box?.[3] ?? mh }) ?? 0);
				const at = multiply(multiply(context.m, [Math.cos(rad) * scale, Math.sin(rad) * scale, -Math.sin(rad) * scale, Math.cos(rad) * scale, vertex.x, vertex.y]), translated(-rx, -ry));
				if (!usable(at)) return [];
				if (this.#depth > MAX_DEPTH) this.refuse('elements that use each other in a circle, or more than 100 levels');
				this.#depth++;
				const items = this.#viewport(marker, own, { m: at, view: [mw, mh], ...(around && { around }) }, [mw, mh]);
				this.#depth--;
				return items;
			});
		});
	}

	#target(value: string | undefined): SvgElement | undefined {
		const address = /^\s*url\(\s*(?:"([^"]*)"|'([^']*)'|([^)]*?))\s*\)/.exec(value ?? '');
		if (!address) return undefined;
		const link = (address[1] ?? address[2] ?? address[3])!;
		if (!link.includes('#') || !/^#/.test(link.trim())) this.refuse('a reference to another file');
		return this.#styles.byId(link);
	}
	#paint(style: Style, kind: 'fill' | 'stroke', box: Box, context: Context): Paint | undefined {
		const alpha = share(style[`${kind}-opacity`], 1), text = style[kind] ?? (kind === 'fill' ? 'black' : 'none');
		const plain = (value: string): Paint | undefined => {
			if (value === 'none' || !value) return undefined;
			if (/^context-(fill|stroke)$/.test(value)) { const taken = context.around?.[value === 'context-fill' ? 'fill' : 'stroke']; return taken && { ...taken, alpha: taken.alpha * alpha }; }
			const found = color(/^currentcolor$/i.test(value) ? (style.color ?? 'black') : value, this.refuse) ?? (kind === 'fill' ? { rgb: [0, 0, 0] as const, alpha: 1 } : undefined);
			return found && { rgb: found.rgb, alpha: found.alpha * alpha };
		};
		if (!/^\s*url\(/.test(text)) return plain(text);
		const target = this.#target(text), other = text.replace(/^\s*url\([^)]*\)\s*/, '');
		if (target?.name === 'pattern') return this.#pattern(target, box, context, alpha) ?? plain(other);
		if (target && UNSUPPORTED.has(target.name)) this.refuse(`the element ${target.name}`);
		if (target?.name !== 'linearGradient' && target?.name !== 'radialGradient') return plain(other);
		return this.#gradient(target, box, context, alpha) ?? plain(other);
	}
	/** An element and those it takes missing attributes from. */
	#chain(element: SvgElement): { get: (name: string, valid?: (value: string) => boolean) => string | undefined; list: SvgElement[] } {
		const list = [element];
		for (let next = element; list.length < 50; ) {
			const from = this.#styles.byId(next.attributes.get('href'));
			if (!from || from.name.replace(/^(linear|radial)/, '') !== element.name.replace(/^(linear|radial)/, '') || list.includes(from)) break;
			list.push((next = from));
		}
		return { list, get: (name, valid) => list.find((item) => item.attributes.has(name) && (!valid || valid(item.attributes.get(name)!)) && (item.name === element.name || /^(gradient|spread)/.test(name)))?.attributes.get(name) };
	}
	#gradient(element: SvgElement, box: Box, { m, view }: Context, alpha: number): Paint | undefined {
		const { list, get } = this.#chain(element), stops: Stop[] = [];
		for (const child of list.find((item) => item.children.some((part) => typeof part !== 'string' && part.name === 'stop'))?.children ?? []) {
			if (typeof child === 'string' || child.name !== 'stop') continue;
			const style = this.#styleOf(child), found = color(/^currentcolor$/i.test(style['stop-color'] ?? '') ? (style.color ?? 'black') : (style['stop-color'] ?? 'black'), this.refuse) ?? { rgb: [0, 0, 0] as const, alpha: 1 };
			stops.push({ at: Math.max(stops[stops.length - 1]?.at ?? 0, share(child.attributes.get('offset'), 0)), rgb: found.rgb, alpha: found.alpha * share(style['stop-opacity'], 1) });
			if (stops.length > 1000) this.refuse('a gradient of more than 1,000 colours');
		}
		if (this.#styleOf(element)['color-interpolation'] === 'linearRGB') stops.splice(0, stops.length, ...linear(stops));
		const last = stops[stops.length - 1];
		if (!last) return undefined;
		const solid: Paint = { rgb: last.rgb, alpha: last.alpha * alpha };
		if (stops.length === 1) return solid;
		const relative = get('gradientUnits') !== 'userSpaceOnUse', [w, h] = [box.right - box.left, box.bottom - box.top];
		if (relative && !(w > 0 && h > 0)) return undefined;
		const own = this.#about(transform(get('gradientTransform', given)) ?? IDENTITY, this.#styleOf(element)['transform-origin'], this.#styleOf(element), relative ? [1, 1] : view), space = multiply(relative ? multiply(m, [w, 0, 0, h, box.left, box.top]) : m, own), sides = relative ? [1, 1, 1] : [view[0], view[1], Math.hypot(...view) / Math.SQRT2];
		if (!usable(space)) return undefined;
		const read = (name: string, side: 0 | 1 | 2, other: string): number => length(get(name), { font: 16, percent: sides[side]! }) ?? length(other, { font: 16, percent: sides[side]! })!, method = get('spreadMethod'), spread = method === 'repeat' || method === 'reflect' ? method : 'pad';
		if (element.name === 'linearGradient') {
			const [x1, y1, x2, y2] = [read('x1', 0, '0%'), read('y1', 1, '0%'), read('x2', 0, '100%'), read('y2', 1, '0%')], [dx, dy] = [x2 - x1, y2 - y1];
			if (Math.hypot(dx, dy) < 1e-9) return solid;
			return { alpha, gradient: { spread, stops, matrix: multiply(space, [dx, dy, -dy, dx, x1, y1]) } };
		}
		const [cx, cy, r, inner] = [read('cx', 0, '50%'), read('cy', 1, '50%'), read('r', 2, '50%'), read('fr', 2, '0%')];
		let [fx, fy] = [get('fx') === undefined ? cx : read('fx', 0, '50%'), get('fy') === undefined ? cy : read('fy', 1, '50%')];
		if (!(r > 0) || inner >= r) return solid;
		// A focus outside of the circle moves onto its edge.
		const away = Math.hypot(fx - cx, fy - cy), most = (r - inner) * 0.99;
		if (away > most) [fx, fy] = [cx + ((fx - cx) * most) / away, cy + ((fy - cy) * most) / away];
		const gradient: Gradient = { spread, stops, matrix: space, circles: { from: [fx, fy, Math.max(0, inner)], to: [cx, cy, r] } };
		return { alpha, gradient };
	}
	#pattern(element: SvgElement, box: Box, { m, view }: Context, alpha: number): Paint | undefined {
		const { list, get } = this.#chain(element), relative = get('patternUnits') !== 'userSpaceOnUse', [bw, bh] = [box.right - box.left, box.bottom - box.top], read = (name: string, side: 0 | 1): number => length(get(name), { font: 16, percent: relative ? 1 : view[side] }) ?? 0;
		let [x, y, w, h] = [read('x', 0), read('y', 1), read('width', 0), read('height', 1)];
		if (relative) [x, y, w, h] = [box.left + x * bw, box.top + y * bh, w * bw, h * bh];
		const own = list.find((item) => item.children.some((part) => typeof part !== 'string' && part.name)), frame = list.map(viewBox).find(Boolean), space = multiply(m, this.#about(transform(get('patternTransform', given)) ?? IDENTITY, this.#styleOf(element)['transform-origin'], this.#styleOf(element), view)), back = invert(space);
		if (!own || !back || !usable(space) || !(w > 0 && h > 0)) return undefined;
		if (this.#depth > MAX_DEPTH) this.refuse('elements that use each other in a circle, or more than 100 levels');
		const inner = frame ? viewMatrix(frame, get('preserveAspectRatio'), w, h) : get('patternContentUnits') === 'objectBoundingBox' ? ([bw, 0, 0, bh, 0, 0] as const) : IDENTITY, shown = about(cornersOf(box), m), area = shown && about(cornersOf(shown), back);
		if (!area) return undefined;
		const [left, right, top, bottom] = [Math.floor((area.left - x) / w), Math.ceil((area.right - x) / w), Math.floor((area.top - y) / h), Math.ceil((area.bottom - y) / h)];
		// Wide lines reach further than the shape; one more row on each side covers them.
		if ((right - left + 2) * (bottom - top + 2) > 10000) this.refuse('a pattern that repeats more than 10,000 times');
		const tiles: Item[] = [], style = this.#styleOf(own);
		this.#depth++;
		for (let j = top - 1; j <= bottom; j++)
			for (let i = left - 1; i <= right; i++) {
				this.#count1();
				const at = multiply(space, translated(x + i * w, y + j * h)), items = this.#children(own, style, { m: multiply(at, inner), view: frame ? [frame[2]!, frame[3]!] : [w, h] });
				if (!items.length) continue;
				const tile = polygonOf(([[0, 0], [w, 0], [w, h], [0, h]] as const).map(([px, py]) => apply(at, px, py))), edge = about([[0, 0], [w, 0], [w, h], [0, h]], at)!, all = joinBoxes(boundsOfItems(items)) ?? edge, upright = Math.abs(at[1]) + Math.abs(at[2]) < 1e-9;
				if (style.overflow === 'visible' || (upright && all.left >= edge.left - 1e-6 && all.top >= edge.top - 1e-6 && all.right <= edge.right + 1e-6 && all.bottom <= edge.bottom + 1e-6)) tiles.push(...items);
				else tiles.push({ items, opacity: 1, clips: [{ outline: tile, evenOdd: false }] });
			}
		this.#depth--;
		return { tiles, alpha };
	}

	/** Regions of a `clip-path`: what is drawn has to be in all of them. */
	#clips(style: Style, items: readonly Item[], context: Context, seen: Set<SvgElement>): Region[] {
		const value = style['clip-path'];
		if (!value || value === 'none') return [];
		if (!/^\s*url\(/.test(value)) return this.#clipShape(value, style, items, context);
		const element = this.#target(value);
		if (element?.name !== 'clipPath') return [];
		if (seen.has(element)) this.refuse('clip paths that use each other in a circle');
		seen.add(element);
		const space = this.#space(element.attributes.get('clipPathUnits') === 'objectBoundingBox', items, multiply(context.m, this.#transform(element, this.#styleOf(element), context.view)), context.m);
		if (!space) return [NOTHING];
		this.#depth++;
		// Groups have no place here; a `use` has, of one shape.
		const parts = element.children.flatMap((child) => (typeof child === 'string' || /^(g|svg|a|switch|image)$/.test(child.name) || (child.name === 'use' && /^(g|svg|symbol|use)$/.test(this.#styles.byId(child.attributes.get('href'))?.name ?? '')) ? [] : this.#element(child, this.#styleOf(element), { m: space, view: context.view, clipping: true })));
		this.#depth--;
		// A clip path on one shape of several cannot be told from the others.
		const flat = parts.length === 1 && 'items' in parts[0]! ? parts[0] : undefined, leaves = (flat?.items ?? parts).map((item) => ('region' in item ? item : this.refuse('a clip path of parts that are clipped themselves')));
		return [union(leaves, this.refuse), ...(flat?.clips ?? []), ...this.#clips(this.#styleOf(element), items, context, seen)];
	}
	/** A basic shape of CSS in the box around what it cuts. */
	#clipShape(value: string, style: Style, items: readonly Item[], { m }: Context): Region[] {
		const shape = clipShape(value, Number(style['font-size'] ?? 16), this.refuse);
		if (!shape) return [];
		const box = this.#boxOf(items, m, shape.box === 'stroke');
		if (!box) return [NOTHING];
		const [width, height] = [box.right - box.left, box.bottom - box.top], outline = shape.outline?.(width, height) ?? polygonOf([[0, 0], [width, 0], [width, height], [0, height]]);
		return outline.length ? [{ outline: transformed(outline, multiply(m, translated(box.left, box.top))), evenOdd: shape.evenOdd }] : [NOTHING];
	}
	/** Coordinates of the contents of a clip path or mask. */
	#space(relative: boolean, items: readonly Item[], m: Matrix, base: Matrix): Matrix | undefined {
		if (!relative) return m;
		const own = this.#boxOf(items, base, false);
		return own && own.right > own.left && own.bottom > own.top ? multiply(m, [own.right - own.left, 0, 0, own.bottom - own.top, own.left, own.top]) : undefined;
	}
	/** The box around the shapes, with or without their lines, in the coordinates that `base` places on the page. */
	#boxOf(items: readonly Item[], base: Matrix, lines: boolean): Box | undefined {
		const leaves = (list: readonly Item[]): Item[] => list.flatMap((item) => ('items' in item ? leaves(item.items) : [item]));
		const all = leaves(items), filled = all.filter((item) => !('region' in item && 'outline' in item.region && (item.region.pen || item.region.line))), back = invert(base);
		if (!back) return undefined;
		return joinBoxes((lines || !filled.length ? all : filled).map((item) => {
			const { region, bounds, frame } = item as Leaf;
			if (lines && 'outline' in region && region.pen) return about(strokeArea(flattened(region.outline, 0.1), region.pen, 0.1).flatMap((part) => (part.length > 2 ? [[part[part.length - 2] as number, part[part.length - 1] as number] as const] : [])), back);
			return frame ? about(frame, back) : 'outline' in region ? about(flattened(region.outline, 0.1).flatMap(({ points }) => points), back) : about(cornersOf(bounds), back);
		}));
	}
	/** A mask of one colour or nothing is a clip path with an opacity; metafiles have no others. */
	#mask(own: Style, items: readonly Item[], context: Context): { readonly regions: readonly Region[]; readonly share: number } | undefined {
		const value = own.mask;
		if (!value || value === 'none') return undefined;
		const element = this.#target(value);
		if (element?.name !== 'mask') return undefined;
		const { attributes } = element, style = this.#styleOf(element), relative = attributes.get('maskUnits') !== 'userSpaceOnUse', frame = this.#space(relative, items, context.m, context.m), space = this.#space(attributes.get('maskContentUnits') === 'objectBoundingBox', items, context.m, context.m);
		if (!frame || !space) return { regions: [NOTHING], share: 1 };
		if (style.mask && style.mask !== 'none') this.refuse('a mask with a mask');
		if (own['mask-mode'] && own['mask-mode'] !== 'match-source') this.refuse('a mask mode');
		const read = (name: string, side: 0 | 1, other: string): number => length(style[name] ?? other, { font: 16, percent: relative ? 1 : context.view[side] }) ?? 0, [x, y, w, h] = [read('x', 0, '-10%'), read('y', 1, '-10%'), read('width', 0, '120%'), read('height', 1, '120%')];
		if (this.#depth > MAX_DEPTH) this.refuse('elements that use each other in a circle, or more than 100 levels');
		this.#depth++;
		const parts = this.#children(element, style, { m: space, view: context.view });
		this.#depth--;
		const alpha = /mask-type\s*:\s*alpha/.test(attributes.get('style') ?? '') || attributes.get('mask-type') === 'alpha';
		const lightOf = ({ paint }: Leaf): number => ('rgb' in paint ? paint.alpha * (alpha ? 1 : (0.2126 * paint.rgb[0] + 0.7152 * paint.rgb[1] + 0.0722 * paint.rgb[2]) / 255) : NaN);
		const leaves = parts.map((item): Leaf => ('region' in item && 'paint' in item && 'rgb' in item.paint ? item : this.refuse('a mask that is not made of plain shapes'))), light = leaves[0] ? lightOf(leaves[0]) : 1;
		if (leaves.some((leaf) => Math.abs(lightOf(leaf) - light) > 0.002) || (leaves.length > 1 && leaves.some(({ paint }) => paint.alpha < 0.998))) this.refuse('a mask of several colours');
		return { share: light, regions: [union(leaves, this.refuse), { outline: transformed(polygonOf([[x, y], [x + w, y], [x + w, y + h], [x, y + h]]), frame), evenOdd: false }] };
	}

	#image(element: SvgElement, style: Style, { m, clipping }: Context, get: (key: string, side: 0 | 1 | 2) => number | undefined): Item[] {
		const address = element.attributes.get('href');
		if (!address || clipping || /^(hidden|collapse)$/.test(style.visibility ?? '')) return [];
		const [x, y] = [get('x', 0) ?? 0, get('y', 1) ?? 0];
		let source = this.#pictures.get(address);
		const place = (width: number, height: number): { at: Matrix; inner: Matrix; w: number; h: number } | undefined => {
			const given = [get('width', 0), get('height', 1)], w = given[0] ?? (given[1] === undefined ? width : (given[1] * width) / height), h = given[1] ?? (w * height) / width;
			return w > 0 && h > 0 ? { w, h, at: multiply(m, translated(x, y)), inner: viewMatrix([0, 0, width, height], element.attributes.get('preserveAspectRatio'), w, h) } : undefined;
		};
		const square = [[0, 0], [1, 0], [1, 1], [0, 1]] as const;
		if (!source) {
			const file = dataAddress(address) ?? (/^\s*data:/i.test(address) ? undefined : this.load ? this.load(address) : this.refuse('a picture in another file'));
			if (!file) this.refuse('a picture that is missing or damaged');
			if (isSvg(file!)) {
				if (this.budget.level > 4) this.refuse('pictures inside of each other on more than 5 levels');
				// As in browsers, a document inside cannot load files of its own.
				const inside = new Scene(parseSvg(svgText(file!), this.refuse), this.refuse, undefined, { ...this.budget, level: this.budget.level + 1 }), found = place(...inside.size());
				if (!found) return [];
				const items = inside.draw(multiply(found.at, found.inner));
				this.budget.items = inside.budget.items;
				this.budget.parts = inside.budget.parts;
				return items.length ? [{ items, opacity: 1, clips: [{ outline: polygonOf(square.map(([px, py]) => apply(found.at, px * found.w, py * found.h))), evenOdd: false }] }] : [];
			}
			source = decodePicture(file!);
			if (!source) this.refuse('a picture inside that is damaged or not PNG, JPEG, GIF or SVG');
			this.#pictures.set(address, source);
		}
		const { width, height } = source!, found = place(width, height);
		if (!found) return [];
		const { w, h, at } = found, inner = multiply(found.inner, [width, 0, 0, height, 0, 0]), whole = multiply(at, inner), placed = placePicture(source!, whole);
		if (!placed) return [];
		const region: Region = { outline: polygonOf(square.map(([px, py]) => apply(whole, px, py))), evenOdd: false };
		const item: Item = { region, bitmap: { ...placed.pixels, opaque: placed.opaque }, alpha: 1, bounds: placed.bounds, frame: square.map(([px, py]) => apply(at, px * w, py * h)) };
		const over = inner[4] < -1e-6 || inner[5] < -1e-6 || inner[4] + inner[0] > w + 1e-6 || inner[5] + inner[3] > h + 1e-6;
		return over ? [{ items: [item], opacity: 1, clips: [{ outline: polygonOf(square.map(([px, py]) => apply(at, px * w, py * h))), evenOdd: false }] }] : [item];
	}

	/** The path of a `textPath`; undefined where browsers show no text. */
	#textLine(element: SvgElement, view: View): TextLine | undefined {
		const own = element.attributes.get('path'), target = own === undefined ? this.#styles.byId(element.attributes.get('href')) : undefined;
		if (own === undefined && !target && !/^\s*#/.test(element.attributes.get('href') ?? '#')) this.refuse('a reference to another file');
		if (own === undefined && target?.name !== 'path') return undefined;
		const style = target && this.#styleOf(target), back = element.attributes.get('side') === 'right', key = `${back} ${style?.transform ? view : ''}`, owner = target ?? element;
		const known = this.#paths.get(owner) ?? new Map<string, MeasuredPath>();
		this.#paths.set(owner, known);
		let path = known.get(key);
		if (!path) {
			const outline = shapeOf('path', () => own ?? style?.d ?? target?.attributes.get('d'), () => undefined) ?? [], placed = style?.transform ? transformed(outline, this.#transform(target!, style, view)) : outline;
			path = new MeasuredPath(back ? reversed(placed) : placed);
			if ((this.budget.parts += path.size) > MAX_PATH_PARTS) this.refuse('text along paths of more than 1,000,000 parts');
			known.set(key, path);
		}
		// A length that the file states for the path counts for the start too.
		const start = element.attributes.get('startOffset'), stated = Number(target?.attributes.get('pathLength')), font = Number(this.#styleOf(element)['font-size']);
		return { path, start: (length(start, { font, percent: path.length }) ?? 0) * (stated > 0 && !/%\s*$/.test(start ?? '') ? path.length / stated : 1) };
	}

	#text(element: SvgElement, style: Style, context: Context): Item[] {
		const { m, view, clipping } = context, runs = layoutText(element, style, this.#styles, view, this.refuse, (part) => this.#textLine(part, view)), size = scaleOf(m), out: Leaf[] = [];
		const place = (run: (typeof runs)[number]): { local: Matrix; box: Box } => {
			const rad = (run.turn * Math.PI) / 180, local = multiply(multiply(translated(run.x, run.y), [Math.cos(rad), Math.sin(rad), -Math.sin(rad), Math.cos(rad), 0, 0]), [run.stretch, 0, 0, 1, 0, 0]), width = run.width / run.stretch;
			const left = run.anchor === 'middle' ? -width / 2 : run.anchor === 'end' ? -width : 0;
			return { local, box: { left, right: left + width, top: -0.905 * run.font.size, bottom: 0.212 * run.font.size } };
		};
		const places = runs.map(place), whole = joinBoxes(places.map(({ local, box }) => about(cornersOf(box), local)));
		if (!whole) return [];
		let row: number | undefined;
		runs.forEach((run, i) => {
			const { local, box } = places[i]!, own = run.style, size1 = run.font.size;
			this.#count1();
			if (/^(hidden|collapse)$/.test(own.visibility ?? '') || !(size1 > 0)) { row = undefined; return; }
			const at = multiply(m, local), upright = at[0] > 0 && Math.abs(at[1]) + Math.abs(at[2]) < 1e-9 && Math.abs(at[0] - at[3]) < 1e-6 * at[0], world: Matrix | undefined = upright ? undefined : [at[0] / size, at[1] / size, at[2] / size, at[3] / size, at[4], at[5]];
			const base = { text: run.text, x: upright ? at[4] : 0, y: upright ? at[5] : 0, font: { ...run.font, size: size1 * size }, anchor: run.anchor, ...(run.advances && { advances: run.advances.map((value) => (value * size) / run.stretch) }), ...(world && { world }) };
			// The reader's font can be wider than expected.
			const bounds = about(cornersOf(grown({ ...box, left: box.left - (box.right - box.left) * 0.15, right: box.right + (box.right - box.left) * 0.15 }, size1 * 0.25)), at), frame = cornersOf(box).map(([x, y]) => apply(at, x, y));
			if (!bounds) return;
			if (clipping) { out.push({ region: base, paint: { rgb: [0, 0, 0], alpha: 1 }, bounds }); return; }
			const faint = (paint: Paint | undefined): Paint | undefined => paint && { ...paint, alpha: paint.alpha * run.opacity };
			const fill = faint(this.#paint(own, 'fill', whole, context)), stroke = faint(this.#paint(own, 'stroke', whole, context)), width = length(own['stroke-width'] ?? '1', { font: size1, percent: Math.hypot(...view) / Math.SQRT2 }) ?? 1;
			// Texts in a row can follow each other only when all are drawn directly.
			const simple = fill && 'rgb' in fill && fill.alpha >= 0.998 && !stroke && upright && !run.advances && run.anchor === 'start', shared = runs[i + 1]?.row === run.row && !runs[i + 1]!.advances;
			const flow = simple && row === run.row ? 'next' : simple && shared ? 'first' : undefined;
			row = flow ? run.row : undefined;
			const leaves: Leaf[] = fill ? [{ region: { ...base, ...(flow && { flow }) }, paint: fill, bounds, frame }] : [];
			if (stroke && width > 0) {
				const join = own['stroke-linejoin'], cap = own['stroke-linecap'], pen: Pen = { width: width * size, cap: cap === 'round' || cap === 'square' ? cap : 'butt', join: join === 'round' || join === 'bevel' ? join : 'miter', miter: Math.max(1, Number(own['stroke-miterlimit'] ?? 4) || 4) };
				leaves.push({ region: { ...base, outlined: pen }, paint: stroke, bounds: grown(bounds, width * size), frame });
			}
			out.push(...(/^\s*stroke/.test(own['paint-order'] ?? '') ? leaves.reverse() : leaves));
		});
		return out;
	}
}
