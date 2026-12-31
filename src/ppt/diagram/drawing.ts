/**
 * Writes laid out shapes as the drawing part that other programs show
 * ([MS-ODRAWXML] 2.6).
 *
 * @module ppt/diagram/drawing
 */

import { attribute, child, childrenNamed, cloneElement, element, elements, setAttribute, textOf, type XmlElement } from '../ooxml/xml.js';
import type { Theme } from '../render/theme.js';
import { Arranger, textPlace, turnsText, type Placed } from './arrange.js';
import { Budget, readPoints, type Point } from './data.js';
import { readVariables, Unlaid, type LayoutDefinition } from './definition.js';
import { drawnShapes, type DrawnShape } from './drawn.js';
import { expand, type PresNode } from './expand.js';
import { Looks, type Look } from './look.js';
import { Box, valueOf } from './solve.js';
import { bulletIndent, type Paragraph } from './text-box.js';

export interface Graphic {
	/** Roots of the data, quick style and colours parts. */
	readonly data: XmlElement;
	readonly style: XmlElement;
	readonly colors: XmlElement;
	readonly layout: LayoutDefinition;
	readonly theme: Theme;
	/** Size in EMU. */
	readonly width: number;
	readonly height: number;
}
const EMU = 36000;
const POINT = 12700;
/** Steps after which a graphic counts as too large. PowerPoint's own layouts need a hundredth of it for fifty nodes. */
const STEPS = 3e6;
const MAX_NODES = 400;
/** Whole number for the drawing part. Damaged definitions lead to sizes and places that no file can hold. */
function whole(value: number): number {
	const rounded = Math.round(value);
	if (!(Math.abs(rounded) <= 0x7fffffff)) throw new Unlaid('Layout leads to sizes or places that cannot be drawn');
	return rounded;
}
const emu = (millimetres: number): number => whole(millimetres * EMU);
/** One of the words that a file can hold there. */
function known(value: string, ...words: readonly string[]): string {
	if (!words.includes(value)) throw new Unlaid(`Layout uses the unknown place ${value} of a text`);
	return value;
}
/** Width or height of a shape. */
function length(millimetres: number): number {
	if (emu(millimetres) < 0) throw new Unlaid('Layout leads to sizes or places that cannot be drawn');
	return emu(millimetres);
}
/** Properties of text runs that change the size of the lines. */
const has = (node: XmlElement | undefined, name: string): boolean => ['1', 'true'].includes((node && attribute(node, name)) ?? '');

/** Shapes of the graphic, or `Unlaid` with the reason why it cannot be laid out here. */
export function drawGraphic({ data, layout, style, colors, theme, width, height }: Graphic): XmlElement[] {
	const face = theme.fonts.minor ?? 'Arial';
	const budget = new Budget(STEPS);
	const start = readPoints(data);
	const points = pointsOf(start);
	if (points.length > MAX_NODES * 3) throw new Unlaid('SmartArt has too many nodes to be laid out here');
	const tree = expand(layout, start, budget, customs(data));
	const root = new Box(tree, undefined, []);
	new Arranger(root, width / EMU, height / EMU, { face, budget, paragraphs }).run();
	// PowerPoint makes a circle smaller that is larger than the graphic, but how that goes on to other shapes is not known.
	if (root.type === 'composite' && root.children.some((item) => item.square && (item.h > root.h * 1.01 || item.w > root.w * 1.01))) throw new Unlaid('Shapes would stand out of the frame of the SmartArt');
	const looks = new Looks(style, colors, theme);
	const places = labels(tree);
	const lookOf = (node: PresNode): Look => {
		const place = places.get(node);
		return looks.of(node.label, node.standard, place?.index ?? 0, place?.group.count ?? 1);
	};
	return drawnShapes(root).map((shape, i) => {
		const look = lookOf(shape.box.node);
		// A shape can show the text of another node, which keeps the colour that it has there.
		const owner = shape.text?.box.node;
		return draw(shape, look, owner && owner !== shape.box.node && owner.label ? lookOf(owner).ink : look.ink, i);
	});
}
function pointsOf(start: Point): Point[] {
	const list = [start];
	for (let i = 0; i < list.length; i++) list.push(...list[i]!.below);
	return list;
}
/** Layout variables that the user set, by the node and the shape they belong to. */
function customs(data: XmlElement): Map<string, ReadonlyMap<string, string>> {
	const found = new Map<string, ReadonlyMap<string, string>>();
	for (const point of childrenNamed(child(data, 'dgm:ptLst') ?? data, 'dgm:pt')) {
		if (attribute(point, 'type') !== 'pres') continue;
		const settings = child(point, 'dgm:prSet');
		if (!settings) continue;
		if (/\scust[A-Z]\w*=/.test(settings.head) || elements(child(point, 'dgm:spPr') ?? settings).some((item) => item.name.startsWith('a:'))) throw new Unlaid('Shapes of the SmartArt were moved, sized or formatted by hand');
		const variables = child(settings, 'dgm:presLayoutVars');
		const key = `${attribute(settings, 'presAssocID') ?? ''} ${attribute(settings, 'presName') ?? ''}`;
		if (variables && !found.has(key)) found.set(key, readVariables(variables));
	}
	return found;
}
/** Position of every shape among those that are seen with the same label. One that is not seen has the number of the one before it. */
function labels(tree: PresNode): Map<PresNode, { readonly index: number; readonly group: { count: number } }> {
	const groups = new Map<string, { count: number }>();
	const places = new Map<PresNode, { readonly index: number; readonly group: { count: number } }>();
	const walk = (node: PresNode): void => {
		if (node.label) {
			let group = groups.get(node.label);
			if (!group) groups.set(node.label, (group = { count: 0 }));
			places.set(node, { index: node.shape.hidden ? Math.max(0, group.count - 1) : group.count++, group });
		}
		node.children.forEach(walk);
	};
	walk(tree);
	return places;
}

const paragraphsOf = ({ element: point }: Point): XmlElement[] => childrenNamed(child(point, 'dgm:t') ?? element('dgm:t'), 'a:p');
const isRun = (item: XmlElement): boolean => item.name === 'a:r' || item.name === 'a:fld';
const levelOf = (point: Point, node: PresNode): number => {
	const bullets = Number(node.algorithm.params.get('stBulletLvl') ?? 2);
	return Math.max(0, Math.min(9, point.depth - node.content[0]!.depth + (bullets === 1 ? 1 : 0)));
};
const ownSize = (point: Point): boolean => has(child(point.element, 'dgm:prSet'), 'custT');
/** Texts that a node shows, as far as they matter for the room they take. */
export function paragraphs(node: PresNode): Paragraph[] {
	return node.content.flatMap((point) => paragraphsOf(point).map((paragraph): Paragraph => {
		const runs = elements(paragraph).filter((item) => isRun(item) || item.name === 'a:br');
		const formats = runs.map((run) => child(run, 'a:rPr'));
		if (formats.some((item) => child(item, 'a:latin'))) throw new Unlaid('Texts of the SmartArt have fonts of their own');
		const sizes = ownSize(point) ? formats.map((item) => Number((item && attribute(item, 'sz')) ?? 0) / 100).filter((size) => size > 0) : [];
		return {
			text: runs.map((run) => (run.name === 'a:br' ? '\v' : childrenNamed(run, 'a:t').map(textOf).join(''))).join(''),
			level: levelOf(point, node),
			size: sizes.length ? Math.max(...sizes) : undefined,
			bold: formats.some((item) => has(item, 'b')),
		};
	}));
}

const frameOf = (name: string, x: number, y: number, w: number, h: number, rotation: number, flips: Readonly<Record<string, number>> = {}): XmlElement => {
	const turn = whole(rotation * 60000);
	return element(name, { ...(turn ? { rot: turn } : {}), ...flips }, [element('a:off', { x: emu(x), y: emu(y) }), element('a:ext', { cx: length(w), cy: length(h) })]);
};
function draw(shape: DrawnShape, look: Look, ink: XmlElement, index: number): XmlElement {
	const { box, text } = shape;
	const { shape: spec } = box.node;
	const hidden = spec.hidden;
	const bare = hidden ? [element('a:noFill'), element('a:ln', {}, [element('a:noFill')]), look.effects, ...look.depth] : [look.fill, arrowheads(box, look.line), look.effects, ...look.depth];
	const own = userFormat(box.node, text);
	const properties = element('dsp:spPr', {}, [frameOf('a:xfrm', shape.x, shape.y, shape.w, shape.h, shape.rotation), geometry(shape), ...(hidden ? bare : merged(bare, own))]);
	return element('dsp:sp', { modelId: `{${index.toString(16).toUpperCase().padStart(8, '0')}-0000-4000-8000-000000000000}` }, [
		element('dsp:nvSpPr', {}, [element('dsp:cNvPr', { id: 0, name: '' }), element('dsp:cNvSpPr')]),
		properties,
		{ ...look.style, children: [...look.style.children, ink] },
		...(text ? writeText(shape, text, look) : []),
	]);
}
const FILLS = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'];
/** What the user gave the node itself. */
function userFormat(node: PresNode, text: Placed | undefined): readonly XmlElement[] {
	const point = node.content[0];
	const own = point?.element && child(point.element, 'dgm:spPr');
	const list = own ? elements(own) : [];
	if (!list.length || !text) return [];
	if (list.some((item) => !['a:ln', 'a:effectLst', ...FILLS].includes(item.name) || item.name === 'a:blipFill')) throw new Unlaid('Nodes of the SmartArt have shapes or pictures of their own');
	return list;
}
function merged(standard: readonly XmlElement[], own: readonly XmlElement[]): XmlElement[] {
	const [fill, line, effects] = [own.find(({ name }) => FILLS.includes(name)), own.find(({ name }) => name === 'a:ln'), own.find(({ name }) => name === 'a:effectLst')];
	return standard.map((item) => {
		if (FILLS.includes(item.name)) return fill ? cloneElement(fill) : item;
		if (item.name === 'a:effectLst') return effects ? cloneElement(effects) : item;
		if (item.name !== 'a:ln' || !line) return item;
		const result = cloneElement(item);
		for (const name of ['w', 'cap', 'cmpd', 'algn']) if (attribute(line, name) !== undefined) setAttribute(result, name, attribute(line, name));
		for (const part of elements(line)) {
			const same = (other: XmlElement): boolean => other.name === part.name || (FILLS.includes(other.name) && FILLS.includes(part.name));
			const at = result.children.findIndex((other) => typeof other !== 'string' && same(other));
			if (at < 0) result.children.push(cloneElement(part));
			else result.children[at] = cloneElement(part);
		}
		return result;
	});
}
const heads = (box: Box): readonly [boolean, boolean] => [box.param('begSty', 'noArr') === 'arr', box.param('endSty', 'arr') === 'arr'];
function arrowheads(box: Box, line: XmlElement): XmlElement {
	if (box.type !== 'conn' || box.param('dim', '2D') !== '1D') return line;
	const [first, last] = heads(box);
	const head = (name: string): XmlElement => element(name, { type: 'arrow' });
	return { ...line, children: [...line.children, ...(first ? [head('a:headEnd')] : []), ...(last ? [head('a:tailEnd')] : [])] };
}
/** Adjustments that are angles: degrees in a layout definition. */
const ANGLES: Readonly<Record<string, readonly number[]>> = { blockArc: [1, 2], pie: [1, 2], arc: [1, 2], chord: [1, 2], circularArrow: [2, 3, 4], leftCircularArrow: [2, 3, 4], leftRightCircularArrow: [2, 3, 4] };
/** Shapes whose first adjustment has no number. */
const SINGLE: ReadonlySet<string> = new Set(['roundRect', 'round1Rect', 'snip1Rect', 'homePlate', 'chevron', 'parallelogram', 'triangle', 'trapezoid', 'donut', 'teardrop', 'plus', 'hexagon', 'octagon', 'cube', 'can', 'bevel', 'foldedCorner', 'plaque', 'smileyFace', 'sun', 'moon', 'noSmoking', 'bracketPair', 'bracePair', 'leftBracket', 'rightBracket', 'diagStripe']);
function geometry({ box, h }: DrawnShape): XmlElement {
	const { shape } = box.node;
	const preset = (name: string, values: readonly (readonly [string, number])[] = []): XmlElement =>
		element('a:prstGeom', { prst: name }, [element('a:avLst', {}, values.map(([key, value]) => element('a:gd', { name: key, fmla: `val ${whole(value)}` })))]);
	const link = box.link;
	if (link?.points) {
		const point = ([x, y]: readonly [number, number]): XmlElement => element('a:pt', { x: emu(x), y: emu(y) });
		const [first, ...rest] = link.points;
		return element('a:custGeom', {}, [
			element('a:avLst'), element('a:gdLst'), element('a:ahLst'), element('a:cxnLst'), element('a:rect', { l: 0, t: 0, r: 0, b: 0 }),
			element('a:pathLst', {}, [element('a:path', {}, [element('a:moveTo', {}, [point(first!)]), ...rest.map((next) => element('a:lnTo', {}, [point(next)]))])]),
		]);
	}
	if (shape.type === 'conn') {
		const [first, last] = heads(box);
		if (!first && !last) return preset('rect');
		const stem = valueOf(box, 'stemThick');
		const values = [['adj1', stem === undefined || !h ? 60000 : (stem / h) * 100000], ['adj2', 50000]] as const;
		return preset(first && last ? 'leftRightArrow' : first ? 'leftArrow' : 'rightArrow', values);
	}
	const values = [...shape.adjustments].sort((a, b) => a[0] - b[0]).map(([index, value]) => {
		const name = index === 1 && SINGLE.has(shape.type) ? 'adj' : `adj${whole(index)}`;
		return [name, ANGLES[shape.type]?.includes(index) ? (((value % 360) + 360) % 360) * 60000 : value * 100000] as const;
	});
	if (shape.type !== 'none' && !/^[a-z][a-zA-Z0-9]*$/.test(shape.type)) throw new Unlaid(`Layout uses the unknown shape ${shape.type}`);
	return preset(shape.type === 'none' ? 'rect' : shape.type, values);
}

function writeText(shape: DrawnShape, text: Placed, look: Look): XmlElement[] {
	const { box } = text;
	const { params } = box.node.algorithm;
	const param = (name: string, standard: string): string => params.get(name) ?? standard;
	const inset = (name: string): number => whole(valueOf(box, name)! * POINT);
	const below = box.paragraphs.some(({ level }) => level > 0);
	const anchor = param(below ? 'txAnchorVertCh' : 'txAnchorVert', below ? 't' : 'mid');
	const centred = param(below ? 'txAnchorHorzCh' : 'txAnchorHorz', 'none') === 'ctr';
	const body = element('dsp:txBody', {}, [
		element('a:bodyPr', { spcFirstLastPara: 0, vert: 'horz', wrap: 'square', lIns: inset('lMarg'), tIns: inset('tMarg'), rIns: inset('rMarg'), bIns: inset('bMarg'), numCol: 1, spcCol: 1270, anchor: anchor === 'mid' ? 'ctr' : known(anchor, 't', 'b'), anchorCtr: centred ? 1 : 0 }, [element('a:noAutofit'), ...look.text]),
		element('a:lstStyle'),
		...writeParagraphs(box, param, below),
	]);
	// The text stands upright, or turns with its shape.
	const upright = !turnsText(box) && box.turn;
	const frame = textPlace(box, text.seen.w, text.seen.h);
	const from = upright ? text.seen : text;
	const [x, y] = [from.x + frame.x, from.y + frame.y];
	return [body, frameOf('dsp:txXfrm', x, y, frame.w, frame.h, ((upright ? 0 : text.rotation) - shape.rotation + 360) % 360)];
}
function writeParagraphs(box: Box, param: (name: string, standard: string) => string, below: boolean): XmlElement[] {
	const sizes = ['primFontSz', 'secFontSz'].map((type) => whole(Math.floor(valueOf(box, type)! + 1e-6))) as [number, number];
	const share = (name: string, standard: number): XmlElement => element('a:spcPct', { val: whole(Number(param(name, String(standard))) * 1000) });
	const align = known(below ? param('shpTxLTRAlignCh', 'l') : param('parTxLTRAlign', 'ctr'), 'l', 'ctr', 'r');
	return box.node.content.flatMap((point) => paragraphsOf(point).map((source) => {
		const level = levelOf(point, box.node);
		const size = sizes[level ? 1 : 0];
		const keep = ownSize(point);
		const indent = Math.round(bulletIndent(size) * POINT);
		const format = element('a:pPr', { marL: level * indent, lvl: level, indent: level ? -indent : 0, algn: align, defTabSz: Math.round(size * 3.5 * POINT) }, [
			element('a:lnSpc', {}, [share(level ? 'lnSpCh' : 'lnSpPar', 90)]),
			element('a:spcBef', {}, [element('a:spcPct', { val: 0 })]),
			element('a:spcAft', {}, [share(level ? 'lnSpAfChP' : 'lnSpAfParP', level ? 15 : 35)]),
			level ? element('a:buChar', { char: '•' }) : element('a:buNone'),
		]);
		const sized = (item: XmlElement): XmlElement => {
			const copy = cloneElement(item);
			for (const name of ['a:rPr', 'a:endParaRPr']) for (const properties of [copy, ...elements(copy)].filter((next) => next.name === name)) if (!keep || attribute(properties, 'sz') === undefined) {
				setAttribute(properties, 'sz', size * 100);
				setAttribute(properties, 'kern', 1200);
			}
			if (item.name !== 'a:endParaRPr' && !child(copy, 'a:rPr')) copy.children.unshift(element('a:rPr', { lang: 'en-US', sz: size * 100, kern: 1200 }));
			return copy;
		};
		const items = elements(source).filter((item) => item.name !== 'a:pPr');
		return element('a:p', {}, [format, ...(items.length ? items : [element('a:endParaRPr', { lang: 'en-US' })]).map(sized)]);
	}));
}
