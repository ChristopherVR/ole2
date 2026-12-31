/**
 * SmartArt in the OOXML copy of a shape: the nodes of its data part and the
 * shapes of its drawing part (ECMA-376 part 1, 21.4, and [MS-ODRAWXML] 2.6).
 *
 * PowerPoint lays the graphic out again from the data part whenever it shows
 * it; the drawing part is for programs that cannot do that.
 *
 * @module ppt/ooxml/smart-art
 */

import { refuse } from '../edit/text-body.js';
import type { ShapeCopy } from './shape-copy.js';
import { readTextXml, writeTextXml } from './text-xml.js';
import { attribute, child, childrenNamed, element, elements, setAttribute, type XmlDocument, type XmlElement } from './xml.js';

export interface PptSmartArtNode {
	/** Identifier inside the graphic; it stays the same when texts change. */
	readonly id: string;
	/** Line breaks are vertical tabs. */
	readonly text: string;
	/** 1 for the nodes of the first level. */
	readonly level: number;
	/** Identifier of the node above; undefined on the first level. */
	readonly parentId?: string;
	/** Whether this is an assistant of an organisation chart. */
	readonly assistant: boolean;
	/** Whether the node still shows the text that asks for an entry. */
	readonly placeholder: boolean;
}
export interface PptSmartArtInfo {
	/** Identifiers of the layout, the style and the colours, such as 'urn:microsoft.com/office/officeart/2005/8/layout/cycle4'. */
	readonly layout: string;
	readonly style: string;
	readonly colors: string;
	/** Nodes in reading order, each before the ones below it. */
	readonly nodes: readonly PptSmartArtNode[];
}

/** Text is laid out no smaller than this, as PowerPoint does. */
const SMALLEST = 500;
/** Size of the text in a list of the nodes. */
const LISTED = 1800;
export const EMU_PER_UNIT = 1587.5;

export class Diagram {
	readonly name: string;
	readonly xml: XmlDocument;
	readonly #points = new Map<string, XmlElement>();
	/** Connections that place nodes under others, and those that show nodes in shapes. */
	readonly #children = new Map<string, { id: string; order: number }[]>();
	readonly shown = new Map<string, { shape: string; paragraph: number }[]>();
	/** Points that stand for shapes. */
	readonly shapes = new Set<string>();
	readonly root: XmlElement;

	constructor(copy: ShapeCopy) {
		if (copy.kind !== 'smartArt') refuse('Shape is not SmartArt');
		this.name = copy.related({ type: 'diagramData' }) ?? refuse('OOXML copy of the SmartArt has no data');
		this.xml = copy.open(this.name);
		const { root } = this.xml;
		for (const point of childrenNamed(child(root, 'dgm:ptLst') ?? root, 'dgm:pt')) {
			const id = attribute(point, 'modelId');
			if (!id) continue;
			this.#points.set(id, point);
			if (attribute(point, 'type') === 'pres') this.shapes.add(id);
		}
		for (const link of childrenNamed(child(root, 'dgm:cxnLst') ?? root, 'dgm:cxn')) {
			const [from, to] = [attribute(link, 'srcId') ?? '', attribute(link, 'destId') ?? ''];
			const kind = attribute(link, 'type') ?? 'parOf';
			const [source, target] = [Number(attribute(link, 'srcOrd') ?? 0), Number(attribute(link, 'destOrd') ?? 0)];
			if (kind === 'parOf') put(this.#children, from, { id: to, order: source });
			else if (kind === 'presOf') put(this.shown, from, { shape: to, paragraph: target });
		}
		this.root = [...this.#points.values()].find((point) => attribute(point, 'type') === 'doc') ?? refuse('OOXML copy of the SmartArt has no document point');
	}
	point(id: string): XmlElement | undefined {
		const point = this.#points.get(id);
		return point && ['node', 'asst', undefined].includes(attribute(point, 'type')) ? point : undefined;
	}
	nodes(): PptSmartArtNode[] {
		const result: PptSmartArtNode[] = [];
		const seen = new Set<string>();
		// Damaged files can lead in circles, so every point counts once.
		const waiting = [{ id: attribute(this.root, 'modelId')!, level: 0, parentId: undefined as string | undefined }];
		while (waiting.length) {
			const { id, level, parentId } = waiting.pop()!;
			if (seen.has(id)) continue;
			seen.add(id);
			const point = level ? this.point(id) : this.root;
			if (!point) continue;
			if (level) {
				const settings = child(point, 'dgm:prSet');
				const body = child(point, 'dgm:t');
				result.push(Object.freeze({ id, text: body ? readTextXml(body) : '', level, ...(parentId ? { parentId } : {}), assistant: attribute(point, 'type') === 'asst', placeholder: ['1', 'true'].includes((settings && attribute(settings, 'phldr')) ?? '') }));
			}
			const next = [...(this.#children.get(id) ?? [])].sort((a, b) => b.order - a.order);
			for (const item of next) waiting.push({ id: item.id, level: level + 1, parentId: level ? id : undefined });
		}
		return result;
	}
}
function put<T>(map: Map<string, T[]>, key: string, value: T): void {
	const list = map.get(key);
	if (list) list.push(value);
	else map.set(key, [value]);
}

export function readSmartArt(copy: ShapeCopy): PptSmartArtInfo {
	const diagram = new Diagram(copy);
	const settings = child(diagram.root, 'dgm:prSet');
	const name = (key: string): string => (settings && attribute(settings, key)) ?? '';
	return Object.freeze({ layout: name('loTypeId'), style: name('qsTypeId'), colors: name('csTypeId'), nodes: Object.freeze(diagram.nodes()) });
}
/** Name and content of the drawing part; undefined for a graphic that was never drawn. */
export function drawingPart(copy: ShapeCopy): { name: string; xml: XmlDocument } | undefined {
	const name = copy.related({ type: 'diagramDrawing' });
	return name !== undefined && copy.parts.includes(name) ? { name, xml: copy.open(name) } : undefined;
}
export const drawnShapes = (xml: XmlDocument): XmlElement[] => childrenNamed(child(xml.root, 'dsp:spTree') ?? xml.root, 'dsp:sp');

/** `fits` tells whether the text of a drawn shape has room at its present size. */
export function writeNodeText(copy: ShapeCopy, id: string, text: string, fits: (shape: XmlElement) => boolean): void {
	const diagram = new Diagram(copy);
	const point = diagram.point(id) ?? refuse('SmartArt has no such node');
	if (/\r/.test(text)) refuse('Text of a SmartArt node is one paragraph; a line break is a vertical tab');
	const body = child(point, 'dgm:t') ?? refuse('SmartArt node has no text body');
	writeTextXml(body, text);
	const settings = child(point, 'dgm:prSet');
	if (settings) for (const name of ['phldr', 'phldrT']) setAttribute(settings, name, undefined);
	copy.replace(diagram.name, diagram.xml);
	const drawn = drawingPart(copy);
	if (!drawn) return;
	if (isMadeHere(drawn.xml, diagram)) return listNodes(copy, fits);
	for (const { shape: shapeId, paragraph } of diagram.shown.get(id) ?? []) {
		const shape = drawnShapes(drawn.xml).find((item) => attribute(item, 'modelId') === shapeId);
		const target = child(shape, 'dsp:txBody');
		const old = target && childrenNamed(target, 'a:p')[paragraph];
		if (!shape || !target || !old) continue;
		const single: XmlElement = { ...target, children: [old] };
		writeTextXml(single, text);
		target.children[target.children.indexOf(old)] = elements(single)[0]!;
		shrink(target, () => fits(shape));
	}
	copy.replace(drawn.name, drawn.xml);
}
/** Whether the drawing was made here, as a list or laid out, so that no point of the data stands for its shapes. */
export const isMadeHere = (xml: XmlDocument, diagram: Diagram): boolean => !drawnShapes(xml).some((shape) => diagram.shapes.has(attribute(shape, 'modelId') ?? ''));
export function setDrawnShapes(xml: XmlDocument, shapes: readonly XmlElement[]): void {
	const tree = child(xml.root, 'dsp:spTree') ?? refuse('Drawing of the SmartArt has no shapes');
	tree.children = [...tree.children.filter((item) => typeof item !== 'string' && ['dsp:nvGrpSpPr', 'dsp:grpSpPr'].includes(item.name)), ...shapes];
}
/**
 * Replace the drawing by a list of the nodes, one paragraph each. Only PowerPoint can
 * lay a graphic out; other programs then still show every text of it.
 */
export function listNodes(copy: ShapeCopy, fits: (shape: XmlElement) => boolean): void {
	const drawn = drawingPart(copy);
	const place = copy.place;
	if (!drawn || !place) return;
	const diagram = new Diagram(copy);
	const frame = (): XmlElement[] => [element('a:off', { x: 0, y: 0 }), element('a:ext', { cx: Math.round(place.width * EMU_PER_UNIT), cy: Math.round(place.height * EMU_PER_UNIT) })];
	const paragraphs = diagram.nodes().map(({ text, level }) => {
		const paragraph = element('a:p', {}, [element('a:pPr', { marL: (level - 1) * 228600, indent: 0, algn: 'l' }), element('a:endParaRPr', { lang: 'en-US', sz: LISTED })]);
		const body = element('dsp:txBody', {}, [paragraph]);
		writeTextXml(body, text);
		return elements(body)[0]!;
	});
	const body = element('dsp:txBody', {}, [
		element('a:bodyPr', { vert: 'horz', wrap: 'square', lIns: 45720, tIns: 45720, rIns: 45720, bIns: 45720, anchor: 't' }, [element('a:noAutofit')]),
		element('a:lstStyle'),
		...(paragraphs.length ? paragraphs : [element('a:p')]),
	]);
	const reference = (name: string, idx: number | string): XmlElement => element(name, { idx }, [element('a:schemeClr', { val: 'tx1' })]);
	const shape = element('dsp:sp', { modelId: attribute(diagram.root, 'modelId') }, [
		element('dsp:nvSpPr', {}, [element('dsp:cNvPr', { id: 0, name: '' }), element('dsp:cNvSpPr')]),
		element('dsp:spPr', {}, [element('a:xfrm', {}, frame()), element('a:prstGeom', { prst: 'rect' }, [element('a:avLst')]), element('a:noFill'), element('a:ln', {}, [element('a:noFill')])]),
		element('dsp:style', {}, [reference('a:lnRef', 0), reference('a:fillRef', 0), reference('a:effectRef', 0), reference('a:fontRef', 'minor')]),
		body,
		element('dsp:txXfrm', {}, frame()),
	]);
	setDrawnShapes(drawn.xml, [shape]);
	shrink(body, () => fits(shape));
	copy.replace(drawn.name, drawn.xml);
}
/** Make the text of a shape smaller until it has room. */
function shrink(body: XmlElement, fits: () => boolean): void {
	const formats = childrenNamed(body, 'a:p').flatMap((paragraph) => elements(paragraph).flatMap((item) => (item.name === 'a:endParaRPr' ? [item] : elements(item).filter((part) => part.name === 'a:rPr'))));
	const sizes = formats.map((item) => Number(attribute(item, 'sz') ?? 1800));
	for (let share = 1; !fits() && share > 0.05; ) {
		share *= 0.95;
		if (sizes.every((size) => size * share < SMALLEST)) break;
		// PowerPoint uses whole points here.
		formats.forEach((item, i) => setAttribute(item, 'sz', Math.max(SMALLEST, Math.floor((sizes[i]! * share) / 100) * 100)));
	}
}
/** Stretch the drawing with the frame, so that both parts keep the same size. */
export function scaleDrawing(copy: ShapeCopy, sx: number, sy: number): void {
	const drawn = drawingPart(copy);
	if (!drawn || (sx === 1 && sy === 1)) return;
	const scale = (node: XmlElement | undefined, names: readonly [string, string]): void => {
		if (!node) return;
		for (const [i, name] of names.entries()) setAttribute(node, name, Math.round(Number(attribute(node, name) ?? 0) * (i ? sy : sx)));
	};
	for (const shape of drawnShapes(drawn.xml))
		for (const frame of [child(child(shape, 'dsp:spPr'), 'a:xfrm'), child(shape, 'dsp:txXfrm')]) {
			scale(child(frame, 'a:off'), ['x', 'y']);
			scale(child(frame, 'a:ext'), ['cx', 'cy']);
		}
	copy.replace(drawn.name, drawn.xml);
}
