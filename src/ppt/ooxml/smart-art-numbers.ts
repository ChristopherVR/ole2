/**
 * Some layouts number their nodes. The numbers are texts of the transitions after
 * the nodes of the first level, and PowerPoint counts them anew after every edit.
 * After a change to a layout without numbers they stay as texts where that shows them.
 *
 * @module ppt/ooxml/smart-art-numbers
 */

import { Budget, readPoints } from '../diagram/data.js';
import { readLayout, Unlaid } from '../diagram/definition.js';
import { expand, type PresNode } from '../diagram/expand.js';
import { layoutId } from '../diagram/proven.js';
import type { ShapeCopy } from './shape-copy.js';
import type { Diagram } from './smart-art.js';
import { readTextXml, writeTextXml } from './text-xml.js';
import { attribute, child, childrenNamed, element, placeChild, setAttribute, type XmlElement } from './xml.js';

const LAYOUTS = 'urn:microsoft.com/office/officeart/';
/** Digits that a number has at least, for the built-in layouts with numbers. */
const NUMBERED: Readonly<Record<string, number>> = {
	'2024/layout/NumberedLinearArrowProcess': 1,
	'2024/layout/AlternatingCircleProcess': 1,
	'2026/layout/NumberedDotsHorizontal': 1,
	'2026/layout/NumberedDotsVertical': 1,
	'2026/layout/TextCardSideLineNumbered': 1,
	'2026/layout/TextCardShortLineNumber': 2,
	'2024/layout/NumberedTitleCardList': 2,
	'2024/layout/NumberedTitleList': 1,
};

/** Digits of the numbers that a layout gives its nodes; undefined for one without numbers. */
function digits(copy: ShapeCopy, id: string): number | undefined {
	const layout = layoutId(id);
	const known = layout.startsWith(LAYOUTS) ? NUMBERED[layout.slice(LAYOUTS.length)] : undefined;
	if (known) return known;
	const part = copy.related({ type: 'diagramLayout' });
	if (part === undefined || !copy.parts.includes(part)) return undefined;
	// A definition shows its numbers in its sample.
	const sample = child(child(copy.open(part).root, 'dgm:sampData'), 'dgm:dataModel');
	const first = childrenNamed(child(sample, 'dgm:ptLst') ?? copy.root, 'dgm:pt').find((point) => attribute(point, 'type') === 'sibTrans' && child(point, 'dgm:t'));
	const text = first && readTextXml(child(first, 'dgm:t')!);
	return text && /^0*1$/.test(text) ? text.length : undefined;
}
const ORDER = ['dgm:prSet', 'dgm:spPr', 'dgm:t', 'dgm:extLst'];

/** Built-in layouts whose arrows show the texts of transitions, all but the one after the last node. */
const BETWEEN: ReadonlySet<string> = new Set(['process1', 'process2', 'process3', 'process5', 'hProcess10', 'vProcess5', 'bProcess3', 'equation1', 'equation2'].map((name) => `2005/8/layout/${name}`));
/** Those that show the texts of all transitions. */
const ALL: ReadonlySet<string> = new Set(['2005/8/layout/cycle2', '2005/8/layout/cycle7', '2008/layout/AlternatingHexagons', '2008/layout/NameandTitleOrganizationalChart', ...Object.keys(NUMBERED)]);
/** Which of the transitions after the nodes of the first level have their texts shown by a layout. */
function shown(copy: ShapeCopy, id: string, model: XmlElement): (transition: string, index: number, count: number) => boolean {
	const name = layoutId(id).slice(LAYOUTS.length);
	const part = copy.related({ type: 'diagramLayout' });
	if (ALL.has(name)) return () => true;
	if (BETWEEN.has(name)) return (_, index, count) => index < count - 1;
	if (part === undefined || !copy.parts.includes(part)) return () => false;
	const found = new Set<string>();
	try {
		const walk = (node: PresNode): void => {
			if (node.algorithm.type === 'tx') for (const point of node.content) if (point.type === 'sibTrans') found.add(point.id);
			node.children.forEach(walk);
		};
		walk(expand(readLayout(copy.open(part).root), readPoints(model), new Budget(STEPS), new Map()));
	} catch (error) {
		if (!(error instanceof Unlaid)) throw error;
	}
	return (transition) => found.has(transition);
}
/** Steps after which a layout of the caller counts as too large to look for texts of transitions. */
const STEPS = 200000;

/**
 * Count the nodes of the first level anew. A text that someone typed there stays.
 *
 * In a layout without numbers those that are there become plain texts: they stay where
 * the layout shows them, and come back when it does so later. `isNew` says that the
 * graphic has just been given its layout; numbers of the layout before stay then, too.
 */
export function numberNodes(copy: ShapeCopy, diagram: Diagram, isNew = false): void {
	const settings = child(diagram.root, 'dgm:prSet');
	const id = (settings && attribute(settings, 'loTypeId')) ?? '';
	const width = digits(copy, id);
	const root = attribute(diagram.root, 'modelId');
	const { root: model } = diagram.xml;
	const points = new Map(childrenNamed(child(model, 'dgm:ptLst') ?? model, 'dgm:pt').map((point) => [attribute(point, 'modelId'), point]));
	const links = childrenNamed(child(model, 'dgm:cxnLst') ?? model, 'dgm:cxn').filter((link) => (attribute(link, 'type') ?? 'parOf') === 'parOf');
	const first = links.filter((link) => attribute(link, 'srcId') === root).sort((a, b) => Number(attribute(a, 'srcOrd') ?? 0) - Number(attribute(b, 'srcOrd') ?? 0));
	for (const link of links) if (attribute(link, 'srcId') !== root) write(points.get(attribute(link, 'sibTransId')), undefined);
	const kept = first.map((link) => numberOf(points.get(attribute(link, 'sibTransId'))));
	const isShown = width === undefined && kept.some(Boolean) ? shown(copy, id, model) : undefined;
	for (const [index, link] of first.entries()) {
		const old = kept[index];
		const number = width === undefined ? (old && isShown?.(attribute(link, 'sibTransId') ?? '', index, first.length) ? old : undefined) : isNew && Number(old) === index + 1 ? old : String(index + 1).padStart(width, '0');
		write(points.get(attribute(link, 'sibTransId')), number);
	}
}
/** Number that a layout once gave the node before a transition. */
function numberOf(point: XmlElement | undefined): string | undefined {
	const settings = point && child(point, 'dgm:prSet');
	const number = settings && attribute(settings, 'phldrT');
	return number && /^\d{1,9}$/.test(number) ? number : undefined;
}
function write(point: XmlElement | undefined, number: string | undefined): void {
	if (!point) return;
	let [settings, body] = [child(point, 'dgm:prSet'), child(point, 'dgm:t')];
	const old = body ? readTextXml(body) : '';
	if (old === (number ?? '') || (old && old !== (settings && attribute(settings, 'phldrT')))) return;
	if (!settings) placeChild(point, (settings = element('dgm:prSet')), ORDER);
	if (number) setAttribute(settings, 'phldrT', number);
	if (!body) placeChild(point, (body = element('dgm:t', {}, [element('a:bodyPr'), element('a:lstStyle'), element('a:p', {}, [element('a:endParaRPr', { lang: 'en-US' })])])), ORDER);
	writeTextXml(body, number ?? '');
}
