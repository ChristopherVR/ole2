/**
 * Some layouts number their nodes. The numbers are texts of the transitions after
 * the nodes of the first level, and PowerPoint counts them anew after every edit.
 *
 * @module ppt/ooxml/smart-art-numbers
 */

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

/** Count the nodes of the first level anew, or take the numbers away. A text that someone typed there stays. */
export function numberNodes(copy: ShapeCopy, diagram: Diagram): void {
	const settings = child(diagram.root, 'dgm:prSet');
	const width = digits(copy, (settings && attribute(settings, 'loTypeId')) ?? '');
	const root = attribute(diagram.root, 'modelId');
	const { root: model } = diagram.xml;
	const points = new Map(childrenNamed(child(model, 'dgm:ptLst') ?? model, 'dgm:pt').map((point) => [attribute(point, 'modelId'), point]));
	const links = childrenNamed(child(model, 'dgm:cxnLst') ?? model, 'dgm:cxn').filter((link) => (attribute(link, 'type') ?? 'parOf') === 'parOf');
	const first = links.filter((link) => attribute(link, 'srcId') === root).sort((a, b) => Number(attribute(a, 'srcOrd') ?? 0) - Number(attribute(b, 'srcOrd') ?? 0));
	for (const link of links) if (attribute(link, 'srcId') !== root) write(points.get(attribute(link, 'sibTransId')), undefined);
	for (const [index, link] of first.entries()) write(points.get(attribute(link, 'sibTransId')), width === undefined ? undefined : String(index + 1).padStart(width, '0'));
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
