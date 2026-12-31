/**
 * The Escher stream: the drawing group and one drawing per page set, as
 * OfficeArt records ([MS-ODRAW]). Each drawing is preceded by its number.
 * Client records hold Publisher's own tagged fields.
 *
 * @module pub/escher
 */

import { encodeNode, parseNode, type PptNode } from '../ppt/edit/record-node.js';
import { encodeBlock, joinBytes, parseBlock, PubFormatError, u32, viewOf, type PubField } from './fields.js';

export type ArtNode = PptNode;
export interface PubDrawing {
	readonly number: number;
	readonly node: ArtNode;
}
export interface PubEscher {
	readonly group: ArtNode;
	readonly drawings: readonly PubDrawing[];
}
/** The drawing that holds the shapes of all pages. */
export const PAGE_DRAWING = 0;
/** The drawing that holds the backgrounds of pages and master pages. */
export const BACKGROUND_DRAWING = 1;

export const ART = {
	group: 0xf000,
	store: 0xf001,
	drawing: 0xf002,
	shapes: 0xf003,
	shape: 0xf004,
	groupInfo: 0xf006,
	storeEntry: 0xf007,
	drawingInfo: 0xf008,
	bounds: 0xf009,
	info: 0xf00a,
	properties: 0xf00b,
	textbox: 0xf00d,
	childAnchor: 0xf00f,
	anchor: 0xf010,
	data: 0xf011,
	recentColors: 0xf11e,
	tertiary: 0xf122,
} as const;

/** The client text record holds plain fields here, not records. */
function plain(node: ArtNode): ArtNode {
	if (node.type === ART.textbox && node.children) throw new PubFormatError('Unexpected Publisher text record');
	node.children?.forEach(plain);
	return node;
}

export function parseEscher(bytes: Uint8Array): PubEscher {
	const budget = { records: 500_000 };
	const group = parseNode(bytes, 0, budget);
	if (group.type !== ART.group || !group.children) throw new PubFormatError('Publisher drawing group is missing');
	const view = viewOf(bytes);
	const drawings: PubDrawing[] = [];
	let at = 8 + view.getUint32(4, true);
	while (at < bytes.length) {
		if (bytes.length - at < 12) throw new PubFormatError('Truncated Publisher drawing');
		const node = plain(parseNode(bytes, at + 4, budget));
		if (node.type !== ART.drawing || !node.children) throw new PubFormatError('Invalid Publisher drawing');
		drawings.push({ number: view.getUint32(at, true), node });
		at += 12 + view.getUint32(at + 8, true);
	}
	return { group, drawings };
}
export const encodeEscher = (escher: PubEscher): Uint8Array =>
	joinBytes([
		encodeNode(escher.group),
		...escher.drawings.flatMap((drawing) => [u32(drawing.number), encodeNode(drawing.node)]),
	]);

const UNSTAMPED = 0;
/** Fields of records by their data, which an edit replaces and never changes. */
const known = new WeakMap<Uint8Array, readonly PubField[]>();
/** Publisher's fields inside a client record. */
export function clientFields(node: ArtNode | undefined): readonly PubField[] {
	const data = node?.data;
	if (!data?.length) return [];
	const fields = known.get(data) ?? parseBlock(data, 0).fields;
	known.set(data, fields);
	return fields;
}
export const clientRecord = (type: number, fields: readonly PubField[]): ArtNode => ({
	version: 10,
	instance: UNSTAMPED,
	type,
	data: encodeBlock(fields),
});
/** Give new client records the version number the drawing's other records carry. */
export function stampClientRecords(escher: PubEscher): void {
	const fresh: ArtNode[] = [];
	let stamp = 1;
	const visit = (node: ArtNode): void => {
		if (node.type === ART.anchor || node.type === ART.data || node.type === ART.textbox) {
			if (node.instance === UNSTAMPED) fresh.push(node);
			else stamp = node.instance;
		}
		node.children?.forEach(visit);
	};
	escher.drawings.forEach((drawing) => visit(drawing.node));
	for (const node of fresh) node.instance = stamp;
}
