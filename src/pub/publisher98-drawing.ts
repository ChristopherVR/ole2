/**
 * Forms that Publisher 98 did not have. Later versions save them for it as a
 * metafile with the original drawing in a comment ([MS-ODRAW] records behind
 * the mark `MSOFFICE9.0`), so they can be taken over as they were.
 *
 * @module pub/publisher98-drawing
 */

import { parseNode, type PptNode } from '../ppt/edit/record-node.js';
import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { ART } from './escher.js';
import { viewOf } from './fields.js';

const MARK = [...'msOAMSOFFICE9.0'].map((letter) => letter.charCodeAt(0));
const ANCHOR = 0xf00e;
/** The anchor counts in hundred thousandths of an inch. */
const UNITS_PER_POINT = 100000 / 72;
/** Middle of the area that a page lies in, 25 inches from its edges. */
const MIDDLE = 1800;
/** References to texts of the old publication. */
const FOREIGN = [128, 138];
/** Properties that show a picture: the picture itself, the fill and the line. The name of each follows it. */
const PICTURES = [260, 390, 453] as const;
const FLIPS = 0xc0;

export interface StoredDrawing {
	/** Number of the preset form; 0 for a freeform. */
	readonly type: number;
	/** Bits of the shape record that mirror it. */
	readonly flips: number;
	readonly properties: PptNode;
	/** Middle of the drawing, in points from the middle of the page it was saved on. */
	readonly middle?: { readonly x: number; readonly y: number };
	/** Points that the whole picture measures when it is not scaled. */
	readonly extent?: { readonly width: number; readonly height: number };
	/** Points, before rotation; undefined when the drawing does not say. */
	readonly size?: { readonly width: number; readonly height: number };
	/** Store of pictures by the properties that show them; each entry holds its picture itself. */
	readonly pictures: readonly { readonly property: number; readonly entry: PptNode }[];
}
function markAt(data: Uint8Array): number {
	for (let at = data.indexOf(MARK[0]!); at >= 0; at = data.indexOf(MARK[0]!, at + 1)) if (MARK.every((code, i) => data[at + i] === code)) return at;
	return -1;
}
export const holdsDrawing = (data: Uint8Array): boolean => markAt(data) >= 0;

const childOf = (node: PptNode | undefined, type: number): PptNode | undefined => node?.children?.find((child) => child.type === type);
/** The one shape of the drawing; undefined for anything that is not understood completely. */
export function storedDrawing(data: Uint8Array): StoredDrawing | undefined {
	const at = markAt(data);
	if (at < 4) return undefined;
	const view = viewOf(data);
	const end = Math.min(data.length, at + 4 + view.getUint32(at - 4));
	const budget = { records: 10_000 };
	try {
		let store: readonly PptNode[] = [];
		for (let record = at + MARK.length; record + 8 <= end; record += 8 + view.getUint32(record + 4, true)) {
			if (record + 8 + view.getUint32(record + 4, true) > end) return undefined;
			const node = parseNode(data, record, budget);
			if (node.type === ART.group) store = childOf(node, ART.store)?.children ?? [];
			if (node.type !== ART.drawing) continue;
			const shapes = childOf(node, ART.shapes)?.children?.slice(1) ?? [];
			const found = shapes.length === 1 && shapes[0]!.type === ART.shape ? readShape(shapes[0]!, store) : undefined;
			return found && { ...found, ...extentOf(data) };
		}
	} catch {
		// Damaged drawings stay the pictures they are.
	}
	return undefined;
}
const WINDOW = [5, 0, 0, 0, 0x0c, 2];
/** Units of the picture in a point. */
const PICTURE_UNITS = 8;
/** Size of the window that the metafile draws in, which Publisher writes in front of the drawing. */
function extentOf(data: Uint8Array): Pick<StoredDrawing, 'extent'> {
	for (let at = 18; at + 10 <= Math.min(data.length, 60); at += 2) {
		if (!WINDOW.every((byte, i) => data[at + i] === byte)) continue;
		const [height, width] = [6, 8].map((side) => viewOf(data).getInt16(at + side, true) / PICTURE_UNITS);
		return width! > 0 && height! > 0 ? { extent: { width: width!, height: height! } } : {};
	}
	return {};
}
function readShape(shape: PptNode, store: readonly PptNode[]): StoredDrawing | undefined {
	const info = childOf(shape, ART.info);
	const properties = childOf(shape, ART.properties);
	if (!info?.data || info.data.length < 8 || !properties?.data) return undefined;
	const pictures = PICTURES.flatMap((property) => {
		const entry = store[(getProp(shape, property) ?? 0) - 1];
		return entry ? [{ property, entry }] : [];
	});
	setProps(shape, new Map([...FOREIGN, ...PICTURES].map((id) => [id, undefined])));
	const anchor = childOf(shape, ANCHOR)?.data;
	let size: StoredDrawing['size'];
	let middle: StoredDrawing['middle'];
	if (anchor && anchor.length >= 16) {
		const view = viewOf(anchor);
		const [left, top, right, bottom] = [0, 4, 8, 12].map((side) => view.getInt32(side, true) / UNITS_PER_POINT);
		const [width, height] = [Math.abs(right! - left!), Math.abs(bottom! - top!)];
		middle = { x: (left! + right!) / 2 - MIDDLE, y: (top! + bottom!) / 2 - MIDDLE };
		// Shapes that lie on their side have the box of the upright shape around the same middle.
		const angle = Math.abs(((getProp(shape, PROP.rotation) ?? 0) | 0) / 65536) % 180;
		size = angle >= 45 && angle < 135 ? { width: height, height: width } : { width, height };
	}
	return { type: info.instance, flips: viewOf(info.data).getUint32(4, true) & FLIPS, properties: childOf(shape, ART.properties)!, ...(size ? { size } : {}), ...(middle ? { middle } : {}), pictures };
}
