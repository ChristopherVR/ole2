/**
 * The picture store: OfficeArtFBSE entries of the document and the BLIP
 * records of the Pictures stream ([MS-ODRAW] 2.2.20-2.2.32).
 *
 * @module ppt/edit/pictures
 */

import { decodeBlip } from '../../doc-blip.js';
import { readArtRecord } from '../../doc-officeart.js';
import type { DocBlip } from '../../doc-objects-types.js';
import { convertPictureForOffice } from '../../utils/picture-convert.js';
import { OA, RT } from '../record-types.js';
import { buildBlip, buildFbse, pictureUid } from '../writer/blip-writer.js';
import type { WPictureData } from '../writer/write-model.js';
import { allShapes } from './drawing-ids.js';
import { childOf, container, parseNode, patched, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { getProp, PROP } from './shape-props.js';
import { refuse } from './text-body.js';

const FBSE_SIZE = 36;
const MAX_PICTURE = 64 * 1024 * 1024;

export type PptPictureFormat = DocBlip['format'];

function storeOf(document: PptNode): PptNode | undefined {
	const group = childOf(document, RT.DrawingGroup);
	const dgg = group && childOf(group, OA.DggContainer);
	return dgg && childOf(dgg, OA.BStoreContainer);
}
/** Picture store entries; a shape's picture index is one-based. */
export const pictureEntries = (document: PptNode): readonly PptNode[] => storeOf(document)?.children ?? [];

const isEntry = (node: PptNode | undefined): node is PptNode =>
	node?.type === OA.FBSE && (node.data?.length ?? 0) >= FBSE_SIZE;

export function readPicture(
	document: PptNode,
	pictures: Uint8Array | undefined,
	index: number,
): DocBlip | undefined {
	const entry = pictureEntries(document)[index - 1];
	if (!isEntry(entry) || !pictures) return undefined;
	const view = viewOf(entry.data!);
	const offset = view.getUint32(28, true);
	if (!view.getUint32(20, true) || offset >= pictures.length) return undefined;
	const record = readArtRecord(pictures, offset, pictures.length);
	const budget = { maxBlipBytes: MAX_PICTURE, maxTotalBlipBytes: MAX_PICTURE, used: 0 };
	return record && decodeBlip(pictures, record, index, budget, true);
}
/** Natural size in points of a stored metafile, as its header states it. */
export function metafileSize(document: PptNode, pictures: Uint8Array | undefined, index: number): { width: number; height: number } | undefined {
	const entry = pictureEntries(document)[index - 1];
	if (!isEntry(entry) || !pictures) return undefined;
	const offset = viewOf(entry.data!).getUint32(28, true);
	if (!viewOf(entry.data!).getUint32(20, true) || offset + 74 > pictures.length) return undefined;
	const view = viewOf(pictures);
	const type = view.getUint16(offset + 2, true);
	if (type < 0xf01a || type > 0xf01c) return undefined;
	const at = offset + ((view.getUint16(offset, true) >> 4) & 1 ? 40 : 24);
	const [width, height] = [view.getInt32(at + 20, true) / 12700, view.getInt32(at + 24, true) / 12700];
	return width > 1 && height > 1 && width < 10000 && height < 10000 ? { width, height } : undefined;
}
/** The stored picture as a file that `encodePicture` takes: a WMF with the placeable header that states its size. */
export function pictureFile(document: PptNode, pictures: Uint8Array | undefined, index: number): Uint8Array | undefined {
	const stored = readPicture(document, pictures, index);
	if (stored?.format !== 'wmf') return stored && new Uint8Array(stored.data);
	const offset = viewOf(pictureEntries(document)[index - 1]!.data!).getUint32(28, true);
	const view = viewOf(pictures!);
	const at = offset + ((view.getUint16(offset, true) >> 4) & 1 ? 40 : 24);
	const [left, top, right, bottom] = [4, 8, 12, 16].map((side) => view.getInt32(at + side, true)) as [number, number, number, number];
	const width = view.getInt32(at + 20, true);
	const clamp = (value: number, least: number, most: number): number => Math.max(least, Math.min(most, Math.round(value)));
	const file = new Uint8Array(22 + stored.data.length);
	const header = viewOf(file);
	header.setUint32(0, 0x9ac6cdd7, true);
	[left, top, right, bottom].forEach((side, i) => header.setInt16(6 + i * 2, clamp(side, -0x8000, 0x7fff), true));
	header.setUint16(14, clamp(width > 0 ? (Math.abs(right - left) * 914400) / width : 0, 1, 0xffff), true);
	for (let i = 0; i < 20; i += 2) header.setUint16(20, header.getUint16(20, true) ^ header.getUint16(i, true), true);
	file.set(stored.data, 22);
	return file;
}
export const pictureReferences = (document: PptNode, index: number): number => {
	const entry = pictureEntries(document)[index - 1];
	return isEntry(entry) ? viewOf(entry.data!).getUint32(24, true) : 0;
};

/** The file as the store can hold it: a GIF or TIFF file as PNG, an SVG file as EMF. */
const officePicture = (file: Uint8Array): Uint8Array => convertPictureForOffice(file, { explain: true })?.bytes ?? file;

/** Recognise an image file and describe it the way the store needs it. */
export function encodePicture(file: Uint8Array): WPictureData {
	if (!(file instanceof Uint8Array) || !file.length || file.length > MAX_PICTURE)
		refuse('Picture must be a nonempty byte array of at most 64 MB');
	const bytes = new Uint8Array(file);
	const view = viewOf(bytes);
	const starts = (...values: number[]): boolean => values.every((value, i) => bytes[i] === value);
	if (starts(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a)) return { extension: 'png', bytes };
	if (starts(0xff, 0xd8, 0xff)) return { extension: 'jpg', bytes };
	if (starts(0x42, 0x4d) && bytes.length > 54) return { extension: 'dib', bytes: bytes.subarray(14) };
	if (bytes.length >= 88 && view.getUint32(0, true) === 1 && view.getUint32(40, true) === 0x464d4520) {
		const at = (offset: number): number => view.getInt32(offset, true);
		return {
			extension: 'emf',
			bytes,
			metafile: {
				bounds: [at(8), at(12), at(16), at(20)],
				// The frame is stated in hundredths of a millimetre.
				widthEmu: Math.abs(at(32) - at(24)) * 360,
				heightEmu: Math.abs(at(36) - at(28)) * 360,
			},
		};
	}
	if (bytes.length > 40 && view.getUint32(0, true) === 0x9ac6cdd7 && view.getUint16(14, true)) {
		const at = (offset: number): number => view.getInt16(offset, true);
		const scale = 914400 / view.getUint16(14, true);
		return {
			extension: 'wmf',
			bytes: bytes.subarray(22),
			metafile: {
				bounds: [at(6), at(8), at(10), at(12)],
				widthEmu: Math.round(Math.abs(at(10) - at(6)) * scale),
				heightEmu: Math.round(Math.abs(at(12) - at(8)) * scale),
			},
		};
	}
	refuse('Picture must be a PNG, JPEG, BMP, EMF or placeable WMF file');
}

/**
 * End of the last picture. PowerPoint fills a short stream with zeros; a
 * picture behind them would be out of reach of a reader that walks the
 * stream, as the one for protected files does.
 */
function picturesEnd(session: EditSession): number {
	const stream = session.pictures;
	let end = 0;
	for (const entry of pictureEntries(session.document)) {
		const view = isEntry(entry) ? viewOf(entry.data!) : undefined;
		if (view?.getUint32(20, true)) end = Math.max(end, view.getUint32(28, true) + view.getUint32(20, true));
	}
	return end <= stream.length && stream.subarray(end).every((byte) => byte === 0) ? end : stream.length;
}
/** Append a BLIP to the Pictures stream and return its store entry. */
function appendBlip(session: EditSession, picture: WPictureData, references: number): PptNode {
	const uid = pictureUid(picture);
	const blip = buildBlip(picture, uid);
	const old = session.pictures;
	const at = picturesEnd(session);
	const next = new Uint8Array(Math.max(old.length, at + blip.length));
	next.set(old);
	next.set(blip, at);
	session.pictures = next;
	const entry = parseNode(buildFbse(picture, uid, at, blip.length), 0);
	patched(entry, (view) => view.setUint32(24, references, true));
	return entry;
}
function openStore(session: EditSession): PptNode {
	const document = session.editDocument();
	let store = storeOf(document);
	if (!store) {
		const group = childOf(document, RT.DrawingGroup);
		const dgg = group && childOf(group, OA.DggContainer);
		if (!dgg) refuse('Presentation has no drawing group');
		store = container(OA.BStoreContainer, []);
		dgg.children!.splice(dgg.children!.findIndex((node) => node.type === OA.Dgg) + 1, 0, store);
	}
	return store;
}
/** Header of an entry, in front of the name and the picture that it may hold itself ([MS-ODRAW] 2.2.32). */
const ENTRY = 36;
/** Take over an entry of another store that holds its picture itself; undefined when it holds none. */
export function copyStoredPicture(session: EditSession, entry: PptNode): number | undefined {
	const data = entry.data;
	const start = data && data.length > ENTRY ? ENTRY + data[33]! : 0;
	if (!start || start + 8 > data!.length) return undefined;
	const size = 8 + viewOf(data!).getUint32(start + 4, true);
	if (start + size > data!.length) return undefined;
	const store = openStore(session);
	const known = store.children!.findIndex((other) => isEntry(other) && other.data!.subarray(2, 20).every((byte, i) => byte === data![2 + i]));
	if (known >= 0) {
		patched(store.children![known]!, (view) => view.setUint32(24, view.getUint32(24, true) + 1, true));
		return known + 1;
	}
	const at = picturesEnd(session);
	const next = new Uint8Array(Math.max(session.pictures.length, at + size));
	next.set(session.pictures);
	next.set(data!.subarray(start, start + size), at);
	session.pictures = next;
	const copy: PptNode = { ...entry, data: data!.slice(0, ENTRY) };
	const view = viewOf(copy.data!);
	copy.data![33] = 0;
	view.setUint32(20, size, true);
	view.setUint32(24, 1, true);
	view.setUint32(28, at, true);
	store.children!.push(copy);
	store.instance = store.children!.length;
	return store.instance;
}
/** Replace a stored picture for every shape that shows it. */
export function replaceStoredPicture(session: EditSession, index: number, file: Uint8Array): void {
	const picture = encodePicture(officePicture(file));
	const store = storeOf(session.editDocument());
	const old = store?.children?.[index - 1];
	if (!store || !isEntry(old)) refuse('Picture is not in the picture store');
	store.children![index - 1] = appendBlip(session, picture, viewOf(old.data!).getUint32(24, true));
}
export function addStoredPicture(session: EditSession, file: Uint8Array): number {
	const picture = encodePicture(officePicture(file));
	const store = openStore(session);
	store.children!.push(appendBlip(session, picture, 1));
	store.instance = store.children!.length;
	return store.children!.length;
}

/** Store indexes used by a shape's picture, fill and line. */
function* usedPictures(shapes: Iterable<PptNode>): Generator<number> {
	for (const shape of shapes)
		for (const id of [PROP.pictureIndex, PROP.fillPicture, PROP.linePicture]) {
			const index = getProp(shape, id);
			if (index) yield index;
		}
}
/** Count one use less of a stored picture. */
export function forgetPicture(document: PptNode, index: number): void {
	const entry = pictureEntries(document)[index - 1];
	if (isEntry(entry))
		patched(entry, (view) => view.setUint32(24, Math.max(0, view.getUint32(24, true) - 1), true));
}
function adjust(document: PptNode, shapes: Iterable<PptNode>, delta: number): void {
	const entries = pictureEntries(document);
	for (const index of usedPictures(shapes)) {
		const entry = entries[index - 1];
		if (isEntry(entry))
			patched(entry, (view) => view.setUint32(24, Math.max(0, view.getUint32(24, true) + delta), true));
	}
}
export const releasePictures = (document: PptNode, shapes: Iterable<PptNode>): void =>
	adjust(document, shapes, -1);
export const retainPictures = (document: PptNode, shapes: Iterable<PptNode>): void =>
	adjust(document, shapes, 1);

/**
 * Empty the store entries that nothing uses, so that their data can go. The
 * others keep their numbers. An entry is dropped only when neither its count
 * nor a shape of the `live` objects speaks for it.
 */
export function dropUnusedPictures(session: EditSession, live: Iterable<PptNode>): void {
	const used = new Set<number>();
	for (const node of live) for (const index of usedPictures(allShapes(node))) used.add(index);
	const unused = (entry: PptNode, i: number): boolean =>
		isEntry(entry) && !viewOf(entry.data!).getUint32(24, true) && !used.has(i + 1) && viewOf(entry.data!).getUint32(20, true) > 0;
	if (!pictureEntries(session.document).some(unused)) return;
	const entries = pictureEntries(session.editDocument());
	for (const entry of entries.filter(unused)) {
		const data = new Uint8Array(FBSE_SIZE);
		// No position in the stream, which [MS-ODRAW] pairs with a count of zero.
		viewOf(data).setUint32(28, 0xffffffff, true);
		entry.data = data;
		entry.instance = 0;
	}
}

/** Lay the Pictures stream out again with only the pictures the store names. */
export function packPictures(session: EditSession): void {
	const old = session.pictures;
	const entries = pictureEntries(session.document);
	if (!old.length || !entries.length) return;
	const parts: Uint8Array[] = [];
	const offsets = new Map<number, number>();
	let length = 0;
	for (const entry of entries) {
		if (!isEntry(entry)) return;
		const view = viewOf(entry.data!);
		const offset = view.getUint32(28, true);
		if (!view.getUint32(20, true) || offsets.has(offset)) continue;
		const record = offset < old.length ? readArtRecord(old, offset, old.length) : undefined;
		if (!record) return;
		offsets.set(offset, length);
		parts.push(old.subarray(offset, record.end));
		length += record.end - offset;
	}
	// Keep the least size PowerPoint gives the stream, so that it stays out of the small-stream area.
	const size = Math.max(length, Math.min(old.length, 4096));
	const packed = new Uint8Array(size);
	let at = 0;
	for (const part of parts) {
		packed.set(part, at);
		at += part.length;
	}
	// A stream of the least size can still hold a dropped picture.
	if (size === old.length && packed.every((byte, i) => byte === old[i])) return;
	session.editDocument();
	for (const entry of entries) {
		const next = offsets.get(viewOf(entry.data!).getUint32(28, true));
		if (next !== undefined) patched(entry, (view) => view.setUint32(28, next, true));
	}
	session.pictures = packed;
}
