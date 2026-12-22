/**
 * Insert, replace, resize and describe inline pictures. A picture is a
 * special character whose formatting points at a PICFAndOfficeArtData in the
 * `Data` stream ([MS-DOC] 2.9.192, 2.9.193, sprmCPicLocation). Changed
 * pictures are written as new records, because a record can be shared.
 *
 * @module doc-edit-pictures
 */
import { embeddedEntry, fitSize, MAX_SIDE, pictureFile, propertyTable, record } from './doc-edit-art.js';
import type { ArtEdits, PictureFile } from './doc-edit-art.js';
import { refuse } from './doc-edit-error.js';
import { integer } from './doc-edit-format.js';
import { neighbourFormatting, sliceRuns, storyAt, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { writeSplices } from './doc-edit-parts.js';
import { concatBytes, filterPrls, prl } from './doc-edit-prl.js';
import { DataStore, paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import type { DocInlinePicture } from './doc-objects-types.js';
import { ART, artChildren, readArtRecord } from './doc-officeart.js';

export interface DocNewPictureOptions {
	/** Size in twips. With one side given the other keeps the proportions; the picture's own size when both are left out. */
	widthTwips?: number | undefined;
	heightTwips?: number | undefined;
	/** Alternative text. */
	alt?: string | undefined;
}

const PICF_SIZE = 0x44;
const PICTURE_FRAME = 75;
const PIB = 0x104;
const DESCRIPTION = 0x381;
/** Character properties that say what a special character stands for. */
const IDENTITY = new Set([0x0855, 0x6a03, 0x0806, 0x080a, 0x680e]);

const altText = (value: unknown): string => (typeof value === 'string' && value.length < 0x4000 && !value.includes('\0') ? value : refuse('invalid-text'));

export function chosenSize(file: { width: number; height: number }, options: DocNewPictureOptions): readonly [number, number] {
	const { widthTwips: w, heightTwips: h } = options;
	if (w !== undefined) integer(w, 1, MAX_SIDE);
	if (h !== undefined) integer(h, 1, MAX_SIDE);
	if (w !== undefined && h !== undefined) return [w, h];
	if (w !== undefined) return [w, Math.min(MAX_SIDE, Math.max(1, Math.round((w * file.height) / Math.max(1, file.width))))];
	if (h !== undefined) return [Math.min(MAX_SIDE, Math.max(1, Math.round((h * file.width) / Math.max(1, file.height)))), h];
	return fitSize(file.width, file.height);
}

/** Set the displayed size; the natural size stays when a scale can express it. */
function setSize(picf: Uint8Array, width: number, height: number): void {
	const view = new DataView(picf.buffer, picf.byteOffset, picf.byteLength);
	for (const [goalAt, scaleAt, size] of [[28, 32, width], [30, 34, height]] as const) {
		const goal = view.getInt16(goalAt, true);
		const scale = goal > 0 ? Math.round((size * 1000) / goal) : 0;
		if (scale < 1 || scale > 0xffff || Math.round((goal * scale) / 1000) !== size) {
			view.setInt16(goalAt, size, true);
			view.setUint16(scaleAt, 1000, true);
		} else view.setUint16(scaleAt, scale, true);
	}
}

function picf(parts: readonly Uint8Array[], header?: Uint8Array): Uint8Array {
	const out = concatBytes([header ? header.slice(0, PICF_SIZE) : new Uint8Array(PICF_SIZE), ...parts]);
	const view = new DataView(out.buffer);
	view.setInt32(0, out.length, true);
	view.setUint16(4, PICF_SIZE, true);
	view.setUint16(6, 0x64, true); // MM_SHAPE: a drawing with its picture follows
	if (!header) view.setUint16(14, 8, true);
	return out;
}

const pictureShape = (edits: ArtEdits): Uint8Array => record(ART.spContainer, concatBytes([
	record(ART.fsp, Uint8Array.of(0, 4, 0, 0, 0, 0xa, 0, 0), PICTURE_FRAME, false, 2), // shape id 0x400: has an anchor and a type
	propertyTable(edits),
	record(ART.clientAnchor, Uint8Array.of(0, 0, 0, 0x80)),
]), 0, true);

/** A complete record for a new picture. */
export function newRecord(file: PictureFile, width: number, height: number, description: unknown): Uint8Array {
	const alt = description === undefined ? undefined : altText(description);
	const out = picf([pictureShape(new Map<number, { blip: number } | string>([[PIB, { blip: 1 }], ...(alt ? [[DESCRIPTION, alt] as const] : [])])), embeddedEntry(file)]);
	const [w, h] = fitSize(file.width, file.height);
	const view = new DataView(out.buffer);
	view.setInt16(28, w, true);
	view.setInt16(30, h, true);
	setSize(out, width, height);
	return out;
}

/** Add an inline picture at a position. */
export function insertPicture(src: EditSource, at: number, bytes: unknown, options: DocNewPictureOptions): EditOutcome {
	const file = pictureFile(bytes);
	const [width, height] = chosenSize(file, options);
	const story = storyAt(src, at, at);
	const p = paragraphAt(src, at);
	if (tableRole(p) === 'row') refuse('table-row-mark');
	if (src.ctx.text[at] === '\u0005' && story === 'comments') refuse('comment-reference');
	if (src.fields.some((f) => at > f.cpBegin && at <= (f.cpSeparator ?? f.cpEnd))) refuse('field-structure');
	const store = new DataStore(src.ctx.data);
	const location = store.add(newRecord(file, width, height, options.alt));
	const base = neighbourFormatting(readBlock(src, p.cpStart, p.cpEnd), at - p.cpStart, at - p.cpStart);
	const outcome = writeSplices(src, [{ start: at, end: at, text: '\u0001', runs: [{ length: 1, grpprl: locate(base, location) }] }], undefined, { data: store.data!, hasPictures: true });
	return { ...outcome, items: { pictures: 1 } };
}

export const u32 = (v: number) => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, v >>> 24];

/** Formatting of a character that stands for a record of the `Data` stream: a picture, or the data of a field. */
export const locate = (grpprl: Uint8Array, location: number, fieldData = false): Uint8Array =>
	concatBytes([
		filterPrls(grpprl, (op) => !IDENTITY.has(op) && !(fieldData && op === 0x0802)),
		// Word reads field data only from a character that also has sprmCFFldVanish.
		...(fieldData ? [prl(0x0802, 0x81)] : []), prl(0x6a03, ...u32(location)), ...(fieldData ? [prl(0x0806, 1)] : []), prl(0x0855, 1),
	]);

/** Point the picture or data character at a new record. */
export function relocate(src: EditSource, cp: number, bytes: Uint8Array, fieldData = false): EditOutcome {
	const p = paragraphAt(src, cp);
	const block = readBlock(src, p.cpStart, p.cpEnd);
	const at = cp - p.cpStart;
	const store = new DataStore(src.ctx.data);
	const location = store.add(bytes);
	block.runs = [
		...sliceRuns(block.runs, 0, at),
		...sliceRuns(block.runs, at, at + 1).map((r) => ({ length: 1, grpprl: locate(r.grpprl, location, fieldData) })),
		...sliceRuns(block.runs, at + 1, block.text.length),
	];
	return { bytes: writeEdit(src, { content: { start: p.cpStart, end: p.cpEnd, block }, data: store.data! }), text: src.ctx.text, moves: [] };
}

/** The stored record of a picture: header, drawing shape and picture blocks. */
function storedParts(src: EditSource, picture: DocInlinePicture) {
	const data = src.ctx.data!;
	const at = picture.dataOffset;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const end = at + view.getInt32(at, true);
	const linked = view.getUint16(at + 6, true) === 0x66;
	const start = at + PICF_SIZE + (linked ? 1 + data[at + PICF_SIZE]! : 0);
	const shape = readArtRecord(data, start, end);
	return {
		data, linked, header: data.slice(at, start), end,
		shape: shape?.type === ART.spContainer ? shape : undefined,
		blocks: data.slice(shape?.type === ART.spContainer ? shape.end : start, end),
	};
}

/** The drawing shape with changed properties. */
function editShape(src: EditSource, stored: ReturnType<typeof storedParts>, edits: ArtEdits): Uint8Array {
	const { data, shape } = stored;
	if (!shape) return pictureShape(edits);
	const children = artChildren(data, shape, src.ctx.limits.maxRecords);
	const table = children.find((c) => c.type === ART.fopt);
	const parts = children.map((c) => (c === table ? propertyTable(edits, { bytes: data, rec: c }) : data.slice(c.start, c.end)));
	if (!table) parts.splice(1, 0, propertyTable(edits));
	return record(ART.spContainer, concatBytes(parts), 0, true);
}

export function resizePicture(src: EditSource, picture: DocInlinePicture, options: Pick<DocNewPictureOptions, 'widthTwips' | 'heightTwips'>): EditOutcome {
	const [width, height] = chosenSize({ width: picture.widthTwips, height: picture.heightTwips }, options);
	const { data, header, end } = storedParts(src, picture);
	const bytes = concatBytes([header, data.subarray(picture.dataOffset + header.length, end)]);
	setSize(bytes, width, height);
	return relocate(src, picture.cp, bytes);
}

/** Show another image; size, crop and description stay unless given. */
export function replacePicture(src: EditSource, picture: DocInlinePicture, bytes: unknown, options: DocNewPictureOptions): EditOutcome {
	const file = pictureFile(bytes);
	const stored = storedParts(src, picture);
	const shape = editShape(src, stored, new Map<number, { blip: number } | string | null>([
		[PIB, { blip: 1 }], [0x105, null], [0x106, null], // file name and flags of a linked picture
		...(options.alt === undefined ? [] : [[DESCRIPTION, altText(options.alt) || null] as const]),
	]));
	const out = picf([shape, embeddedEntry(file)], stored.header);
	const [w, h] = fitSize(file.width, file.height);
	const view = new DataView(out.buffer);
	view.setInt16(28, w, true);
	view.setInt16(30, h, true);
	const given = options.widthTwips !== undefined || options.heightTwips !== undefined;
	setSize(out, ...(given ? chosenSize(file, options) : [Math.max(1, Math.min(MAX_SIDE, picture.widthTwips)), Math.max(1, Math.min(MAX_SIDE, picture.heightTwips))] as const));
	return relocate(src, picture.cp, out);
}

export function setPictureAlt(src: EditSource, picture: DocInlinePicture, alt: unknown): EditOutcome {
	const text = altText(alt);
	const stored = storedParts(src, picture);
	if (!stored.shape && stored.linked) return refuse('linked-picture');
	const shape = editShape(src, stored, new Map([[DESCRIPTION, text || null]]));
	const out = concatBytes([stored.header, shape, stored.blocks]);
	new DataView(out.buffer).setInt32(0, out.length, true);
	return relocate(src, picture.cp, out);
}
