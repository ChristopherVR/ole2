/**
 * Create, change and delete floating shapes, pictures and text boxes. A shape
 * has an anchor character, an FSPA entry with its rectangle, a record in the
 * drawing, and for text its own part of the text box story ([MS-DOC] 2.8.27,
 * 2.8.30 to 2.8.32, 2.9.106, 2.9.253, 2.9.312).
 *
 * @module doc-edit-shapes
 */
import { MAX_SIDE, pictureFile, propertyTable } from './doc-edit-art.js';
import type { ArtEdits } from './doc-edit-art.js';
import type { TableUpdates } from './doc-edit-cp.js';
import { childOf, container, DrawingEditor, DRAWINGS } from './doc-edit-drawing.js';
import type { ArtNode } from './doc-edit-drawing.js';
import { refuse } from './doc-edit-error.js';
import { flag, integer } from './doc-edit-format.js';
import { editableText, moveOf, neighbourFormatting, replaceText, storyAt, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { closingParagraph, documentLength } from './doc-edit-notes.js';
import { writeSplices } from './doc-edit-parts.js';
import { chosenSize } from './doc-edit-pictures.js';
import type { DocNewPictureOptions } from './doc-edit-pictures.js';
import { concatBytes, filterPrls, prl } from './doc-edit-prl.js';
import { paragraphAt, readBlock, tailOffset, writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import type { DocShapeWrap } from './doc-objects-types.js';
import { ART } from './doc-officeart.js';
import type { DocStoryId } from './doc-story.js';
import { buildBlip, buildFbse } from './ppt/writer/blip-writer.js';

/** Place, size and look of a floating shape. Properties left out stay as they are. */
export interface DocShapeFormatChange {
	/** Position from the edge {@link relativeX} and {@link relativeY} name, in twips; may be negative. */
	leftTwips?: number | undefined;
	topTwips?: number | undefined;
	widthTwips?: number | undefined;
	heightTwips?: number | undefined;
	relativeX?: 'margin' | 'page' | 'column' | undefined;
	relativeY?: 'margin' | 'page' | 'paragraph' | undefined;
	/** How text flows around the shape; `none` puts it in front of or behind the text. */
	wrap?: Exclude<DocShapeWrap, 'unknown'> | undefined;
	wrapSide?: 'both' | 'left' | 'right' | 'largest' | undefined;
	behindText?: boolean | undefined;
	/** `RRGGBB`, or `null` for no fill. */
	fillColor?: string | null | undefined;
	/** 0 (transparent) to 1. */
	fillOpacity?: number | undefined;
	/** `RRGGBB`, or `null` for no outline. */
	lineColor?: string | null | undefined;
	lineWidthPt?: number | undefined;
	rotationDegrees?: number | undefined;
	name?: string | undefined;
	alt?: string | undefined;
}

export interface DocNewShapeOptions extends DocShapeFormatChange {
	/** `rectangle` when left out. Other presets are given by their number (MSOSPT, [MS-ODRAW] 2.4.24). */
	type?: 'rectangle' | 'roundedRectangle' | 'ellipse' | 'diamond' | 'triangle' | 'line' | 'textBox' | number | undefined;
	/** Text inside the shape. */
	text?: string | undefined;
}

export type DocNewFloatingPictureOptions = DocShapeFormatChange & DocNewPictureOptions;

/** Everything that differs between the main text and headers. */
interface Host {
	readonly label: number;
	readonly anchors: number;
	readonly story: DocStoryId & ('textboxes' | 'headerTextboxes');
	readonly texts: number;
	readonly breaks: number;
	readonly fields: number;
}
const HOSTS: Readonly<Partial<Record<DocStoryId, Host>>> = {
	main: { label: 0, anchors: 40, story: 'textboxes', texts: 56, breaks: 75, fields: 57 },
	headers: { label: 1, anchors: 41, story: 'headerTextboxes', texts: 58, breaks: 76, fields: 59 },
};

const TYPES = { rectangle: 1, roundedRectangle: 2, ellipse: 3, diamond: 4, triangle: 5, line: 20, textBox: 202, picture: 75 } as const;
const REL_X = ['margin', 'page', 'column'];
const REL_Y = ['margin', 'page', 'paragraph'];
const WRAPS = ['unknown', 'topAndBottom', 'square', 'none', 'tight', 'through'];
const SIDES = ['both', 'left', 'right', 'largest'];
const KEYS = new Set([
	'leftTwips', 'topTwips', 'widthTwips', 'heightTwips', 'relativeX', 'relativeY', 'wrap', 'wrapSide', 'behindText', 'fillColor',
	'fillOpacity', 'lineColor', 'lineWidthPt', 'rotationDegrees', 'name', 'alt', 'type', 'text',
]);
const SPA_SIZE = 26;
const FTXBXS_SIZE = 22;
const TBKD_SIZE = 6;
const TEXT_ID = 0x80;
const PIB = 0x104;

const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const u32 = (v: number) => Uint8Array.of(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, v >>> 24);
const u16 = (v: number) => Uint8Array.of(v & 255, (v >>> 8) & 255);

interface Plc {
	cps: number[];
	data: Uint8Array[];
}

function readPlc(src: EditSource, index: number, size: number): Plc {
	const plc = src.ctx.plc(index, size);
	if (!plc) return src.ctx.pair(index).lcb ? refuse(`invalid-table-${index}`) : { cps: [], data: [] };
	return { cps: plc.cps.slice(), data: plc.cps.slice(1).map((_, i) => src.ctx.table.slice(plc.dataAt(i), plc.dataAt(i) + size)) };
}

const writePlc = (plc: Plc): Uint8Array => concatBytes([...plc.cps.map(u32), ...plc.data]);

function oneOf(values: readonly string[], value: unknown): number {
	const at = values.indexOf(value as string);
	return at < 0 || value === 'unknown' ? refuse('invalid-formatting') : at;
}

function rgb(value: unknown): number {
	if (typeof value !== 'string' || !/^#?[\da-f]{6}$/iu.test(value)) return refuse('invalid-formatting');
	const n = Number.parseInt(value.replace('#', ''), 16);
	return ((n & 255) << 16) | (n & 0xff00) | (n >>> 16);
}

const real = (value: unknown, min: number, max: number): number =>
	typeof value === 'number' && value >= min && value <= max ? value : refuse('invalid-formatting');

const plain = (value: unknown): string => (typeof value === 'string' && value.length < 0x4000 && !value.includes('\0') ? value : refuse('invalid-text'));

/** Drawing properties for a change. Boolean groups carry a "use" bit above each value. */
function drawingEdits(change: DocShapeFormatChange, bools: (id: number) => number): ArtEdits {
	const edits = new Map<number, number | string | null>();
	const bit = (id: number, at: number, on: boolean) => {
		const old = (edits.get(id) as number | undefined) ?? bools(id);
		edits.set(id, ((old & ~(1 << at)) | ((on ? 1 : 0) << at) | (1 << (at + 16))) >>> 0);
	};
	if (change.rotationDegrees !== undefined) edits.set(0x4, Math.round((((real(change.rotationDegrees, -3600, 3600) % 360) + 360) % 360) * 65536));
	if (change.fillColor !== undefined) {
		if (change.fillColor !== null) edits.set(0x180, 0).set(0x181, rgb(change.fillColor)).set(0x186, null);
		bit(0x1bf, 4, change.fillColor !== null);
	}
	if (change.fillOpacity !== undefined) edits.set(0x182, Math.round(real(change.fillOpacity, 0, 1) * 65536));
	if (change.lineColor !== undefined) {
		if (change.lineColor !== null) edits.set(0x1c0, rgb(change.lineColor));
		bit(0x1ff, 3, change.lineColor !== null);
	}
	if (change.lineWidthPt !== undefined) edits.set(0x1cb, Math.round(real(change.lineWidthPt, 0, 1584) * 12700));
	if (change.behindText !== undefined) bit(0x3bf, 5, flag(change.behindText) === 1);
	if (change.name !== undefined) edits.set(0x380, plain(change.name) || null);
	if (change.alt !== undefined) edits.set(0x381, plain(change.alt) || null);
	return edits;
}

/** What a position is measured from, as Word reads it; column and paragraph are the defaults. */
function originEdits(change: DocShapeFormatChange): Map<number, number | null> {
	const edits = new Map<number, number | null>();
	const put = (id: number, value: number) => edits.set(id, value === 2 ? null : value);
	if (change.relativeX !== undefined) put(0x390, oneOf(REL_X, change.relativeX));
	if (change.relativeY !== undefined) put(0x392, oneOf(REL_Y, change.relativeY));
	return edits;
}

/** Position, size and wrapping live in the FSPA. */
function editAnchor(old: Uint8Array, change: DocShapeFormatChange): Uint8Array {
	const out = new Uint8Array(old);
	const v = view(out);
	const at = (value: unknown) => integer(value, -31680, 31680);
	const width = change.widthTwips === undefined ? v.getInt32(12, true) - v.getInt32(4, true) : integer(change.widthTwips, 0, MAX_SIDE);
	const height = change.heightTwips === undefined ? v.getInt32(16, true) - v.getInt32(8, true) : integer(change.heightTwips, 0, MAX_SIDE);
	const left = change.leftTwips === undefined ? v.getInt32(4, true) : at(change.leftTwips);
	const top = change.topTwips === undefined ? v.getInt32(8, true) : at(change.topTwips);
	[left, top, left + width, top + height].forEach((value, i) => v.setInt32(4 + i * 4, value, true));
	let flags = v.getUint16(20, true);
	const put = (shift: number, mask: number, value: number) => { flags = (flags & ~(mask << shift)) | (value << shift); };
	if (change.relativeX !== undefined) put(1, 3, oneOf(REL_X, change.relativeX));
	if (change.relativeY !== undefined) put(3, 3, oneOf(REL_Y, change.relativeY));
	if (change.wrap !== undefined) put(5, 15, oneOf(WRAPS, change.wrap));
	if (change.wrapSide !== undefined) put(9, 15, oneOf(SIDES, change.wrapSide));
	if (change.behindText !== undefined) put(14, 1, flag(change.behindText));
	v.setUint16(20, flags, true);
	return out;
}

function checkChange(change: DocShapeFormatChange): void {
	if (change === null || typeof change !== 'object') refuse('invalid-formatting');
	for (const [key, value] of Object.entries(change)) if (!KEYS.has(key) && value !== undefined) refuse('invalid-formatting');
}

const hostOf = (src: EditSource, cp: number): Host => HOSTS[storyAt(src, cp, cp)] ?? refuse('drawing-outside-main-text');

const tableNode = (type: number, bytes: Uint8Array): ArtNode => ({ ver: 3, inst: (bytes[0]! | (bytes[1]! << 8)) >>> 4, type, data: bytes.slice(8) });

/** The type, properties and client records of a new shape. */
function newShape(type: number, edits: ArtEdits, anchor: number, textId: number, newer: ArtEdits): (spid: number) => ArtNode {
	const at = (t: number, data: Uint8Array): ArtNode => ({ ver: 0, inst: 0, type: t, data });
	const table = propertyTable(edits);
	const extra = [...newer.values()].some((v) => v !== null) ? [tableNode(ART.tertiaryFopt, propertyTable(newer, undefined, ART.tertiaryFopt))] : [];
	return (spid) => container(ART.spContainer, [
		{ ver: 2, inst: type, type: ART.fsp, data: concatBytes([u32(spid), u32(0xa00)]) }, // has an anchor and a type
		tableNode(ART.fopt, table),
		...extra,
		at(ART.clientAnchor, u32(anchor)),
		at(ART.clientData, u32(1)),
		...(textId ? [at(ART.clientTextbox, u32(textId))] : []),
	]);
}

/** The anchor of the shape is entry `index` of its table; entries after it move by `by`. */
function shiftAnchors(drawing: DrawingEditor, host: Host, index: number, by: number): void {
	for (const shape of drawing.shapes(host.label)) {
		const anchor = childOf(shape, ART.clientAnchor);
		if (!anchor || anchor.data.length !== 4) continue;
		const at = view(anchor.data).getInt32(0, true);
		if (at >= index && at < 0x7fffffff) view(anchor.data).setInt32(0, at + by, true);
	}
}

interface NewShape {
	readonly type: number;
	readonly change: DocShapeFormatChange;
	readonly edits: ArtEdits;
	readonly text: string | undefined;
	/** One-based index in the picture store. */
	readonly picture?: number;
}

/** Add the anchor character, its FSPA and the drawing record; `texts` is the text box entry when there is one. */
function insertShape(src: EditSource, at: number, shape: NewShape): EditOutcome {
	const host = hostOf(src, at);
	const p = paragraphAt(src, at);
	if (tableRole(p) === 'row') refuse('table-row-mark');
	if (src.guards.has(at)) refuse('closing-paragraph');
	if (src.fields.some((f) => at > f.cpBegin && at <= f.cpEnd)) refuse('field-structure');
	const anchors = readPlc(src, host.anchors, SPA_SIZE);
	const base = src.ctx.extents[storyAt(src, at, at)].start;
	const local = at - base;
	const index = anchors.cps.slice(0, -1).filter((cp) => cp < local).length;
	const drawing = new DrawingEditor(src);
	shiftAnchors(drawing, host, index, 1);
	const entry = shape.text === undefined ? 0 : Math.max(1, readPlc(src, host.texts, FTXBXS_SIZE).data.length);
	const edits = new Map([...shape.edits, ...(entry ? [[TEXT_ID, entry * 0x10000] as const] : []), ...(shape.picture ? [[PIB, { blip: shape.picture }] as const] : [])]);
	const spid = drawing.add(host.label, newShape(shape.type, edits, index, entry * 0x10000, originEdits(shape.change)));
	if (shape.picture) drawing.countReference(shape.picture, 1);
	const spa = editAnchor(concatBytes([u32(spid), new Uint8Array(16), u16(0), u32(0)]), {
		leftTwips: 0, topTwips: 0, relativeX: 'column', relativeY: 'paragraph', wrap: 'square', wrapSide: 'both', ...defined(shape.change),
	});
	const plc: Plc = anchors.cps.length ? {
		cps: [...anchors.cps.slice(0, index), local, ...anchors.cps.slice(index).map((cp) => cp + 1)],
		data: [...anchors.data.slice(0, index), spa, ...anchors.data.slice(index)],
	} : { cps: [local, src.ctx.extents[storyAt(src, at, at)].length + 2], data: [spa] };
	const block = readBlock(src, p.cpStart, p.cpEnd);
	const run = neighbourFormatting(block, at - p.cpStart, at - p.cpStart);
	const mark = concatBytes([filterPrls(run, (op) => op !== 0x0855), prl(0x0855, 1)]);
	const tables: TableUpdates = new Map([[host.anchors, writePlc(plc)], [DRAWINGS, drawing.bytes()]]);
	const outcome = chain(src, [
		...(shape.text === undefined ? [] : [(s: EditSource) => insertBoxText(s, host, spid, shape.text!)]),
		// Text boxes come after the main text and headers, so `at` still holds.
		(s) => writeSplices(s, [{ start: at, end: at, text: '\u0008', runs: [{ length: 1, grpprl: mark }] }], tables),
	]);
	return { ...outcome, items: { ...outcome.items, shapes: 1 } };
}

const defined = <T extends object>(value: T): T => Object.fromEntries(Object.entries(value).filter(([, v]) => v !== undefined)) as T;

const reusable = concatBytes([u32(0xffffffff), new Uint8Array(6), u32(0xffffffff), new Uint8Array(8)]);

/** Add text for shape `spid` after the text of the other boxes, creating the story when it is empty. */
function insertBoxText(src: EditSource, host: Host, spid: number, value: string): EditOutcome {
	const { ctx } = src;
	const extent = ctx.extents[host.story];
	const first = extent.length === 0;
	const texts = readPlc(src, host.texts, FTXBXS_SIZE);
	const breaks = readPlc(src, host.breaks, TBKD_SIZE);
	const count = texts.data.length;
	const local = first ? 0 : texts.cps[count - 1]!;
	if (!first && (count < 1 || local >= extent.length)) refuse(`invalid-table-${host.texts}`);
	const text = `${value}\r\r`;
	const none = new Uint8Array(0);
	const block: EditBlock = {
		text,
		runs: [{ length: text.length, grpprl: none }],
		paragraphs: text.split('\r').slice(0, -1).map((line) => ({ length: line.length + 1, istd: 0, grpprl: none })),
	};
	const add = (extra: EditBlock) => {
		block.text += extra.text;
		block.runs.push(...extra.runs);
		block.paragraphs.push(...extra.paragraphs);
	};
	let inserted = text.length;
	if (first) {
		add({ text: '\r', runs: [{ length: 1, grpprl: none }], paragraphs: [{ length: 1, istd: 0, grpprl: none }] });
		inserted++;
		if (documentLength(src) === ctx.extents.main.length) add(closingParagraph(src));
	}
	const entry = concatBytes([u32(1), new Uint8Array(10), u32(spid), new Uint8Array(4)]);
	const next: Plc = first ? { cps: [0, text.length, text.length + 3], data: [entry, reusable] } : {
		cps: [...texts.cps.slice(0, count), local + text.length, ...texts.cps.slice(count).map((cp) => cp + text.length)],
		data: [...texts.data.slice(0, -1), entry, texts.data.at(-1)!],
	};
	const index = next.data.length - 2;
	const last = breaks.data.length - 1;
	const page = concatBytes([u16(index), new Uint8Array(4)]);
	const nextBreaks: Plc = last < 0 ? { cps: next.cps.slice(-3), data: [page, concatBytes([u16(0xffff), new Uint8Array(4)])] } : {
		cps: [...breaks.cps.slice(0, last + 1), local + text.length, ...breaks.cps.slice(last + 1).map((cp) => cp + text.length)],
		data: [...breaks.data.slice(0, last), page, breaks.data[last]!],
	};
	if (last < 0 && !first) refuse(`invalid-table-${host.breaks}`);
	if (first) nextBreaks.cps = next.cps.slice();
	const at = extent.start + local;
	const tables: TableUpdates = new Map([[host.texts, writePlc(next)], [host.breaks, writePlc(nextBreaks)]]);
	const change = { at, removed: 0, inserted, story: host.story, before: true, dirtyStart: at, dirtyEnd: at, skip: new Set(tables.keys()) };
	return {
		bytes: writeEdit(src, { content: { start: at, end: at, block }, change, tables }),
		text: ctx.text.slice(0, at) + block.text + ctx.text.slice(at),
		moves: [moveOf(src, at, 0, block.text.length, true)],
		items: { textboxes: 1 },
	};
}

/** Add a shape or text box anchored at a position. */
export function addShape(src: EditSource, at: number, options: DocNewShapeOptions): EditOutcome {
	checkChange(options);
	const { type = 'rectangle', text } = options;
	const kind = typeof type === 'number' ? integer(type, 1, 202) : (Object.hasOwn(TYPES, type) ? TYPES[type] : refuse('invalid-formatting'));
	if (kind === TYPES.picture) refuse('invalid-formatting');
	const value = kind === TYPES.textBox || text !== undefined ? editableText(text ?? '') : undefined;
	if (kind === TYPES.line && value !== undefined) refuse('text-in-line');
	const change = { widthTwips: 2880, heightTwips: 1440, ...defined(options) };
	return insertShape(src, at, { type: kind, change, edits: drawingEdits(change, () => 0), text: value });
}

/** Keep a picture file in the stream shared by all pictures of the drawing; returns the entry for the store. */
function storePicture(src: EditSource, file: ReturnType<typeof pictureFile>): { tail: Uint8Array; entry: Uint8Array } {
	const blip = buildBlip(file.data, file.uid);
	return { tail: blip, entry: buildFbse(file.data, file.uid, tailOffset(src.ctx), blip.length) };
}

/** Add a floating picture anchored at a position. */
export function addFloatingPicture(src: EditSource, at: number, bytes: unknown, options: DocNewFloatingPictureOptions): EditOutcome {
	checkChange(options);
	if ('type' in options || 'text' in options) refuse('invalid-formatting');
	hostOf(src, at);
	const file = pictureFile(bytes);
	const [widthTwips, heightTwips] = chosenSize(file, options);
	const change = { ...options, widthTwips, heightTwips };
	return chain(src, [
		(s) => {
			const { tail, entry } = storePicture(s, file);
			const drawing = new DrawingEditor(s);
			drawing.addToStore(entry);
			// The entry counts the shape added next.
			drawing.countReference(drawing.store.length, -1);
			return { bytes: writeEdit(s, { tail, tables: new Map([[DRAWINGS, drawing.bytes()]]), hasPictures: true }), text: s.ctx.text, moves: [] };
		},
		(s) => insertShape(s, at, { type: TYPES.picture, change, edits: drawingEdits(change, () => 0), text: undefined, picture: new DrawingEditor(s).store.length }),
	]);
}

/** Where the anchor at `cp` is stored. */
function locate(src: EditSource, cp: number, spid: number) {
	const host = hostOf(src, cp);
	const anchors = readPlc(src, host.anchors, SPA_SIZE);
	const local = cp - src.ctx.extents[storyAt(src, cp, cp)].start;
	const index = anchors.cps.findIndex((at, i) => i < anchors.data.length && at === local && view(anchors.data[i]!).getUint32(0, true) === spid);
	if (index < 0) return refuse('stale-shape');
	const drawing = new DrawingEditor(src);
	return { host, anchors, index, drawing, entry: drawing.find(spid) ?? refuse('invalid-drawing') };
}

const properties = (node: ArtNode, type: number) => {
	const table = childOf(node, type);
	return table && { bytes: table.data, rec: { ver: 3, inst: table.inst, type, start: 0, body: 0, end: table.data.length } };
};

/** Change one property table of a shape in place. */
function editTable(node: ArtNode, type: number, edits: ArtEdits, create: boolean): void {
	const old = properties(node, type);
	if (!old && !create) return;
	const bytes = propertyTable(edits, old, type);
	const next = tableNode(type, bytes);
	const at = node.children!.findIndex((c) => c.type === type);
	if (at >= 0) node.children![at] = next;
	else node.children!.splice(node.children!.findIndex((c) => c.type === (type === ART.fopt ? ART.fsp : ART.fopt)) + 1, 0, next);
}

const readBool = (node: ArtNode) => (id: number): number => {
	const table = childOf(node, ART.fopt);
	for (let i = 0; table && i < table.inst && i * 6 + 6 <= table.data.length; i++) {
		if ((view(table.data).getUint16(i * 6, true) & 0x3fff) === id) return view(table.data).getUint32(i * 6 + 2, true);
	}
	return 0;
};

/** Change the place, size or look of a shape. */
export function formatShape(src: EditSource, cp: number, spid: number, change: DocShapeFormatChange): EditOutcome {
	checkChange(change);
	if ('type' in change || 'text' in change) refuse('invalid-formatting');
	const { host, anchors, index, drawing, entry } = locate(src, cp, spid);
	const sp = entry.node;
	const group = sp.type !== ART.spContainer;
	const looks = [change.fillColor, change.fillOpacity, change.lineColor, change.lineWidthPt, change.rotationDegrees].some((v) => v !== undefined);
	if (group && (looks || change.widthTwips !== undefined || change.heightTwips !== undefined)) refuse('shape-group');
	const target = group ? childOf(sp, ART.spContainer)! : sp;
	const edits = drawingEdits(change, readBool(target));
	if (edits.size) editTable(target, ART.fopt, edits, true);
	const stale = new Map<number, null>();
	// Alignments and relative sizes, and the copy of the shape newer versions keep, would override the change.
	if ([change.leftTwips, change.topTwips, change.relativeX, change.relativeY].some((v) => v !== undefined)) for (const id of [0x38f, 0x391]) stale.set(id, null);
	const origins = originEdits(change);
	for (const id of origins.keys()) stale.set(id, null);
	if (change.widthTwips !== undefined || change.heightTwips !== undefined) for (const id of [0x7c0, 0x7c1, 0x7c4, 0x7c5]) stale.set(id, null);
	if (Object.values(change).some((v) => v !== undefined)) stale.set(0x3a9, null);
	for (const type of [ART.fopt, ART.secondaryFopt, ART.tertiaryFopt]) editTable(target, type, stale, false);
	if (origins.size) editTable(target, ART.tertiaryFopt, origins, true);
	if (change.behindText !== undefined) {
		// The flag may also be in the table newer versions add.
		const id = 0x3bf;
		if (hasProperty(target, ART.tertiaryFopt, id)) editTable(target, ART.tertiaryFopt, new Map([[id, behindBits(target, change.behindText)]]), false);
	}
	anchors.data[index] = editAnchor(anchors.data[index]!, change);
	return { bytes: writeEdit(src, { tables: new Map([[host.anchors, writePlc(anchors)], [DRAWINGS, drawing.bytes()]]) }), text: src.ctx.text, moves: [] };
}

const propertyValue = (node: ArtNode, type: number, id: number): number | undefined => {
	const table = childOf(node, type);
	for (let i = 0; table && i < table.inst && i * 6 + 6 <= table.data.length; i++) {
		if ((view(table.data).getUint16(i * 6, true) & 0x3fff) === id) return view(table.data).getUint32(i * 6 + 2, true);
	}
	return undefined;
};
const hasProperty = (node: ArtNode, type: number, id: number) => propertyValue(node, type, id) !== undefined;
const behindBits = (node: ArtNode, on: boolean) => ((propertyValue(node, ART.tertiaryFopt, 0x3bf)! & ~0x20) | (on ? 0x20 : 0) | 0x200000) >>> 0;

/** Show another image in a floating picture. */
export function replaceFloatingPicture(src: EditSource, cp: number, spid: number, bytes: unknown): EditOutcome {
	const file = pictureFile(bytes);
	const { drawing, entry } = locate(src, cp, spid);
	const old = propertyValue(entry.node, ART.fopt, PIB);
	if (entry.node.type !== ART.spContainer || old === undefined) return refuse('not-a-picture');
	const { tail, entry: stored } = storePicture(src, file);
	drawing.countReference(old, -1);
	const picture = drawing.addToStore(stored);
	editTable(entry.node, ART.fopt, new Map<number, { blip: number } | null>([[PIB, { blip: picture }], [0x105, null], [0x106, null], [0x3a9, null]]), true);
	editTable(entry.node, ART.tertiaryFopt, new Map([[0x3a9, null]]), false);
	return { bytes: writeEdit(src, { tail, tables: new Map([[DRAWINGS, drawing.bytes()]]), hasPictures: true }), text: src.ctx.text, moves: [] };
}

/** Delete a shape with its anchor and text. */
export function removeShape(src: EditSource, cp: number, spid: number): EditOutcome {
	const { host, anchors, index, drawing, entry } = locate(src, cp, spid);
	const inside: ArtNode[] = [];
	const walk = (node: ArtNode) => {
		if (node.type === ART.spContainer) inside.push(node);
		node.children?.forEach(walk);
	};
	walk(entry.node);
	const boxes = inside.flatMap((node) => {
		const id = propertyValue(node, ART.fopt, TEXT_ID);
		return id ? [{ node, id }] : [];
	});
	for (const { node, id } of boxes) {
		// Text that runs on into other shapes would lose its place.
		if (id & 0xffff || propertyValue(node, ART.fopt, 0x8a)) refuse('linked-text-box');
	}
	for (const node of inside) {
		const picture = propertyValue(node, ART.fopt, PIB);
		if (picture) drawing.countReference(picture, -1);
	}
	drawing.remove(entry);
	shiftAnchors(drawing, host, index, -1);
	const ids = boxes.map((b) => b.id >>> 16).sort((a, b) => b - a);
	const left = readPlc(src, host.texts, FTXBXS_SIZE).data.length - 1 - ids.length;
	for (const gone of ids) {
		for (const node of drawing.shapes(host.label)) {
			const id = propertyValue(node, ART.fopt, TEXT_ID);
			if (!id || id >>> 16 <= gone) continue;
			editTable(node, ART.fopt, new Map([[TEXT_ID, id - 0x10000]]), false);
			const client = childOf(node, ART.clientTextbox);
			if (client?.data.length === 4) client.data = u32(id - 0x10000);
		}
	}
	anchors.cps.splice(index, 1);
	anchors.data.splice(index, 1);
	const tables: TableUpdates = new Map([
		[host.anchors, anchors.data.length ? writePlc({ ...anchors, cps: anchors.cps.map((at, i) => (i >= index ? at - 1 : at)) }) : null],
		[DRAWINGS, drawing.bytes()],
	]);
	const outcome = chain(src, [
		(s) => replaceText(s, cp, cp + 1, '', { dropReferences: true, tables }),
		...(left === 0 && ids.length ? [(s: EditSource) => removeBoxStory(s, host)] : ids.map((id) => (s: EditSource) => removeBoxText(s, host, id - 1))),
	]);
	return { ...outcome, items: { shapes: -1, textboxes: -ids.length } };
}

function removeBoxText(src: EditSource, host: Host, index: number): EditOutcome {
	const { ctx } = src;
	const texts = readPlc(src, host.texts, FTXBXS_SIZE);
	const breaks = readPlc(src, host.breaks, TBKD_SIZE);
	const from = texts.cps[index]!;
	const to = texts.cps[index + 1]!;
	const size = to - from;
	texts.cps.splice(index + 1, 1);
	texts.data.splice(index, 1);
	texts.cps = texts.cps.map((cp, i) => (i > index ? cp - size : cp));
	const kept = breaks.data.map((data, i) => ({ data, cp: breaks.cps[i]!, box: view(data).getInt16(0, true) })).filter((b) => b.box !== index);
	const last = breaks.cps.at(-1)! - size;
	const nextBreaks: Plc = {
		cps: [...kept.map((b) => (b.cp >= to ? b.cp - size : b.cp)), last],
		data: kept.map((b) => (b.box > index ? concatBytes([u16(b.box - 1), b.data.subarray(2)]) : b.data)),
	};
	const tables: TableUpdates = new Map([[host.texts, writePlc(texts)], ...(breaks.data.length ? [[host.breaks, writePlc(nextBreaks)] as const] : [])]);
	return cutStory(src, host, ctx.extents[host.story].start + from, size, 0, tables);
}

/** Delete the text box story with its last box. */
function removeBoxStory(src: EditSource, host: Host): EditOutcome {
	const { ctx } = src;
	const extent = ctx.extents[host.story];
	const alone = documentLength(src) === ctx.extents.main.length + extent.length && ctx.text.length === documentLength(src) + 1;
	return cutStory(src, host, extent.start, extent.length, alone ? 1 : 0, new Map([[host.texts, null], [host.breaks, null], [host.fields, null]]));
}

function cutStory(src: EditSource, host: Host, start: number, removed: number, closing: number, tables: TableUpdates): EditOutcome {
	const { ctx } = src;
	const end = start + removed;
	const change = { at: start, removed, inserted: 0, story: host.story, dirtyStart: start, dirtyEnd: end, skip: new Set(tables.keys()) };
	return {
		bytes: writeEdit(src, { content: { start, end: end + closing, block: { text: '', runs: [], paragraphs: [] } }, change, tables }),
		text: ctx.text.slice(0, start) + ctx.text.slice(end + closing),
		moves: [moveOf(src, start, removed + closing, 0)],
	};
}
