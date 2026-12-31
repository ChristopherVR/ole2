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
import { editTable, FTXBXS_SIZE, hostOf, insertBoxText, propertyValue, readPlc, releaseTexts, SPA_SIZE, tableNode, TEXT_ID, u16, u32, view, writePlc } from './doc-edit-boxes.js';
import type { Host, Plc } from './doc-edit-boxes.js';
import { childOf, container, DrawingEditor, DRAWINGS, headOf } from './doc-edit-drawing.js';
import type { ArtNode, ShapeEntry } from './doc-edit-drawing.js';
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
	/** Text and font of WordArt; parts left out stay as they are. */
	wordArt?: DocWordArtChange | undefined;
}

export interface DocWordArtChange {
	/** `\n` starts another line. */
	text?: string | undefined;
	font?: string | undefined;
	bold?: boolean | undefined;
	italic?: boolean | undefined;
}

export interface DocNewShapeOptions extends DocShapeFormatChange {
	/** `rectangle` when left out. Other presets are given by their number (MSOSPT, [MS-ODRAW] 2.4.24). */
	type?: 'rectangle' | 'roundedRectangle' | 'ellipse' | 'diamond' | 'triangle' | 'line' | 'textBox' | number | undefined;
	/** Text inside the shape. */
	text?: string | undefined;
	/** Text drawn as the shape. `type` is then a number from 136 (plain text) to 175; 136 when left out. */
	wordArt?: (DocWordArtChange & { text: string }) | undefined;
}

export type DocNewFloatingPictureOptions = DocShapeFormatChange & DocNewPictureOptions;

const TYPES = { rectangle: 1, roundedRectangle: 2, ellipse: 3, diamond: 4, triangle: 5, line: 20, textBox: 202, picture: 75 } as const;
const REL_X = ['margin', 'page', 'column'];
const REL_Y = ['margin', 'page', 'paragraph'];
const WRAPS = ['unknown', 'topAndBottom', 'square', 'none', 'tight', 'through'];
const SIDES = ['both', 'left', 'right', 'largest'];
const KEYS = new Set([
	'leftTwips', 'topTwips', 'widthTwips', 'heightTwips', 'relativeX', 'relativeY', 'wrap', 'wrapSide', 'behindText', 'fillColor',
	'fillOpacity', 'lineColor', 'lineWidthPt', 'rotationDegrees', 'name', 'alt', 'type', 'text', 'wordArt',
]);
const PIB = 0x104;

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
export function drawingEdits(change: DocShapeFormatChange, bools: (id: number) => number): ArtEdits {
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
	const art = change.wordArt;
	if (art !== undefined) {
		if (art === null || typeof art !== 'object' || Object.keys(art).some((key) => !['text', 'font', 'bold', 'italic'].includes(key))) refuse('invalid-formatting');
		if (art.text !== undefined) {
			const text = plain(art.text).replaceAll(/\r\n?|\n/gu, '\r\n');
			edits.set(0xc0, text.trim() ? text : refuse('invalid-text'));
		}
		if (art.font !== undefined) edits.set(0xc5, plain(art.font) || refuse('invalid-text'));
		// New WordArt is kerned and fills its shape, as Word's own does.
		if (!(bools(0xff) & 0x4000)) {
			edits.set(0xff, 0xffff5700);
			if (art.font === undefined) edits.set(0xc5, 'Arial');
		}
		if (art.bold !== undefined) bit(0xff, 5, flag(art.bold) === 1);
		if (art.italic !== undefined) bit(0xff, 4, flag(art.italic) === 1);
	}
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
export function editAnchor(old: Uint8Array, change: DocShapeFormatChange): Uint8Array {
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

export function checkChange(change: DocShapeFormatChange): void {
	if (change === null || typeof change !== 'object') refuse('invalid-formatting');
	for (const [key, value] of Object.entries(change)) if (!KEYS.has(key) && value !== undefined) refuse('invalid-formatting');
}

/** The type, properties and client records of a new shape: anchored in the text, or a member of a group. */
export function newShapeNode(spid: number, type: number, edits: ArtEdits, place: { anchor: number } | { child: Uint8Array }, textId: number, picture = 0, newer: ArtEdits = new Map()): ArtNode {
	const at = (t: number, data: Uint8Array): ArtNode => ({ ver: 0, inst: 0, type: t, data });
	const own = new Map([...edits, ...(textId ? [[TEXT_ID, textId] as const] : []), ...(picture ? [[PIB, { blip: picture }] as const] : [])]);
	const extra = [...newer.values()].some((v) => v !== null) ? [tableNode(ART.tertiaryFopt, propertyTable(newer, undefined, ART.tertiaryFopt))] : [];
	const child = 'child' in place;
	return container(ART.spContainer, [
		{ ver: 2, inst: type, type: ART.fsp, data: concatBytes([u32(spid), u32(child ? 0xa02 : 0xa00)]) }, // has an anchor and a type
		tableNode(ART.fopt, propertyTable(own)),
		...extra,
		child ? at(ART.childAnchor, place.child) : at(ART.clientAnchor, u32(place.anchor)),
		at(ART.clientData, u32(1)),
		...(textId ? [at(ART.clientTextbox, u32(textId))] : []),
	]);
}

/** The anchor of the shape is entry `index` of its table; entries after it move by `by`. */
export function shiftAnchors(drawing: DrawingEditor, host: Host, index: number, by: number, moves: (shape: ArtNode) => boolean = () => true): void {
	for (const shape of drawing.shapes(host.label)) {
		if (!moves(shape)) continue;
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
	const spid = drawing.add(host.label, (id) => newShapeNode(id, shape.type, shape.edits, { anchor: index }, entry * 0x10000, shape.picture, originEdits(shape.change)));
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

export const defined = <T extends object>(value: T): T => Object.fromEntries(Object.entries(value).filter(([, v]) => v !== undefined)) as T;

/** The preset a new shape has, and its text. */
export function shapeKind({ type, text, wordArt }: DocNewShapeOptions): { kind: number; text: string | undefined } {
	if (wordArt !== undefined) {
		if (text !== undefined || typeof wordArt?.text !== 'string') refuse('invalid-formatting');
		return { kind: integer(type ?? 136, 136, 175), text: undefined };
	}
	const chosen = type ?? 'rectangle';
	const kind = typeof chosen === 'number' ? integer(chosen, 1, 202) : (Object.hasOwn(TYPES, chosen) ? TYPES[chosen] : refuse('invalid-formatting'));
	if (kind === TYPES.picture) refuse('invalid-formatting');
	const value = kind === TYPES.textBox || text !== undefined ? editableText(text ?? '') : undefined;
	if (kind === TYPES.line && value !== undefined) refuse('text-in-line');
	return { kind, text: value };
}

/** Add a shape or text box anchored at a position. */
export function addShape(src: EditSource, at: number, options: DocNewShapeOptions): EditOutcome {
	checkChange(options);
	const { kind, text } = shapeKind(options);
	const change = { widthTwips: 2880, heightTwips: 1440, ...defined(options) };
	return insertShape(src, at, { type: kind, change, edits: drawingEdits(change, () => 0), text });
}

/** Keep a picture file in the stream shared by all pictures of the drawing; returns the entry for the store. */
export function storePicture(src: EditSource, file: ReturnType<typeof pictureFile>): { tail: Uint8Array; entry: Uint8Array } {
	const blip = buildBlip(file.data, file.uid);
	return { tail: blip, entry: buildFbse(file.data, file.uid, tailOffset(src.ctx), blip.length) };
}

/** Store a picture for a shape added next. */
export function placePicture(src: EditSource, file: ReturnType<typeof pictureFile>): EditOutcome {
	const { tail, entry } = storePicture(src, file);
	const drawing = new DrawingEditor(src);
	drawing.addToStore(entry);
	// The entry counts the shape added next.
	drawing.countReference(drawing.store.length, -1);
	return { bytes: writeEdit(src, { tail, tables: new Map([[DRAWINGS, drawing.bytes()]]), hasPictures: true }), text: src.ctx.text, moves: [] };
}

/** Add a floating picture anchored at a position. */
export function addFloatingPicture(src: EditSource, at: number, bytes: unknown, options: DocNewFloatingPictureOptions): EditOutcome {
	checkChange(options);
	if ('type' in options || 'text' in options || 'wordArt' in options) refuse('invalid-formatting');
	hostOf(src, at);
	const file = pictureFile(bytes);
	const [widthTwips, heightTwips] = chosenSize(file, options);
	const change = { ...options, widthTwips, heightTwips };
	return chain(src, [
		(s) => placePicture(s, file),
		(s) => insertShape(s, at, { type: TYPES.picture, change, edits: drawingEdits(change, () => 0), text: undefined, picture: new DrawingEditor(s).store.length }),
	]);
}

/** Where the anchor at `cp` is stored. */
export function locate(src: EditSource, cp: number, spid: number) {
	const host = hostOf(src, cp);
	const anchors = readPlc(src, host.anchors, SPA_SIZE);
	const local = cp - src.ctx.extents[storyAt(src, cp, cp)].start;
	const index = anchors.cps.findIndex((at, i) => i < anchors.data.length && at === local && view(anchors.data[i]!).getUint32(0, true) === spid);
	if (index < 0) return refuse('stale-shape');
	const drawing = new DrawingEditor(src);
	return { host, anchors, index, drawing, entry: drawing.find(spid) ?? refuse('invalid-drawing') };
}

const readBool = (node: ArtNode) => (id: number): number => {
	const table = childOf(node, ART.fopt);
	for (let i = 0; table && i < table.inst && i * 6 + 6 <= table.data.length; i++) {
		if ((view(table.data).getUint16(i * 6, true) & 0x3fff) === id) return view(table.data).getUint32(i * 6 + 2, true);
	}
	return 0;
};

const LOOKS = ['fillColor', 'fillOpacity', 'lineColor', 'lineWidthPt'] as const;

/** Change the drawing properties of a shape or group. Colours and lines of a group are those of its members. */
export function lookEdits(node: ArtNode, change: DocShapeFormatChange): void {
	let own = change;
	if (node.type !== ART.spContainer) {
		if (change.wordArt !== undefined) refuse('shape-group');
		const looks = Object.fromEntries(LOOKS.flatMap((key) => (change[key] === undefined ? [] : [[key, change[key]]]))) as DocShapeFormatChange;
		if (Object.keys(looks).length) for (const member of node.children!.slice(1)) lookEdits(member, looks);
		own = { ...change, ...Object.fromEntries(LOOKS.map((key) => [key, undefined])) };
	}
	const target = headOf(node);
	if (own.wordArt !== undefined && !(readBool(target)(0xff) & 0x4000)) refuse('not-word-art');
	const edits = drawingEdits(own, readBool(target));
	if (edits.size) editTable(target, ART.fopt, edits, true);
	const stale = new Map<number, null>();
	// Alignments and relative sizes, and the copy of the shape newer versions keep, would override the change.
	if ([own.leftTwips, own.topTwips, own.relativeX, own.relativeY].some((v) => v !== undefined)) for (const id of [0x38f, 0x391]) stale.set(id, null);
	const origins = originEdits(own);
	for (const id of origins.keys()) stale.set(id, null);
	if (own.widthTwips !== undefined || own.heightTwips !== undefined) for (const id of [0x7c0, 0x7c1, 0x7c4, 0x7c5]) stale.set(id, null);
	if (Object.values(change).some((v) => v !== undefined)) stale.set(0x3a9, null);
	for (const type of [ART.fopt, ART.secondaryFopt, ART.tertiaryFopt]) editTable(target, type, stale, false);
	if (origins.size) editTable(target, ART.tertiaryFopt, origins, true);
	// The flag may also be in the table newer versions add.
	if (own.behindText !== undefined && hasProperty(target, ART.tertiaryFopt, 0x3bf)) {
		editTable(target, ART.tertiaryFopt, new Map([[0x3bf, behindBits(target, own.behindText)]]), false);
	}
}

/** Change the place, size or look of a shape. The members of a group are scaled with it. */
export function formatShape(src: EditSource, cp: number, spid: number, change: DocShapeFormatChange): EditOutcome {
	checkChange(change);
	if ('type' in change || 'text' in change) refuse('invalid-formatting');
	const { host, anchors, index, drawing, entry } = locate(src, cp, spid);
	lookEdits(entry.node, change);
	anchors.data[index] = editAnchor(anchors.data[index]!, change);
	return { bytes: writeEdit(src, { tables: new Map([[host.anchors, writePlc(anchors)], [DRAWINGS, drawing.bytes()]]) }), text: src.ctx.text, moves: [] };
}

const hasProperty = (node: ArtNode, type: number, id: number) => propertyValue(node, type, id) !== undefined;
const behindBits = (node: ArtNode, on: boolean) => ((propertyValue(node, ART.tertiaryFopt, 0x3bf)! & ~0x20) | (on ? 0x20 : 0) | 0x200000) >>> 0;

/** Show another stored image in a picture of the drawing. */
export function showPicture(src: EditSource, drawing: DrawingEditor, node: ArtNode, file: ReturnType<typeof pictureFile>): EditOutcome {
	const old = node.type === ART.spContainer ? propertyValue(node, ART.fopt, PIB) : undefined;
	if (old === undefined) return refuse('not-a-picture');
	const { tail, entry } = storePicture(src, file);
	drawing.countReference(old, -1);
	const picture = drawing.addToStore(entry);
	editTable(node, ART.fopt, new Map<number, { blip: number } | null>([[PIB, { blip: picture }], [0x105, null], [0x106, null], [0x3a9, null]]), true);
	editTable(node, ART.tertiaryFopt, new Map([[0x3a9, null]]), false);
	return { bytes: writeEdit(src, { tail, tables: new Map([[DRAWINGS, drawing.bytes()]]), hasPictures: true }), text: src.ctx.text, moves: [] };
}

/** Show another image in a floating picture. */
export function replaceFloatingPicture(src: EditSource, cp: number, spid: number, bytes: unknown): EditOutcome {
	const file = pictureFile(bytes);
	const { drawing, entry } = locate(src, cp, spid);
	return showPicture(src, drawing, entry.node, file);
}

/** Take a shape or group out of the drawing with its use of pictures; returns the shapes in it. */
export function takeOut(drawing: DrawingEditor, entry: ShapeEntry): ArtNode[] {
	const inside: ArtNode[] = [];
	const walk = (node: ArtNode) => {
		if (node.type === ART.spContainer) inside.push(node);
		node.children?.forEach(walk);
	};
	walk(entry.node);
	for (const node of inside) {
		const picture = propertyValue(node, ART.fopt, PIB);
		if (picture) drawing.countReference(picture, -1);
	}
	drawing.remove(entry);
	return inside;
}

/** Delete a shape with its anchor and text. Text that other linked boxes show stays with them. */
export function removeShape(src: EditSource, cp: number, spid: number): EditOutcome {
	const { host, anchors, index, drawing, entry } = locate(src, cp, spid);
	const texts = releaseTexts(src, host, drawing, takeOut(drawing, entry));
	shiftAnchors(drawing, host, index + 1, -1);
	anchors.cps.splice(index, 1);
	anchors.data.splice(index, 1);
	const tables: TableUpdates = new Map([
		[host.anchors, anchors.data.length ? writePlc({ ...anchors, cps: anchors.cps.map((at, i) => (i >= index ? at - 1 : at)) }) : null],
		[DRAWINGS, drawing.bytes()],
		...texts.tables,
	]);
	const outcome = chain(src, [(s) => replaceText(s, cp, cp + 1, '', { dropReferences: true, tables }), ...texts.steps]);
	return { ...outcome, items: { shapes: -1, textboxes: -texts.gone } };
}
