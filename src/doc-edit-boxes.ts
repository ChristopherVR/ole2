/**
 * The text of floating shapes: text box stories, the tables that divide them,
 * and the text ids shapes carry ([MS-DOC] 2.8.30 to 2.8.32, 2.9.106, 2.9.312).
 * Linked boxes share one text; the low half of the id is the place in the chain.
 *
 * @module doc-edit-boxes
 */
import { propertyTable } from './doc-edit-art.js';
import type { ArtEdits } from './doc-edit-art.js';
import type { FieldMark, TableUpdates } from './doc-edit-cp.js';
import { childOf, DrawingEditor, DRAWINGS } from './doc-edit-drawing.js';
import type { ArtNode } from './doc-edit-drawing.js';
import { refuse } from './doc-edit-error.js';
import { closingParagraph, documentLength } from './doc-edit-notes.js';
import { moveOf, storyAt } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { joinBlocks } from './doc-edit-parts.js';
import { concatBytes } from './doc-edit-prl.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { ART } from './doc-officeart.js';
import type { DocStoryId } from './doc-story.js';

/** Everything that differs between the main text and headers. */
export interface Host {
	readonly label: number;
	readonly anchors: number;
	readonly story: DocStoryId & ('textboxes' | 'headerTextboxes');
	readonly texts: number;
	readonly breaks: number;
	readonly fields: number;
}
export const HOSTS: Readonly<Partial<Record<DocStoryId, Host>>> = {
	main: { label: 0, anchors: 40, story: 'textboxes', texts: 56, breaks: 75, fields: 57 },
	headers: { label: 1, anchors: 41, story: 'headerTextboxes', texts: 58, breaks: 76, fields: 59 },
};

export const SPA_SIZE = 26;
export const FTXBXS_SIZE = 22;
export const TBKD_SIZE = 6;
export const TEXT_ID = 0x80;
/** pictureId: Word keeps the place of the text of a picture here, as in TEXT_ID. */
export const PICTURE_TEXT_ID = 0x10b;
const NEXT_SHAPE = 0x8a;

export const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
export const u32 = (v: number) => Uint8Array.of(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, v >>> 24);
export const u16 = (v: number) => Uint8Array.of(v & 255, (v >>> 8) & 255);

export interface Plc {
	cps: number[];
	data: Uint8Array[];
}

export function readPlc(src: EditSource, index: number, size: number): Plc {
	const plc = src.ctx.plc(index, size);
	if (!plc) return src.ctx.pair(index).lcb ? refuse(`invalid-table-${index}`) : { cps: [], data: [] };
	return { cps: plc.cps.slice(), data: plc.cps.slice(1).map((_, i) => src.ctx.table.slice(plc.dataAt(i), plc.dataAt(i) + size)) };
}

export const writePlc = (plc: Plc): Uint8Array => concatBytes([...plc.cps.map(u32), ...plc.data]);

export const hostOf = (src: EditSource, cp: number): Host => HOSTS[storyAt(src, cp, cp)] ?? refuse('drawing-outside-main-text');

export const tableNode = (type: number, bytes: Uint8Array): ArtNode => ({ ver: 3, inst: (bytes[0]! | (bytes[1]! << 8)) >>> 4, type, data: bytes.slice(8) });

export const properties = (node: ArtNode, type: number) => {
	const table = childOf(node, type);
	return table && { bytes: table.data, rec: { ver: 3, inst: table.inst, type, start: 0, body: 0, end: table.data.length } };
};

/** Change one property table of a shape in place. */
export function editTable(node: ArtNode, type: number, edits: ArtEdits, create: boolean): void {
	const old = properties(node, type);
	if (!old && !create) return;
	const bytes = propertyTable(edits, old, type);
	const next = tableNode(type, bytes);
	const at = node.children!.findIndex((c) => c.type === type);
	if (at >= 0) node.children![at] = next;
	else node.children!.splice(node.children!.map((c) => c.type === ART.fsp || (type !== ART.fopt && c.type === ART.fopt)).lastIndexOf(true) + 1, 0, next);
}

export const propertyValue = (node: ArtNode, type: number, id: number): number | undefined => {
	const table = childOf(node, type);
	for (let i = 0; table && i < table.inst && i * 6 + 6 <= table.data.length; i++) {
		if ((view(table.data).getUint16(i * 6, true) & 0x3fff) === id) return view(table.data).getUint32(i * 6 + 2, true);
	}
	return undefined;
};

export const spidOf = (sp: ArtNode): number => view(childOf(sp, ART.fsp)?.data ?? refuse('invalid-drawing')).getUint32(0, true);
export const textIdOf = (sp: ArtNode): number => propertyValue(sp, ART.fopt, TEXT_ID) ?? 0;

export function setTextId(sp: ArtNode, id: number, next?: number | null): void {
	editTable(sp, ART.fopt, new Map([[TEXT_ID, id], ...(next === undefined ? [] : [[NEXT_SHAPE, next] as const])]), true);
	const client = childOf(sp, ART.clientTextbox);
	if (client?.data.length === 4) client.data = u32(id);
}

/** Shapes that share one text, in order. */
const chainOf = (drawing: DrawingEditor, label: number, story: number): ArtNode[] =>
	drawing.shapes(label).filter((n) => textIdOf(n) >>> 16 === story).sort((a, b) => (textIdOf(a) & 0xffff) - (textIdOf(b) & 0xffff));

/** Give each shape of a chain its place, and record the chain in the text box table. */
function setChain(shapes: readonly ArtNode[], story: number, entry: Uint8Array): void {
	shapes.forEach((sp, i) => setTextId(sp, story * 0x10000 + i, shapes[i + 1] ? spidOf(shapes[i + 1]!) : null));
	view(entry).setUint32(0, shapes.length, true);
	view(entry).setUint32(14, spidOf(shapes[0]!), true);
}

export interface ReleasedTexts {
	/** Set when a chain lost one of its boxes. */
	readonly tables: TableUpdates;
	/** Edits that delete the texts no shape shows any more. */
	readonly steps: ((src: EditSource) => EditOutcome)[];
	readonly gone: number;
}

/**
 * Settle the texts after shapes left the drawing. A text that other boxes of
 * its chain still show stays with them; any other text goes.
 */
export function releaseTexts(src: EditSource, host: Host, drawing: DrawingEditor, removed: readonly ArtNode[], unused: readonly number[] = []): ReleasedTexts {
	const texts = readPlc(src, host.texts, FTXBXS_SIZE);
	const tables: TableUpdates = new Map();
	const gone = [...unused];
	// A picture can own a text that only the table names. Left behind, Word shows it in a new text box.
	const owners = new Set(removed.map(spidOf));
	const named = texts.data.slice(0, -1).flatMap((d, i) => (owners.has(view(d).getUint32(14, true)) && view(d).getUint16(8, true) === 0 ? [i + 1] : []));
	for (const story of new Set([...removed.map((sp) => textIdOf(sp) >>> 16), ...named])) {
		if (!story) continue;
		const rest = chainOf(drawing, host.label, story);
		if (!rest.length) gone.push(story);
		else {
			setChain(rest, story, texts.data[story - 1] ?? refuse('invalid-drawing'));
			tables.set(host.texts, writePlc(texts));
		}
	}
	gone.sort((a, b) => b - a);
	// Pictures keep the place of their text in another property, which other programs use freely.
	const pictures = drawing.shapes(host.label).filter((node) => {
		const place = textIdOf(node) ? 0 : (propertyValue(node, ART.fopt, PICTURE_TEXT_ID) ?? 0) >>> 16;
		const entry = place ? texts.data[place - 1] : undefined;
		return entry !== undefined && view(entry).getUint32(14, true) === spidOf(node);
	});
	for (const story of gone) {
		for (const node of pictures) {
			const id = propertyValue(node, ART.fopt, PICTURE_TEXT_ID)!;
			if (id >>> 16 > story) editTable(node, ART.fopt, new Map([[PICTURE_TEXT_ID, id - 0x10000]]), true);
		}
		for (const node of drawing.shapes(host.label)) {
			const id = textIdOf(node);
			if (id >>> 16 > story) setTextId(node, id - 0x10000);
		}
	}
	const left = texts.data.length - 1 - gone.length;
	return {
		tables, gone: gone.length,
		steps: left === 0 && gone.length ? [(s) => removeBoxStory(s, host)] : gone.map((story) => (s) => removeBoxText(s, host, story - 1)),
	};
}

/** Let the text of one box run on into another, empty one; without `to`, end the text there. */
export function linkTextBoxes(src: EditSource, cp: number, from: number, to: number | undefined): EditOutcome {
	const host = hostOf(src, cp);
	const drawing = new DrawingEditor(src);
	const all = drawing.shapes(host.label);
	const find = (spid: number) => all.find((sp) => spidOf(sp) === spid && textIdOf(sp)) ?? refuse('not-a-text-box');
	const first = find(from);
	const story = textIdOf(first) >>> 16;
	const boxes = chainOf(drawing, host.label, story);
	const at = boxes.indexOf(first);
	const texts = readPlc(src, host.texts, FTXBXS_SIZE);
	const entry = texts.data[story - 1] ?? refuse('invalid-drawing');
	if (to === undefined) {
		const rest = boxes.slice(at + 1);
		if (!rest.length) return refuse('text-box-not-linked');
		// The text stays in the first part; the boxes after it start an empty one.
		return chain(src, [
			(s) => insertBoxText(s, host, spidOf(rest[0]!), ''),
			(s) => {
				const next = readPlc(s, host.texts, FTXBXS_SIZE);
				setChain(boxes.slice(0, at + 1), story, next.data[story - 1]!);
				setChain(rest, next.data.length - 1, next.data.at(-2)!);
				return { bytes: writeEdit(s, { tables: new Map([[host.texts, writePlc(next)], [DRAWINGS, drawing.bytes()]]) }), text: s.ctx.text, moves: [] };
			},
		]);
	}
	const target = find(to);
	const other = textIdOf(target) >>> 16;
	if (at < boxes.length - 1 || other === story || chainOf(drawing, host.label, other).length > 1) refuse('text-box-already-linked');
	const { start } = src.ctx.extents[host.story];
	if (/[^\r]/u.test(src.ctx.text.slice(start + texts.cps[other - 1]!, start + texts.cps[other]!))) refuse('text-box-not-empty');
	setChain([...boxes, target], story, entry);
	const released = releaseTexts(src, host, drawing, [], [other]);
	const outcome = chain(src, [
		(s) => ({ bytes: writeEdit(s, { tables: new Map([[host.texts, writePlc(texts)], [DRAWINGS, drawing.bytes()]]) }), text: s.ctx.text, moves: [] }),
		...released.steps,
	]);
	return { ...outcome, items: { textboxes: -released.gone } };
}

const reusable = concatBytes([u32(0xffffffff), new Uint8Array(6), u32(0xffffffff), new Uint8Array(8)]);

/** Text of one box, shown by shape `spid`. */
function boxText(spid: number, value: string): BoxText {
	const text = `${value}\r\r`, none = new Uint8Array(0);
	return {
		entry: concatBytes([u32(1), new Uint8Array(10), u32(spid), new Uint8Array(4)]),
		block: {
			text,
			runs: [{ length: text.length, grpprl: none }],
			paragraphs: text.split('\r').slice(0, -1).map((line) => ({ length: line.length + 1, istd: 0, grpprl: none })),
		},
	};
}

/** Text of a box with nothing in it. */
export const emptyBox = (spid: number): BoxText => boxText(spid, '');

/** Add text for shape `spid` after the text of the other boxes, creating the story when it is empty. */
export const insertBoxText = (src: EditSource, host: Host, spid: number, value: string): EditOutcome => insertBoxTexts(src, host, [boxText(spid, value)]);

/** Text of one box, or of several linked ones, with its empty last paragraph. */
export interface BoxText {
	/** FTXBXS: the number of boxes and the first of them. */
	readonly entry: Uint8Array;
	readonly block: EditBlock;
	readonly fieldMarks?: readonly FieldMark[];
}

/** Add texts after those of the other boxes, creating the story when it is empty. */
export function insertBoxTexts(src: EditSource, host: Host, items: readonly BoxText[]): EditOutcome {
	const { ctx } = src;
	const extent = ctx.extents[host.story];
	const first = extent.length === 0;
	const texts = readPlc(src, host.texts, FTXBXS_SIZE);
	const breaks = readPlc(src, host.breaks, TBKD_SIZE);
	const count = Math.max(0, texts.data.length - 1);
	const local = first ? 0 : texts.cps[count]!;
	if (!first && (!texts.data.length || local >= extent.length)) refuse(`invalid-table-${host.texts}`);
	const starts: number[] = [], fieldMarks: FieldMark[] = [];
	let length = 0;
	for (const { block, fieldMarks: marks = [] } of items) {
		starts.push(local + length);
		fieldMarks.push(...marks.map((m) => ({ ...m, offset: m.offset + length })));
		length += block.text.length;
	}
	const none = new Uint8Array(0), blocks = items.map((x) => x.block);
	if (first) {
		blocks.push({ text: '\r', runs: [{ length: 1, grpprl: none }], paragraphs: [{ length: 1, istd: 0, grpprl: none }] });
		if (documentLength(src) === ctx.extents.main.length) blocks.push(closingParagraph(src));
	}
	const next: Plc = first ? { cps: [...starts, length, length + 3], data: [...items.map((x) => x.entry), reusable] } : {
		cps: [...texts.cps.slice(0, count), ...starts, ...texts.cps.slice(count).map((cp) => cp + length)],
		data: [...texts.data.slice(0, -1), ...items.map((x) => x.entry), texts.data.at(-1)!],
	};
	const last = breaks.data.length - 1;
	const pages = items.map((_, i) => concatBytes([u16(count + i), new Uint8Array(4)]));
	if (last < 0 && !first) refuse(`invalid-table-${host.breaks}`);
	const nextBreaks: Plc = first ? { cps: next.cps.slice(), data: [...pages, concatBytes([u16(0xffff), new Uint8Array(4)])] } : {
		cps: [...breaks.cps.slice(0, last), ...starts.map((cp) => cp - local + breaks.cps[last]!), ...breaks.cps.slice(last).map((cp) => cp + length)],
		data: [...breaks.data.slice(0, last), ...pages, breaks.data[last]!],
	};
	const at = extent.start + local, block = joinBlocks(blocks);
	const tables: TableUpdates = new Map([[host.texts, writePlc(next)], [host.breaks, writePlc(nextBreaks)]]);
	const change = { at, removed: 0, inserted: length + Number(first), story: host.story, before: true, dirtyStart: at, dirtyEnd: at, skip: new Set(tables.keys()), ...(fieldMarks.length ? { fieldMarks } : {}) };
	return {
		bytes: writeEdit(src, { content: { start: at, end: at, block }, change, tables }),
		text: ctx.text.slice(0, at) + block.text + ctx.text.slice(at),
		moves: [moveOf(src, at, 0, block.text.length, true)],
		items: { textboxes: items.length },
	};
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
	// Free entries are a list that starts in the last one: each names the place of the next.
	texts.data.forEach((entry, i) => {
		const next = view(entry).getInt32(0, true);
		if ((view(entry).getUint16(8, true) & 1 || i === texts.data.length - 1) && next > index) view(entry).setInt32(0, next - 1, true);
	});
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
