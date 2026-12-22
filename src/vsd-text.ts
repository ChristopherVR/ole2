/** Text edits of any length for binary Visio v11 shapes, with formatting runs kept in step. */
import {
	dataView,
	readVsdChunks,
	readVsdListIds,
	removeVsdChunk,
	replaceVsdChunkData,
	replaceVsdListIds,
	vsdDescendants,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import { VsdError, type VsdShapeData } from './vsd-reader.js';
import { vsdChunk } from './vsd-records.js';
import { VsdSheet } from './vsd-sheet.js';

const TEXT = 0x0e;
const CHARACTER_LIST = 0x69;
const PARAGRAPH_LIST = 0x6a;
const TAB_LIST = 0x6b;
const RUN_TYPES = new Map([
	[CHARACTER_LIST, new Set([0x94])],
	[PARAGRAPH_LIST, new Set([0x95])],
	[TAB_LIST, new Set([0x88, 0x96, 0x97, 0xb5])],
]);
/** Stands for a field in stored text. */
export const VSD_FIELD_CHARACTER = '\ufffc';

/** Reject text Visio cannot hold: controls other than tab and line feed, U+FFFD and lone
 * surrogates. Stored text ends with the line feed of its last paragraph, unless it is empty. */
export function validateVsdText(text: string): void {
	if (/[\u0000-\u0008\u000b-\u001f\ufffd]/u.test(text) || /\p{Surrogate}/u.test(text)) {
		throw new VsdError('invalid-text-character');
	}
	if (text && !text.endsWith('\n')) throw new VsdError('missing-text-terminator');
}

function countFields(text: string): number {
	return text.split(VSD_FIELD_CHARACTER).length - 1;
}

/** Offset, removed length and inserted length of the smallest edit between two texts. */
function changedRange(before: string, after: string): [number, number, number] {
	const limit = Math.min(before.length, after.length);
	let start = 0;
	while (start < limit && before[start] === after[start]) start++;
	let tail = 0;
	while (tail < limit - start && before.at(-1 - tail) === after.at(-1 - tail)) tail++;
	return [start, before.length - start - tail, after.length - start - tail];
}

/** Move run ends across one text change. Inserted text joins the run of the character it
 * replaces, or the run before a pure insertion. */
function shiftRunEnds(
	ends: readonly number[],
	[start, removed, inserted]: [number, number, number],
): number[] {
	const anchor = removed ? start : Math.max(0, start - 1);
	let previous = 0;
	return ends.map((end) => {
		const owns = anchor >= previous && anchor < end;
		previous = end;
		if (end <= start && !owns) return end;
		const kept = end >= start + removed ? end - removed : Math.min(end, start);
		return end > start || owns ? kept + inserted : kept;
	});
}

/** Paragraph runs may only end at a paragraph end; a run cut short grows to the next one. */
function alignToParagraphs(ends: readonly number[], text: string): number[] {
	return ends.map((end) => {
		if (end === 0 || end >= text.length || text[end - 1] === '\n') return end;
		return text.indexOf('\n', end) + 1;
	});
}

/** Text without characters keeps the format of its start, in one run that covers all there is. */
function emptyRuns(bytes: Uint8Array, list: VsdChunk, runs: readonly VsdChunk[]): VsdSplice[] {
	const [first, ...rest] = runs;
	return [
		{ offset: first!.start, remove: 4, insert: new Uint8Array(4) },
		...rest.map(removeVsdChunk),
		...(rest.length ? [replaceVsdListIds(bytes, list, [first!.id])] : []),
	];
}

function runSplices(
	bytes: Uint8Array,
	list: VsdChunk,
	runs: readonly VsdChunk[],
	before: string,
	after: string,
	change: [number, number, number],
): VsdSplice[] {
	const view = dataView(bytes);
	const order = readVsdListIds(bytes, list).ids;
	const byId = new Map(runs.map((run) => [run.id, run]));
	if (byId.size !== runs.length || order.length !== runs.length) {
		throw new VsdError('text-run-order');
	}
	const ordered = order.map((id) => {
		const run = byId.get(id);
		if (!run || run.length < 4) throw new VsdError('text-run-order');
		return run;
	});
	if (!after || !before) return emptyRuns(bytes, list, ordered);
	const counts = ordered.map((run) => view.getUint32(run.start, true));
	// A final count of zero covers the rest of the text and needs no change.
	const open = counts.at(-1) === 0;
	let total = 0;
	const ends = counts.map((count, index) => {
		if (!count && index < counts.length - 1) throw new VsdError('text-run-count');
		total = count ? total + count : before.length;
		return total;
	});
	if (total !== before.length) throw new VsdError('text-run-count');
	let next = shiftRunEnds(ends, change);
	if (list.type === PARAGRAPH_LIST) next = alignToParagraphs(next, after);
	const splices: VsdSplice[] = [];
	const kept: number[] = [];
	let previous = 0;
	ordered.forEach((run, index) => {
		const count = next[index]! - previous;
		previous = next[index]!;
		if (count <= 0) {
			splices.push(removeVsdChunk(run));
			return;
		}
		kept.push(run.id);
		const stored = open && index === ordered.length - 1 ? 0 : count;
		if (stored === counts[index]) return;
		const insert = new Uint8Array(4);
		dataView(insert).setUint32(0, stored, true);
		splices.push({ offset: run.start, remove: 4, insert });
	});
	if (kept.length !== order.length) splices.push(replaceVsdListIds(bytes, list, kept));
	return splices;
}

function textData(text: string, head?: Uint8Array): Uint8Array {
	const data = new Uint8Array(8 + text.length * 2);
	if (head) data.set(head);
	const view = dataView(data);
	for (let i = 0; i < text.length; i++) view.setUint16(8 + i * 2, text.charCodeAt(i), true);
	return data;
}

/** Give a shape its first text, which is a new record behind its other content. */
function addText(shape: VsdShapeData, text: string): VsdSplice[] {
	const { headerRecord } = shape;
	if (!headerRecord || shape.kind === 'guide') throw new VsdError('missing-explicit-shape-text');
	const { bytes } = headerRecord.block;
	const sheet = new VsdSheet(shape);
	const { header } = sheet;
	return [
		replaceVsdListIds(bytes, header, readVsdListIds(bytes, header).ids, header.list + 1),
		{
			offset: sheet.chunks.at(-1)?.end ?? header.end,
			remove: 0,
			insert: vsdChunk(TEXT, header.list, header.level + 1, textData(text)),
		},
	];
}

/** Splices that store `text` in a shape's text record and move its formatting runs. */
export function editVsdText(
	shape: VsdShapeData,
	text: string,
	/** Set when the caller takes care of the shape's fields. */
	options: { readonly fields?: boolean } = {},
): VsdSplice[] {
	validateVsdText(text);
	const before = shape.text ?? '';
	const record = shape.textRecord;
	// Fields fill U+FFFC positions in order, so their number and order must not change.
	if (!options.fields && countFields(before) !== countFields(text)) {
		throw new VsdError('text-field-count');
	}
	if (shape.text === undefined || !record) return addText(shape, text);
	const bytes = record.block.bytes;
	const chunks = readVsdChunks(bytes);
	const textIndex = chunks.findIndex((chunk) => chunk.start === record.offset);
	const textChunk = chunks[textIndex];
	if (textChunk?.type !== TEXT) throw new VsdError('text-record');
	let shapeIndex = textIndex;
	while (shapeIndex >= 0 && chunks[shapeIndex]!.level >= textChunk.level) shapeIndex--;
	const owned = shapeIndex < 0 ? chunks : vsdDescendants(chunks, shapeIndex);
	const change = changedRange(before, text);
	const data = textData(text, bytes.subarray(textChunk.start, textChunk.start + 8));
	const splices = [replaceVsdChunkData(bytes, textChunk, data)];
	owned.forEach((list, index) => {
		const types = RUN_TYPES.get(list.type);
		if (!types || list.level !== textChunk.level) return;
		const runs = vsdDescendants(owned, index);
		if (!runs.length) return;
		if (runs.some((run) => !types.has(run.type))) throw new VsdError('text-run-type');
		splices.push(...runSplices(bytes, list, runs, before, text, change));
	});
	return splices;
}
