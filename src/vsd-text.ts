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

const TEXT = 0x0e;
const CHARACTER_LIST = 0x69;
const PARAGRAPH_LIST = 0x6a;
const TAB_LIST = 0x6b;
const RUN_TYPES = new Map([
	[CHARACTER_LIST, new Set([0x94])],
	[PARAGRAPH_LIST, new Set([0x95])],
	[TAB_LIST, new Set([0x88, 0x96, 0x97, 0xb5])],
]);
const FIELD_CHARACTER = '\ufffc';

/** Reject text Visio cannot hold: controls other than tab and line feed, U+FFFD and lone
 * surrogates. Stored text always ends with the line feed of its last paragraph. */
export function validateVsdText(text: string): void {
	if (/[\u0000-\u0008\u000b-\u001f\ufffd]/u.test(text) || /\p{Surrogate}/u.test(text)) {
		throw new VsdError('invalid-text-character');
	}
	if (!text.endsWith('\n')) throw new VsdError('missing-text-terminator');
}

function countFields(text: string): number {
	return text.split(FIELD_CHARACTER).length - 1;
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

/** Splices that store `text` in a shape's text record and move its formatting runs. */
export function editVsdText(shape: VsdShapeData, text: string): VsdSplice[] {
	validateVsdText(text);
	const before = shape.text;
	const record = shape.textRecord;
	if (before === undefined || !record) throw new VsdError('missing-explicit-shape-text');
	// Fields fill U+FFFC positions in order, so their number and order must not change.
	if (countFields(before) !== countFields(text)) throw new VsdError('text-field-count');
	const bytes = record.block.bytes;
	const chunks = readVsdChunks(bytes);
	const textIndex = chunks.findIndex((chunk) => chunk.start === record.offset);
	const textChunk = chunks[textIndex];
	if (textChunk?.type !== TEXT) throw new VsdError('text-record');
	let shapeIndex = textIndex;
	while (shapeIndex >= 0 && chunks[shapeIndex]!.level >= textChunk.level) shapeIndex--;
	const owned = shapeIndex < 0 ? chunks : vsdDescendants(chunks, shapeIndex);
	const change = changedRange(before, text);
	const data = new Uint8Array(8 + text.length * 2);
	data.set(bytes.subarray(textChunk.start, textChunk.start + 8));
	const view = dataView(data);
	for (let i = 0; i < text.length; i++) view.setUint16(8 + i * 2, text.charCodeAt(i), true);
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
