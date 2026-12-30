/**
 * Insert and delete section breaks. A section is an entry in PlcfSed with its
 * own properties, plus six header and footer slots ([MS-DOC] 2.8.22, 2.8.26,
 * 2.9.246). The header document is created with its first header.
 *
 * @module doc-edit-sections
 */
import type { CpEdit, FieldMark, TableUpdates } from './doc-edit-cp.js';
import { refuse } from './doc-edit-error.js';
import { closingParagraph, documentLength } from './doc-edit-notes.js';
import { neighbourFormatting, sliceRuns, storyAt, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { EMPTY, joinBlocks, writeParts } from './doc-edit-parts.js';
import type { Part } from './doc-edit-parts.js';
import { concatBytes, inheritablePapx, prl } from './doc-edit-prl.js';
import { paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';

export const SECTIONS = 6;
export const HEADERS = 11;
/** A copy of PlcfSed some files carry; its layout is not documented. */
const OLD_SECTIONS = 54;
/** Note separator stories, and slots per section. */
export const SEPARATORS = 6;
export const SLOTS = 6;
const SED_SIZE = 12;
const NO_BYTES = new Uint8Array(0);

interface Plc {
	cps: number[];
	data: Uint8Array[];
}

export function sectionTable(src: EditSource): Plc {
	const { ctx } = src;
	const plc = ctx.plc(SECTIONS, SED_SIZE) ?? refuse('no-sections');
	if (ctx.pair(OLD_SECTIONS).lcb) refuse(`unknown-table-${OLD_SECTIONS}`);
	return { cps: plc.cps.slice(), data: plc.cps.slice(1).map((_, i) => ctx.table.slice(plc.dataAt(i), plc.dataAt(i) + SED_SIZE)) };
}

export function plcBytes(cps: readonly number[], data: readonly Uint8Array[] = []): Uint8Array {
	const out = new Uint8Array(cps.length * 4);
	cps.forEach((cp, i) => new DataView(out.buffer).setInt32(i * 4, cp, true));
	return concatBytes([out, ...data]);
}

/** Header story starts: the separators, then six slots per section, then the end of the last one. */
export function headerStarts(src: EditSource): number[] | undefined {
	const plc = src.ctx.plc(HEADERS, 0);
	if (!plc) return undefined;
	const count = SEPARATORS + SLOTS * src.structure.sections.length + 1;
	return plc.cps.length > count ? plc.cps.slice(0, count) : refuse(`invalid-table-${HEADERS}`);
}

export const headerTable = (starts: readonly number[]) => plcBytes([...starts, starts.at(-1)! + 3]);

/** End a section at main-story CP `at`; the text after it stays in a section with the same page setup. */
export function insertSectionBreak(src: EditSource, at: number): EditOutcome {
	if (storyAt(src, at, at) !== 'main') refuse('section-outside-main-text');
	const p = paragraphAt(src, at);
	if (tableRole(p) !== 'none' || p.props.inTable) refuse('section-in-table');
	if (src.fields.some((f) => at > f.cpBegin && at <= f.cpEnd)) refuse('field-structure');
	const block = readBlock(src, p.cpStart, p.cpEnd);
	const from = at - p.cpStart;
	const [own] = block.paragraphs;
	const full = own!.expanded ?? own!;
	const next: EditBlock = {
		text: `${block.text.slice(0, from)}\u000c${block.text.slice(from)}`,
		runs: [...sliceRuns(block.runs, 0, from), { length: 1, grpprl: neighbourFormatting(block, from, from) }, ...sliceRuns(block.runs, from, block.text.length)],
		paragraphs: [{ length: from + 1, istd: full.istd, grpprl: inheritablePapx(full.grpprl) }, { ...own!, length: block.text.length - from }],
	};
	const tables = splitSection(src, at, at + 1, 1);
	const outcome = writeParts(src, [{ from: p.cpStart, to: p.cpEnd, block: next, change: { at, removed: 0, inserted: 1 } }], tables);
	return { ...outcome, items: { sections: 1, headersFooters: tables.has(HEADERS) ? SLOTS : 0 } };
}

/** Turn the paragraph mark at `mark` into a section break. The index of columns inside a field needs one at either end. */
export function markSectionBreak(src: EditSource, mark: number): EditOutcome {
	const p = paragraphAt(src, mark);
	if (src.ctx.text[mark] !== '\r' || p.cpEnd - 1 !== mark || p.props.inTable || storyAt(src, mark, mark + 1) !== 'main') return refuse('invalid-range');
	const block = readBlock(src, p.cpStart, p.cpEnd);
	const tables = splitSection(src, mark, mark + 1, 0);
	const next = { ...block, text: `${block.text.slice(0, -1)}\u000c` };
	const outcome = writeParts(src, [{ from: p.cpStart, to: p.cpEnd, block: next, change: { at: mark, removed: 1, inserted: 1, before: false } }], tables);
	return { ...outcome, items: { sections: 1, headersFooters: tables.has(HEADERS) ? SLOTS : 0 } };
}

/** Tables with a second section that begins at `start`, in the section `at` is in; what follows moves by `moved`. */
function splitSection(src: EditSource, at: number, start: number, moved: number): Map<number, Uint8Array> {
	const table = sectionTable(src);
	const index = src.structure.sections.findIndex((s) => at >= s.start && at < s.end);
	if (index < 0) refuse('no-sections');
	const tables = new Map([[SECTIONS, plcBytes(
		[...table.cps.slice(0, index + 1), start, ...table.cps.slice(index + 1).map((cp) => cp + moved)],
		[...table.data.slice(0, index + 1), ...table.data.slice(index)],
	)]]);
	const headers = headerStarts(src);
	if (headers) {
		// Empty slots: the new section continues the headers of the one before.
		const end = SEPARATORS + SLOTS * (index + 1);
		tables.set(HEADERS, headerTable([...headers.slice(0, end), ...Array.from({ length: SLOTS }, () => headers[end]!), ...headers.slice(end)]));
	}
	return tables;
}

/**
 * Remove the break that ends section `index`: its text joins the next section
 * and takes over that page setup. A header the next section lacks is kept.
 */
export function deleteSectionBreak(src: EditSource, index: number): EditOutcome {
	const { sections } = src.structure;
	const section = sections[index] ?? refuse('stale-section');
	if (index === sections.length - 1) refuse('last-section');
	const mark = section.end - 1;
	if (src.ctx.text[mark] !== '\u000c') refuse('invalid-document');
	const outcome = chain(src, [(s) => mergeHeaders(s, index), (s) => {
		const table = sectionTable(s);
		const p = paragraphAt(s, mark);
		const block = readBlock(s, p.cpStart, p.cpEnd);
		const empty = block.text.length === 1;
		// Text before the break stays a paragraph of its own.
		const part: Part = empty
			? { from: p.cpStart, to: p.cpEnd, block: EMPTY, change: { at: mark, removed: 1, inserted: 0, before: false } }
			: { from: p.cpStart, to: p.cpEnd, block: { ...block, text: `${block.text.slice(0, -1)}\r` }, change: { at: mark, removed: 1, inserted: 1, before: false } };
		const moved = empty ? 1 : 0;
		const tables: TableUpdates = new Map([[SECTIONS, plcBytes(
			[...table.cps.slice(0, index + 1), ...table.cps.slice(index + 2).map((cp) => cp - moved)],
			[...table.data.slice(0, index), ...table.data.slice(index + 1)],
		)]]);
		const headers = headerStarts(s);
		if (headers) {
			const first = SEPARATORS + SLOTS * index;
			const cut = headers.slice(first, first + 2 * SLOTS + 1);
			// One of each pair is empty now, and those with text are in slot order.
			const filled = Array.from({ length: SLOTS }, (_, j) => (cut[j + 1]! > cut[j]! ? cut[j + 1]! - cut[j]! : cut[SLOTS + j + 1]! - cut[SLOTS + j]!));
			let at = cut[0]!;
			const starts = filled.map((length) => {
				const start = at;
				at += length;
				return start;
			});
			tables.set(HEADERS, headerTable([...headers.slice(0, first), ...starts, ...headers.slice(first + 2 * SLOTS)]));
		}
		return writeParts(s, [part], tables);
	}]);
	return { ...outcome, items: { sections: -1, headersFooters: headerStarts(src) ? -SLOTS : 0 } };
}

/** Empty the header and footer slots of a section, so that it continues those before it. */
export function clearHeaders(src: EditSource, index: number): EditOutcome {
	const headers = headerStarts(src), base = src.ctx.extents.headers.start, first = SEPARATORS + SLOTS * index;
	const from = headers?.[first] ?? 0, length = (headers?.[first + SLOTS] ?? 0) - from;
	if (!headers || !length) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	const starts = headers.map((cp, i) => (i <= first ? cp : Math.max(from, cp - length)));
	return writeParts(src, [{ from: base + from, to: base + from + length, block: EMPTY, change: { at: base + from, removed: length, inserted: 0 } }], new Map([[HEADERS, headerTable(starts)]]));
}

/** Leave at most one of each pair of slots of sections `index` and `index + 1` with text, in slot order. */
function mergeHeaders(src: EditSource, index: number): EditOutcome {
	const headers = headerStarts(src);
	const unchanged: EditOutcome = { bytes: src.bytes, text: src.ctx.text, moves: [] };
	if (!headers) return unchanged;
	const base = src.ctx.extents.headers.start;
	const first = SEPARATORS + SLOTS * index;
	const slot = (i: number) => ({ start: base + headers[i]!, end: base + headers[i + 1]!, filled: headers[i + 1]! > headers[i]! });
	const own = Array.from({ length: SLOTS }, (_, j) => slot(first + j));
	const next = Array.from({ length: SLOTS }, (_, j) => slot(first + SLOTS + j));
	const lastKept = own.reduce((n, s, j) => (s.filled && !next[j]!.filled ? j : n), -1);
	const firstNext = next.findIndex((s) => s.filled);
	const move = firstNext >= 0 && lastKept > firstNext;
	const parts: Part[] = [];
	const starts = headers.slice();
	const resize = (i: number, by: number) => {
		for (let k = i + 1; k < starts.length; k++) starts[k]! += by;
	};
	const added: Part[] = [];
	own.forEach((s, j) => {
		if (!s.filled) return;
		const kept = !next[j]!.filled;
		if (kept && !move) return;
		const length = s.end - s.start;
		if (kept) {
			// Its text has to follow that of an earlier slot of the next section.
			if (/[\u0001\u0005\u0008]/u.test(src.ctx.text.slice(s.start, s.end)) || src.bookmarks.some((b) => b.cpStart < s.end && b.cpEnd > s.start)) refuse('protected-content');
			const { start } = next[j]!;
			added.push({ from: start, to: start, block: readBlock(src, s.start, s.end), change: { at: start, removed: 0, inserted: length, fieldMarks: fieldMarks(src, s.start, s.end) } });
			resize(first + SLOTS + j, length);
		}
		parts.push({ from: s.start, to: s.end, block: EMPTY, change: { at: s.start, removed: length, inserted: 0 } });
		resize(first + j, -length);
	});
	if (!parts.length) return unchanged;
	return writeParts(src, joinInserts([...parts, ...added]), new Map([[HEADERS, headerTable(starts)]]));
}

/** Insertions at the same position become one part. */
function joinInserts(parts: readonly Part[]): Part[] {
	const out: Part[] = [];
	for (const p of parts) {
		const last = out.at(-1);
		if (!last || last.from !== p.from || last.to !== p.to || p.to !== p.from) {
			out.push(p);
			continue;
		}
		const before = last.change!;
		out[out.length - 1] = {
			...last, block: joinBlocks([last.block, p.block]),
			change: {
				...before, inserted: before.inserted + p.change!.inserted,
				fieldMarks: [...(before.fieldMarks ?? []), ...(p.change!.fieldMarks ?? []).map((m) => ({ ...m, offset: m.offset + before.inserted }))],
			},
		};
	}
	return out;
}

function fieldMarks(src: EditSource, start: number, end: number): FieldMark[] {
	return src.fields.filter((f) => f.cpBegin >= start && f.cpEnd < end).flatMap((f) => [
		{ offset: f.cpBegin - start, ch: 0x13, value: f.flt },
		...(f.cpSeparator === undefined ? [] : [{ offset: f.cpSeparator - start, ch: 0x14, value: 0xff }]),
		{ offset: f.cpEnd - start, ch: 0x15, value: f.endFlags },
	]).sort((a, b) => a.offset - b.offset);
}

/** Give a document its header story: note separators, unless Word is to use its own, and empty slots for every section. */
export function createHeaderStory(src: EditSource, separated = true): EditOutcome {
	const { ctx } = src;
	if (ctx.extents.headers.length || ctx.pair(HEADERS).lcb) return refuse('no-header-story');
	const special = prl(0x0855, 1);
	const separators = separated ? '\u0003\r\r\u0004\r\r' : '';
	const text = `${separators}${separators}\r`;
	const block: EditBlock = {
		text,
		runs: text.split('').map((c) => ({ length: 1, grpprl: c === '\r' ? NO_BYTES : special })),
		paragraphs: (text.match(/[^\r]*\r/gu) ?? []).map((line) => ({ length: line.length, istd: 0, grpprl: NO_BYTES })),
	};
	const end = separators.length * 2;
	const starts = [...(separated ? [0, 3, 6, 6, 9, 12] : Array.from({ length: SEPARATORS }, () => 0)), ...Array.from({ length: SLOTS * src.structure.sections.length + 1 }, () => end)];
	const at = ctx.extents.headers.start;
	const all = documentLength(src) === ctx.extents.main.length ? joinBlocks([block, closingParagraph(src)]) : block;
	const change: CpEdit = { at, removed: 0, inserted: text.length, story: 'headers', before: true, dirtyStart: at, dirtyEnd: at, skip: new Set([HEADERS]) };
	return {
		bytes: writeEdit(src, { content: { start: at, end: at, block: all }, change, tables: new Map([[HEADERS, headerTable(starts)]]) }),
		text: ctx.text.slice(0, at) + all.text + ctx.text.slice(at),
		moves: [{ at, removed: 0, inserted: all.text.length, gone: new Set(), before: true }],
		items: { headersFooters: SLOTS * src.structure.sections.length },
	};
}
