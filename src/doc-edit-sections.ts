/**
 * Insert and delete section breaks. A section is an entry in PlcfSed with its
 * own properties, plus six header and footer slots ([MS-DOC] 2.8.22, 2.8.26,
 * 2.9.246). The header document is created with its first header.
 *
 * @module doc-edit-sections
 */
import { removeBookmarks } from './doc-edit-bookmarks.js';
import type { CpEdit, TableUpdates } from './doc-edit-cp.js';
import { refuse } from './doc-edit-error.js';
import { closingParagraph, documentLength } from './doc-edit-notes.js';
import { depth, neighbourFormatting, sliceRuns, storyAt, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { EMPTY, joinBlocks, writeParts } from './doc-edit-parts.js';
import type { Part } from './doc-edit-parts.js';
import { concatBytes, inheritablePapx, prl, withTableMembership } from './doc-edit-prl.js';
import { paragraphAt, paragraphIndexAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditParagraph, EditSource } from './doc-edit-source.js';
import type { DocFormatParagraph } from './doc-formatting.js';
import { removeShape } from './doc-edit-shapes.js';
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
 * and takes over that page setup. As in Word, the next section also gets all
 * headers and footers of this one if it has none of its own; if it has any, even
 * an empty one that is not linked, those of this section go, with their drawings.
 * With `join` text before the break runs on into the next section, as in Word.
 */
export function deleteSectionBreak(src: EditSource, index: number, join = false): EditOutcome {
	const { sections } = src.structure;
	const section = sections[index] ?? refuse('stale-section');
	if (index === sections.length - 1) refuse('last-section');
	const mark = section.end - 1;
	if (src.ctx.text[mark] !== '\u000c') refuse('invalid-document');
	const outcome = chain(src, [...(ownHeaders(src, index + 1) ? [(s: EditSource) => dropHeaders(s, index)] : []), (s) => {
		const table = sectionTable(s);
		const p = paragraphAt(s, mark);
		const block = readBlock(s, p.cpStart, p.cpEnd);
		const empty = block.text.length === 1, next = join && !empty ? s.paragraphs[paragraphIndexAt(s, mark) + 1] : undefined;
		// Text before the break stays a paragraph of its own.
		const part: Part = next && depth(next) === depth(p) ? joined(s, p, next) : empty
			? { from: p.cpStart, to: p.cpEnd, block: EMPTY, change: { at: mark, removed: 1, inserted: 0, before: false } }
			: { from: p.cpStart, to: p.cpEnd, block: { ...block, text: `${block.text.slice(0, -1)}\r` }, change: { at: mark, removed: 1, inserted: 1, before: false } };
		const moved = 1 - part.change!.inserted;
		const tables: TableUpdates = new Map([[SECTIONS, plcBytes(
			[...table.cps.slice(0, index + 1), ...table.cps.slice(index + 2).map((cp) => cp - moved)],
			[...table.data.slice(0, index), ...table.data.slice(index + 1)],
		)]]);
		const headers = headerStarts(s);
		if (headers) {
			// One of the two sections has no header text now: its six starts go.
			const first = SEPARATORS + SLOTS * index;
			const gone = headers[first] === headers[first + SLOTS] ? first : first + SLOTS;
			tables.set(HEADERS, headerTable([...headers.slice(0, gone), ...headers.slice(gone + SLOTS)]));
		}
		return writeParts(s, [part], tables);
	}]);
	return { ...outcome, items: { ...outcome.items, sections: -1, headersFooters: headerStarts(src) ? -SLOTS : 0 } };
}

/** Two paragraphs as one, which keeps the format of the first, as in Word. */
function joined(src: EditSource, p: DocFormatParagraph, next: DocFormatParagraph): Part {
	const block = readBlock(src, p.cpStart, next.cpEnd), [first, last] = block.paragraphs.map((x) => x.expanded ?? x) as [EditParagraph, EditParagraph];
	const mark = p.cpEnd - 1 - p.cpStart;
	return { from: p.cpStart, to: next.cpEnd, change: { at: p.cpEnd - 1, removed: 1, inserted: 0, before: false }, block: {
		text: block.text.slice(0, mark) + block.text.slice(mark + 1),
		runs: [...sliceRuns(block.runs, 0, mark), ...sliceRuns(block.runs, mark + 1, block.text.length)],
		paragraphs: [{ length: block.text.length - 1, istd: first.istd, grpprl: withTableMembership(first.grpprl, last.grpprl) }],
	} };
}

/** Text of the headers and footers of a section in the file; undefined when it continues all of those before it. */
function ownHeaders(src: EditSource, index: number): { start: number; end: number } | undefined {
	const headers = headerStarts(src), base = src.ctx.extents.headers.start, first = SEPARATORS + SLOTS * index;
	return headers && headers[first + SLOTS]! > headers[first]! ? { start: base + headers[first]!, end: base + headers[first + SLOTS]! } : undefined;
}

/** Take out the headers and footers of a section with the drawings, bookmarks, pictures and objects in them. */
function dropHeaders(src: EditSource, index: number): EditOutcome {
	const own = ownHeaders(src, index);
	if (!own) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	const within = (cp: number) => cp >= own.start && cp < own.end;
	const outcome = chain(src, [
		(s) => removeBookmarks(s, (b) => within(b.start) && b.end <= own.end),
		...src.objects.floatingShapes.filter((x) => within(x.cp)).reverse().map((x) => (s: EditSource) => removeShape(s, x.cp, x.spid)),
		(s) => clearHeaders(s, index),
	]);
	const pictures = -src.objects.inlinePictures.filter((x) => within(x.cp)).length, oleObjects = -src.objects.oleObjects.filter((x) => within(x.cp)).length;
	return { ...outcome, items: { ...outcome.items, pictures, oleObjects } };
}

/** Empty the header and footer slots of a section, so that it continues those before it. */
function clearHeaders(src: EditSource, index: number): EditOutcome {
	const headers = headerStarts(src), base = src.ctx.extents.headers.start, first = SEPARATORS + SLOTS * index;
	const from = headers?.[first] ?? 0, length = (headers?.[first + SLOTS] ?? 0) - from;
	if (!headers || !length) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	const starts = headers.map((cp, i) => (i <= first ? cp : Math.max(from, cp - length)));
	return writeParts(src, [{ from: base + from, to: base + from + length, block: EMPTY, change: { at: base + from, removed: length, inserted: 0 } }], new Map([[HEADERS, headerTable(starts)]]));
}

/** Give a document its header story: note separators, unless Word is to use its own, and empty slots for every section. */
export function createHeaderStory(src: EditSource, separated = true): EditOutcome {
	const { ctx } = src;
	// Some programs write the table of a story that is not there, with nothing but zeros.
	if (ctx.extents.headers.length || ctx.plc(HEADERS, 0)?.cps.some((cp) => cp !== 0)) return refuse('no-header-story');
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
		items: { headersFooters: SLOTS * src.structure.sections.length - src.structure.headersFooters.length },
	};
}
