/**
 * Field results of several paragraphs, or with formatting, pictures and tables:
 * tables of contents, indexes, included text and references to such content.
 *
 * @module doc-edit-field-content
 */
import type { FieldMark, ReferenceMark, TableUpdates } from './doc-edit-cp.js';
import { checkRemoval, sliceRuns, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import type { StreamChanges } from './doc-edit-parts.js';
import { DocEditRefusal } from './doc-edit-error.js';
import { writeParts } from './doc-edit-parts.js';
import { concatBytes, filterPrls, inheritableChpx, prl } from './doc-edit-prl.js';
import { paragraphAt, readBlock } from './doc-edit-source.js';
import type { EditBlock, EditParagraph, EditRun, EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import type { DocField } from './doc-objects-types.js';
import { unlistedFields } from './doc-unlisted-fields.js';

/** Text with raw formatting and the fields in it. */
export interface RichText {
	text: string;
	runs: EditRun[];
	marks: FieldMark[];
}

/** A result: complete paragraphs, each with its mark at the end of its text, and the text after them. */
export interface FieldContent {
	paragraphs: (RichText & { istd: number; grpprl: Uint8Array; nested?: boolean })[];
	tail: RichText;
	/** The paragraphs say themselves which table they belong to. */
	readonly placed?: boolean;
	/** The first paragraph brings its formatting for the text before the field too. */
	readonly opening?: boolean;
	/** Look of the mark of an empty line before a table. */
	readonly line?: Uint8Array;
	/** Number of pictures, when not every `\u0001` stands for one. */
	readonly pictures?: number;
}

export const NO_FORMAT = new Uint8Array(0);
export const richText = (): RichText => ({ text: '', runs: [], marks: [] });

export function append(to: RichText, text: string, grpprl: Uint8Array = NO_FORMAT): RichText {
	if (!text) return to;
	const last = to.runs.at(-1);
	if (last?.grpprl === grpprl) last.length += text.length;
	else to.runs.push({ length: text.length, grpprl });
	to.text += text;
	return to;
}

export function appendRich(to: RichText, from: RichText): RichText {
	const at = to.text.length;
	let offset = 0;
	for (const r of from.runs) {
		append(to, from.text.slice(offset, offset + r.length), r.grpprl);
		offset += r.length;
	}
	to.marks.push(...from.marks.map((m) => ({ ...m, offset: m.offset + at })));
	return to;
}

const SPECIAL = prl(0x0855, 1);
const HAS_RESULT = 0x80;

/** A field with its result. */
export function appendField(to: RichText, type: number, code: string, result: RichText, look: Uint8Array = NO_FORMAT, flags = 0): RichText {
	const mark = concatBytes([look, SPECIAL]);
	const put = (ch: string, value: number) => {
		to.marks.push({ offset: to.text.length, ch: ch.charCodeAt(0), value });
		append(to, ch, mark);
	};
	put('\u0013', type);
	append(to, ` ${code} `, look);
	put('\u0014', 0xff);
	appendRich(to, result);
	put('\u0015', HAS_RESULT | flags);
	return to;
}

/** One visible character with where it stands. */
export interface VisibleCharacter {
	readonly ch: string;
	readonly cp: number;
	readonly grpprl: Uint8Array;
	/** The character before it in the document is hidden text. */
	readonly afterHidden?: boolean;
}

const DELETED = 0x0800;

/** Fields that show something else than text. */
const SILENT_FIELD = /^\s*(?:SET|ASK)\b/iu;
export const OBJECT_FIELD = /^\s*(?:EMBED|LINK|CONTROL|SHAPE|DDE|DDEAUTO|FORMTEXT|FORMCHECKBOX|FORMDROPDOWN)\b/iu;

/**
 * Characters `[start, end)` shows: results instead of fields, without hidden and deleted text and
 * without the marks of notes, comments and drawings. Paragraph marks are kept. For counting, note marks
 * are too, and embedded objects do no harm.
 */
export function visibleCharacters(src: EditSource, start: number, end: number, { counting = false, hidden: keepHidden = false }: { counting?: boolean; hidden?: boolean } = {}): VisibleCharacter[] {
	const out: VisibleCharacter[] = [];
	const inCode: { from: number; to: number }[] = [];
	for (const f of [...src.fields, ...unlistedFields(src)]) {
		if (f.cpEnd < start || f.cpBegin >= end) continue;
		// SET and ASK only store their result.
		const silent = f.cpBegin < start ? false : SILENT_FIELD.test(f.instruction);
		if (!counting && OBJECT_FIELD.test(f.instruction)) skip('unsupported-content');
		// A range inside an instruction shows that instruction.
		if (f.cpBegin >= start) inCode.push({ from: f.cpBegin, to: silent ? f.cpEnd : f.cpSeparator ?? f.cpEnd });
		inCode.push({ from: f.cpEnd, to: f.cpEnd });
	}
	inCode.sort((a, b) => a.from - b.from);
	let code = 0, until = -1, hidden = false;
	for (let cp = start; cp < end;) {
		const p = paragraphAt(src, cp);
		const block = readBlock(src, p.cpStart, p.cpEnd);
		let run = 0, runEnd = p.cpStart + (block.runs[0]?.length ?? 0), look = 0;
		for (let at = p.cpStart; at < p.cpEnd; at++) {
			while (at >= runEnd) runEnd += block.runs[++run]!.length;
			if (at < cp || at >= end) continue;
			while (code < inCode.length && inCode[code]!.from <= at) until = Math.max(until, inCode[code++]!.to);
			if (at <= until) continue;
			const ch = src.ctx.text[at]!;
			while (look < p.runs.length && p.runs[look]!.cpEnd <= at) look++;
			const mark = at === p.cpEnd - 1;
			const { grpprl } = block.runs[run]!;
			if (!mark && !keepHidden && p.runs[look]?.props.hidden) { hidden = true; continue; }
			if (!mark && filterPrls(grpprl, (op) => op === DELETED).at(-1)) continue;
			if (/[\u0005\u0008]/u.test(ch) || (ch === '\u0002' && !counting)) continue;
			out.push({ ch, cp: at, grpprl, ...(hidden && { afterHidden: true }) });
			hidden = false;
		}
		cp = p.cpEnd;
	}
	return out;
}

/** The character is deleted by a tracked change. */
export function isDeleted(src: EditSource, cp: number): boolean {
	const p = paragraphAt(src, cp);
	return Boolean(filterPrls(sliceRuns(readBlock(src, p.cpStart, p.cpEnd).runs, cp - p.cpStart, cp - p.cpStart + 1)[0]!.grpprl, (op) => op === DELETED).at(-1));
}

/** Copy `[start, end)` for a result elsewhere in the document, with pictures, tables and formatting. */
export function copyContent(src: EditSource, start: number, end: number, into: { inTable: boolean }): FieldContent {
	const content: FieldContent = { paragraphs: [], tail: richText() };
	const paragraphs = src.paragraphs.filter((p) => p.cpStart < end && p.cpEnd > start);
	for (const table of tablesIn(src, start, end)) if (into.inTable || table.start < start || table.end > end) skip('unsupported-content');
	for (const p of paragraphs) {
		const from = Math.max(start, p.cpStart), to = Math.min(end, p.cpEnd), whole = to === p.cpEnd;
		const text = richText();
		for (const { ch, grpprl } of visibleCharacters(src, from, to)) {
			if (/[\u0000\u0002-\u0006\u0008\u000c\u000e-\u001d]/u.test(ch)) skip('unsupported-content');
			append(text, ch, ch === '\u0001' ? grpprl : keepSymbols(grpprl));
		}
		if (!whole) { content.tail = text; continue; }
		// A paragraph whose mark is a section break ends like any other.
		const [own] = readBlock(src, p.cpStart, p.cpEnd).paragraphs;
		const { istd, grpprl } = own!.expanded ?? own!;
		content.paragraphs.push({ ...text, istd, grpprl });
	}
	return content;
}

function tablesIn(src: EditSource, start: number, end: number) {
	return src.structure.tables.map((t) => ({ start: src.ctx.extents[t.story].start + t.start, end: src.ctx.extents[t.story].start + t.end })).filter((t) => t.start < end && t.end > start && !insideCell(src, start, end));
}

/** Part of one cell is ordinary text. */
function insideCell(src: EditSource, start: number, end: number): boolean {
	const marks = src.ctx.text.slice(start, end);
	return !marks.includes('\u0007');
}

const SYMBOL = 0x6a09;
/** Formatting that text takes along; a symbol keeps the character it stands for. */
export const keepSymbols = (grpprl: Uint8Array): Uint8Array => {
	const symbol = filterPrls(grpprl, (op) => op === SYMBOL);
	return symbol.length ? concatBytes([inheritableChpx(grpprl), symbol, SPECIAL]) : inheritableChpx(grpprl);
};

/** Why the present result of a field cannot be thrown away, or undefined. */
export function heldInResult(src: EditSource, start: number, end: number): string | undefined {
	try {
		checkRemoval(src, start, end, true);
		return undefined;
	} catch (error) {
		if (error instanceof DocEditRefusal) return 'result-holds-references';
		throw error;
	}
}

const withoutMark = (r: RichText) => r.text.replace(/[\r\u0007]$/u, '');

/** Formatting of each character, for comparison. */
const looks = (runs: RichText['runs']) => runs.flatMap((r) => Array.from({ length: r.length }, () => r.grpprl.join()));

/** Whether a field already shows this content, by its text and paragraph styles, and by its look when `formatted`. */
export function showsContent(src: EditSource, f: DocField, content: FieldContent, bare: (text: string) => string, formatted = false): boolean {
	if (f.cpSeparator === undefined) return false;
	const lines = [...content.paragraphs.map((p) => ({ text: withoutMark(p), istd: p.istd as number | undefined })), { text: content.tail.text, istd: undefined }];
	const start = f.cpSeparator + 1;
	const own = src.paragraphs.filter((p) => p.cpEnd > start && p.cpStart <= f.cpEnd);
	if (formatted) {
		const wanted = [...content.paragraphs, content.tail].flatMap((p) => looks(p.runs));
		const [first] = own, runs = own.flatMap((p) => readBlock(src, p.cpStart, p.cpEnd).runs);
		const present = first ? looks(sliceRuns(runs, start - first.cpStart, f.cpEnd - first.cpStart)) : [];
		if (present.length !== wanted.length || present.some((x, i) => x !== wanted[i])) return false;
	}
	return own.length === lines.length && own.every((p, i) => {
		const text = src.ctx.text.slice(Math.max(start, p.cpStart), Math.min(f.cpEnd, p.cpEnd)).replace(/[\r\u0007]$/u, '');
		return bare(text) === bare(lines[i]!.text) && (lines[i]!.istd === undefined || lines[i]!.istd === p.style);
	});
}

/** A table stands on a line of its own; in a cell that is so for tables inside it only. */
const needsLine = ({ paragraphs: [first], placed }: FieldContent): boolean =>
	first !== undefined && isTableText(first.grpprl) && (!placed || first.nested === true);

/** Where the content begins once {@link writeContent} has put it into the field. */
export const contentStart = (f: DocField, content: FieldContent): number => (f.cpSeparator ?? f.cpEnd) + 1 + Number(needsLine(content));

/** What the marks in a result need besides the text. */
export interface ContentExtras extends StreamChanges {
	/** Entries for marks, from the beginning of the content. */
	readonly references?: ReadonlyMap<number, readonly ReferenceMark[]> | undefined;
	/** Further tables. `start` is where the content begins, and what follows the result moves by `moved`. */
	readonly tables?: ((start: number, moved: number) => TableUpdates) | undefined;
}

/** Put a result in place of the present one. Paragraphs of the result end in the text; the last one keeps the format it has. */
export function writeContent(src: EditSource, f: DocField, content: FieldContent, extra: ContentExtras = {}): EditOutcome {
	const closed = f.cpSeparator !== undefined;
	const start = closed ? f.cpSeparator + 1 : f.cpEnd, end = closed ? f.cpEnd : f.cpEnd + 1;
	const first = paragraphAt(src, start), last = paragraphAt(src, f.cpEnd);
	const block = readBlock(src, first.cpStart, last.cpEnd);
	const from = start - first.cpStart, to = end - first.cpStart;
	const added = richText();
	const mark = sliceRuns(block.runs, f.cpEnd - first.cpStart, f.cpEnd - first.cpStart + 1)[0]!.grpprl;
	const bracket = (ch: string, value: number) => {
		added.marks.push({ offset: added.text.length, ch: ch.charCodeAt(0), value });
		append(added, ch, mark);
	};
	if (!closed) bracket('\u0014', 0xff);
	const own = block.paragraphs[0]!, opening = own.expanded ?? own;
	const paragraphs: EditParagraph[] = [];
	// New paragraphs in a cell belong to its table too.
	const member = filterPrls(opening.grpprl, (op) => op === 0x2416 || op === 0x6649);
	const placed = (grpprl: Uint8Array) => (member.length && !content.placed ? concatBytes([grpprl, member]) : grpprl);
	// A table cannot begin in the middle of a paragraph. The line before it is what is left when the old result has gone.
	if (needsLine(content)) {
		const last = block.paragraphs.at(-1)!, left = last.expanded ?? last;
		append(added, '\r', content.line);
		paragraphs.push({ length: from + added.text.length, istd: left.istd, grpprl: inCell(left.grpprl) });
	}
	for (const p of content.paragraphs) {
		const before = added.text.length;
		appendRich(added, p);
		const lead = paragraphs.length ? 0 : from + before;
		const ownText = !paragraphs.length && f.cpBegin > first.cpStart && !content.opening;
		paragraphs.push({ length: lead + p.text.length, istd: ownText ? opening.istd : p.istd, grpprl: ownText ? inCell(opening.grpprl) : placed(p.grpprl) });
	}
	const beforeTail = added.text.length;
	appendRich(added, content.tail);
	if (!closed) bracket('\u0015', HAS_RESULT | f.endFlags);
	const rest = block.text.length - to;
	paragraphs.push({ ...block.paragraphs.at(-1)!, length: (paragraphs.length ? added.text.length - beforeTail : from + added.text.length) + rest });
	const next: EditBlock = {
		text: block.text.slice(0, from) + added.text + block.text.slice(to),
		runs: [...sliceRuns(block.runs, 0, from), ...added.runs, ...sliceRuns(block.runs, to, block.text.length)],
		paragraphs,
	};
	const lead = contentStart(f, content) - start, references = extra.references && new Map([...extra.references].map(([table, own]) => [table, own.map((r) => ({ ...r, offset: r.offset + lead }))]));
	const change = { at: start, removed: end - start, inserted: added.text.length, before: false, fieldMarks: added.marks, ...(references?.size ? { references } : {}) };
	const { data, hasPictures } = extra;
	const outcome = writeParts(src, [{ from: first.cpStart, to: last.cpEnd, block: next, change }], extra.tables?.(start + lead, added.text.length - (end - start)), { ...(data ? { data } : {}), ...(hasPictures ? { hasPictures } : {}) });
	const pictures = (content.pictures ?? added.text.split('\u0001').length - 1) - src.objects.inlinePictures.filter((x) => x.cp >= start && x.cp < end).length;
	return pictures ? { ...outcome, items: { ...outcome.items, pictures } } : outcome;
}

/** Formatting for a paragraph of a cell that does not end it. */
const inCell = (grpprl: Uint8Array) => filterPrls(grpprl, (op) => op !== 0x244b && op !== 0x244c);
export const isTableText = (grpprl: Uint8Array) => filterPrls(grpprl, (op) => op === 0x2416).at(-1) === 1;

/** The field stands in a table cell. */
export const inTable = (src: EditSource, cp: number): boolean => tableRole(paragraphAt(src, cp)) !== 'none' || paragraphAt(src, cp).props.inTable === true;
