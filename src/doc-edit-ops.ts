/**
 * Edit operations on a parsed document. Each returns the new file bytes and
 * how characters moved, or refuses with a reason; nothing is changed in place.
 *
 * @module doc-edit-ops
 */
import type { CpEdit, TableUpdates } from './doc-edit-cp.js';
import { refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { characterEdits, paragraphEdits } from './doc-edit-format.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import { concatBytes, editGrpprl, inheritableChpx, inheritablePapx, joinPrls, prl16, splitPrls, withTableMembership } from './doc-edit-prl.js';
import { paragraphAt, paragraphIndexAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditParagraph, EditRun, EditSource } from './doc-edit-source.js';
import type { DocFormatParagraph } from './doc-formatting.js';
import { applyCharSprms } from './doc-char-props.js';
import type { DocCharProps } from './doc-char-props.js';
import { applyParaSprms } from './doc-para-props.js';
import type { DocParaProps } from './doc-para-props.js';
import { parseGrpprl, sprmGroup } from './doc-sprm.js';
import { STORY_ORDER } from './doc-story.js';
import type { DocStoryId } from './doc-story.js';

/** One text change, for keeping handles current. */
export interface CharacterMove {
	readonly at: number;
	readonly removed: number;
	readonly inserted: number;
	/** See {@link CpEdit.before}. */
	readonly before?: boolean | undefined;
	/** Starts of paragraphs that no longer exist (positions before the change). */
	readonly gone: ReadonlySet<number>;
}

export interface EditOutcome {
	readonly bytes: Uint8Array;
	/** Expected text of all stories after the edit. */
	readonly text: string;
	readonly moves: readonly CharacterMove[];
	/** Items the edit adds, or removes when negative. */
	readonly items?: ItemCounts;
	/** Comments and drawings went with the text around them, so Word tracks their removal. */
	readonly withText?: boolean;
	/** Columns came or went: Word changes the cells at once and records what this does to the width of the table. */
	readonly columns?: boolean;
	/** The container later edits start from, when the edit changed storages. */
	readonly base?: Uint8Array;
}

export type ItemCounts = Partial<Record<'sections' | 'footnotes' | 'endnotes' | 'comments' | 'textboxes' | 'headersFooters' | 'bookmarks' | 'pictures' | 'shapes' | 'oleObjects', number>>;

/** The move for a change, with the paragraphs whose start and mark it removed. */
export function moveOf(src: EditSource, at: number, removed: number, inserted: number, before?: boolean): CharacterMove {
	const gone = new Set<number>();
	const from = removed ? paragraphIndexAt(src, at) : -1;
	// When text or a mark remains after the removal, it now belongs to the paragraph at `at`.
	const joined = inserted > 0 || src.paragraphs[paragraphIndexAt(src, at + removed)]?.cpStart !== at + removed;
	for (let i = from; i >= 0 && i < src.paragraphs.length && src.paragraphs[i]!.cpEnd <= at + removed; i++) {
		const { cpStart } = src.paragraphs[i]!;
		if (cpStart > at || (cpStart === at && !joined)) gone.add(cpStart);
	}
	return { at, removed, inserted, before, gone };
}

export type ParagraphTable = 'none' | 'cell' | 'row';

/** Whether a paragraph ends a table row, a table cell, or neither. */
export function tableRole(p: DocFormatParagraph): ParagraphTable {
	if (p.props.tableRowEnd || p.props.innerTableRowEnd) return 'row';
	if (p.props.inTable && (p.terminator === '\u0007' || p.props.innerTable)) return 'cell';
	return 'none';
}

/** Table nesting level of a paragraph, 0 outside tables. */
export const depth = (p: DocFormatParagraph) => (p.props.inTable ? Math.max(1, p.props.itap ?? 1) : 0);

/** The one story `[start, end)` lies in. */
export function storyAt(src: EditSource, start: number, end: number): DocStoryId {
	if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start) return refuse('invalid-range');
	for (const id of STORY_ORDER) {
		const e = src.ctx.extents[id];
		if (start >= e.start && start < e.start + e.length) return end <= e.start + e.length ? id : refuse('invalid-range');
	}
	return refuse('invalid-range');
}

/** Normalise line endings to paragraph marks; refuse characters that would act as document structure. */
export function editableText(text: unknown): string {
	if (typeof text !== 'string') return refuse('invalid-text');
	const out = text.replaceAll(/\r\n?|\n/gu, '\r');
	// Tab, line break, and the non-breaking and optional hyphens are ordinary text.
	if (/[\u0000-\u0008\u000c\u000e-\u001d]/u.test(out)) return refuse('invalid-text');
	return out;
}

/** Refuse a removal that would leave a field, table, note, comment, drawing or section half present. */
export function checkRemoval(src: EditSource, start: number, end: number, wholeRows: boolean): void {
	const { ctx, structure } = src;
	const text = ctx.text;
	const notes = new Set([...structure.footnotes, ...structure.endnotes].map((n) => n.refCp));
	const comments = new Set(structure.comments.map((c) => c.refCp));
	const fields: boolean[] = [];
	let paragraph = paragraphIndexAt(src, start);
	for (let cp = start; cp < end; cp++) {
		while (src.paragraphs[paragraph]!.cpEnd <= cp) paragraph++;
		const p = src.paragraphs[paragraph]!;
		if (src.marks.has(cp)) refuse('container-mark');
		if (cp === p.cpEnd - 1 && !wholeRows && tableRole(p) !== 'none') refuse('table-mark');
		const code = text.charCodeAt(cp);
		if (code === 0x13) fields.push(false);
		else if (code === 0x14) {
			if (!fields.length || fields.at(-1)) refuse('field-structure');
			fields[fields.length - 1] = true;
		} else if (code === 0x15) {
			if (fields.pop() === undefined) refuse('field-structure');
		} else if (notes.has(cp)) refuse('note-reference');
		else if (comments.has(cp) || (code === 5 && ctx.storyOf(cp) === 'comments')) refuse('comment-reference');
		else if (code === 8) refuse('drawing-anchor');
	}
	if (fields.length) refuse('field-structure');
	for (const index of [138, 139]) {
		for (const cp of ctx.plc(index, index === 138 ? 10 : 8)?.cps.slice(0, -1) ?? []) {
			const at = index === 138 ? cp : cp - 1;
			if (at >= start && at < end) refuse('content-control');
		}
	}
}

/** Characters whose own formatting must not spread to new text. */
const isSpecial = (code: number) => code < 0x20 && code !== 9 && code !== 0xb && code !== 0x1e && code !== 0x1f;

function grpprlAt(block: EditBlock, offset: number): Uint8Array {
	let at = 0;
	for (const r of block.runs) {
		at += r.length;
		if (offset < at) return r.grpprl;
	}
	return new Uint8Array(0);
}

/** Formatting for text put at `[from, to)` of a block: the replaced text, else the character before, else the one after. */
export function neighbourFormatting(block: EditBlock, from: number, to: number): Uint8Array {
	const special = (i: number) => isSpecial(block.text.charCodeAt(i));
	for (let i = from; i < to; i++) if (!special(i)) return inheritableChpx(grpprlAt(block, i));
	let mark = 0;
	for (const p of block.paragraphs) {
		if (mark + p.length > from) break;
		mark += p.length;
	}
	for (let i = from - 1; i >= mark; i--) if (!special(i)) return inheritableChpx(grpprlAt(block, i));
	for (let i = to; i < block.text.length; i++) {
		if (!special(i) || block.text[i] === '\r' || block.text[i] === '\u0007') return inheritableChpx(grpprlAt(block, i));
	}
	return new Uint8Array(0);
}

export function sliceRuns(runs: readonly EditRun[], from: number, to: number): EditRun[] {
	const out: EditRun[] = [];
	let at = 0;
	for (const r of runs) {
		const a = Math.max(from, at);
		const b = Math.min(to, at + r.length);
		if (b > a) out.push({ length: b - a, grpprl: r.grpprl });
		at += r.length;
	}
	return out;
}

export interface SpliceOptions {
	/** Where inserted paragraphs belong when the position starts a paragraph (see {@link CpEdit.before}). */
	before?: boolean;
	/** Paragraph whose formatting the inserted text and marks copy. */
	model?: DocFormatParagraph;
	characterFormat?: DocCharacterFormatChange | undefined;
	paragraphFormat?: DocParagraphFormatChange | undefined;
	/** The text goes after a mark that must stay last: the first inserted `\r` ends the old paragraph and
	 * the paragraph format applies to the text after it. */
	tail?: boolean;
	growBookmark?: number | undefined;
	/** Insert a reference mark with exactly this formatting instead of text. */
	reference?: Uint8Array;
	/** Tables the caller rewrites for this change. */
	tables?: TableUpdates;
	/** The removed text is one reference mark whose note or comment is being deleted. */
	dropReferences?: boolean;
}

/** Replace `[start, end)` with text of any length; `\r` starts a new paragraph formatted like the edited one. */
export function replaceText(src: EditSource, start: number, end: number, value: unknown, options: SpliceOptions = {}): EditOutcome {
	const text = options.reference ? String(value) : editableText(value);
	const story = storyAt(src, start, end);
	if (src.ctx.text.length + text.length > src.ctx.limits.maxCharacters) refuse('resource-limit');
	if (!options.dropReferences) checkRemoval(src, start, end, false);
	const first = paragraphAt(src, start);
	const last = paragraphAt(src, end < src.ctx.extents[story].start + src.ctx.extents[story].length ? end : end - 1);
	if (src.guards.has(start)) refuse('closing-paragraph');
	const crosses = first !== last;
	const headKept = start > first.cpStart;
	const joins = !(text.endsWith('\r') || (text === '' && !headKept));
	if (tableRole(last) === 'row' && joins) refuse('table-row-mark');
	if (crosses && depth(first) !== depth(last) && joins) refuse('table-boundary');
	if (src.ctx.text[start] === '\u0005' && story === 'comments' && text !== '') refuse('comment-reference');
	if ((text.includes('\r') || options.reference) && insideInstruction(src, start)) refuse('field-structure');

	const block = readBlock(src, first.cpStart, last.cpEnd);
	const from = start - first.cpStart;
	const to = end - first.cpStart;
	const modelBlock = options.model && readBlock(src, options.model.cpStart, options.model.cpEnd);
	let grpprl = modelBlock ? neighbourFormatting(modelBlock, 0, modelBlock.text.length - 1) : neighbourFormatting(block, from, to);
	if (options.reference) grpprl = options.reference;
	const fonts = new FontEditor(src.ctx);
	if (options.characterFormat) grpprl = editGrpprl(grpprl, characterEdits(options.characterFormat, characterContext(src, fonts)));
	const own = modelBlock ? modelBlock.paragraphs[0]! : block.paragraphs[0]!;
	const source = own.expanded ?? own;
	const plain: EditParagraph = { length: 0, istd: source.istd, grpprl: inheritablePapx(source.grpprl) };
	const template = options.paragraphFormat ? formatParagraph(src, plain, options.paragraphFormat) : plain;
	const splitMark = options.tail ? inheritableChpx(grpprlAt(block, last.cpEnd - 1 - first.cpStart)) : grpprl;

	const head = block.text.slice(0, from);
	const tail = block.text.slice(to);
	const next: EditBlock = {
		text: head + text + tail,
		runs: [...sliceRuns(block.runs, 0, from), 
			...(options.tail ? [{ length: 1, grpprl: splitMark }, { length: text.length - 1, grpprl }] : [{ length: text.length, grpprl }]),
			...sliceRuns(block.runs, to, block.text.length)],
		paragraphs: [],
	};
	// Marks before the change keep their formatting, new marks copy the edited paragraph, later marks keep theirs.
	const lines = text.split('\r');
	let carried = from;
	lines.slice(0, -1).forEach((line, i) => {
		next.paragraphs.push({ ...(options.tail && i === 0 ? plain : template), length: carried + line.length + 1 });
		carried = 0;
	});
	carried += lines.at(-1)!.length;
	let at = 0;
	for (const p of block.paragraphs) {
		at += p.length;
		if (at <= to) continue;
		next.paragraphs.push({ ...p, length: carried + Math.min(p.length, at - to) });
		carried = 0;
	}
	if (options.tail && options.paragraphFormat) next.paragraphs.push(formatParagraph(src, next.paragraphs.pop()!, options.paragraphFormat));
	const change: CpEdit = {
		at: start, removed: end - start, inserted: text.length, story, dirtyStart: first.cpStart, dirtyEnd: last.cpEnd,
		...(options.before ? { before: true } : {}),
		...(options.growBookmark === undefined ? {} : { growBookmark: options.growBookmark }),
		...(options.dropReferences ? { dropReferences: true } : {}),
		...(options.tables ? { skip: new Set(options.tables.keys()) } : {}),
	};
	const tables: TableUpdates = new Map([...(options.tables ?? []), ...(fonts.table() ? [fonts.table()!] : [])]);
	const bytes = writeEdit(src, { content: { start: first.cpStart, end: last.cpEnd, block: next }, change, tables });
	return {
		bytes,
		text: src.ctx.text.slice(0, start) + text + src.ctx.text.slice(end),
		moves: [moveOf(src, start, end - start, text.length, options.before)],
	};
}

/** True when `cp` lies in the instruction part of a field, where a paragraph break is not text. */
function insideInstruction(src: EditSource, cp: number): boolean {
	return src.fields.some((f) => cp > f.cpBegin && cp <= (f.cpSeparator ?? f.cpEnd));
}

export function characterContext(src: EditSource, fonts: FontEditor) {
	return {
		fontIndex: (name: string) => fonts.index(name),
		isCharacterStyle: (istd: number) => src.formatting.styles[istd]?.type === 'character',
	};
}

/** Paragraph formatting of a style with its ancestors, from the raw style records. */
export function styleParagraphProps(src: EditSource, istd: number): DocParaProps {
	const chain = [];
	const seen = new Set<number>();
	for (let id: number | undefined = istd; id !== undefined && !seen.has(id) && seen.size < 64; id = src.formatting.styles[id]?.basedOn) {
		seen.add(id);
		const style = src.formatting.styles[id];
		if (style) chain.push(style);
	}
	const props: DocParaProps = {};
	for (const style of chain.reverse()) applyParaSprms(props, style.paragraphSprms);
	return props;
}

function formatParagraph(src: EditSource, stored: EditParagraph, change: DocParagraphFormatChange): EditParagraph {
	const p: EditParagraph = { length: stored.length, ...(stored.expanded ?? { istd: stored.istd, grpprl: stored.grpprl }) };
	// A tracked change of the style keeps the former one in place and names the new one among the properties.
	const tracked = splitPrls(p.grpprl).filter((x) => x.opcode === 0x4600).at(-1);
	const istd = change.styleId ?? (tracked ? tracked.bytes[2]! | (tracked.bytes[3]! << 8) : p.istd);
	const edits = paragraphEdits(change, {
		isParagraphStyle: (id) => src.formatting.styles[id]?.type === 'paragraph',
		listCount: src.formatting.lists.overrides.length,
		style: styleParagraphProps(src, istd),
	});
	if (!tracked) return { length: p.length, istd, grpprl: editGrpprl(p.grpprl, edits) };
	const renamed = joinPrls(splitPrls(p.grpprl).map((x) => (x.opcode === 0x4600 ? { opcode: 0x4600, bytes: prl16(0x4600, istd) } : x)));
	return { length: p.length, istd: p.istd, grpprl: editGrpprl(renamed, edits) };
}

/** Set or remove direct character formatting on `[start, end)`; runs are split at the range's ends. */
export function formatCharacters(src: EditSource, start: number, end: number, change: DocCharacterFormatChange): EditOutcome {
	storyAt(src, start, end);
	if (end === start) refuse('invalid-range');
	const first = paragraphAt(src, start).cpStart;
	const last = paragraphAt(src, end - 1).cpEnd;
	const fonts = new FontEditor(src.ctx);
	const edits = characterEdits(change, characterContext(src, fonts));
	if (edits.length === 0) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	const block = readBlock(src, first, last);
	block.runs = [
		...sliceRuns(block.runs, 0, start - first),
		...sliceRuns(block.runs, start - first, end - first).map((r) => ({ length: r.length, grpprl: editGrpprl(r.grpprl, edits) })),
		...sliceRuns(block.runs, end - first, last - first),
	];
	const tables: TableUpdates = new Map(fonts.table() ? [fonts.table()!] : []);
	return { bytes: writeEdit(src, { content: { start: first, end: last, block }, tables }), text: src.ctx.text, moves: [] };
}

/** Set or remove direct paragraph formatting on every paragraph `[start, end)` touches; row ends are skipped. */
export function formatParagraphs(src: EditSource, start: number, end: number, change: DocParagraphFormatChange): EditOutcome {
	storyAt(src, start, end);
	const first = paragraphAt(src, start).cpStart;
	const last = paragraphAt(src, Math.max(start, end - 1)).cpEnd;
	const block = readBlock(src, first, last);
	let at = first;
	let touched = false;
	block.paragraphs = block.paragraphs.map((p) => {
		const role = tableRole(paragraphAt(src, at));
		at += p.length;
		if (role === 'row') return p;
		touched = true;
		return formatParagraph(src, p, change);
	});
	if (!touched) refuse('table-row-mark');
	return { bytes: writeEdit(src, { content: { start: first, end: last, block } }), text: src.ctx.text, moves: [] };
}

export interface NewParagraphOptions {
	characterFormat?: DocCharacterFormatChange | undefined;
	paragraphFormat?: DocParagraphFormatChange | undefined;
}

export function insertParagraphBefore(src: EditSource, p: DocFormatParagraph, text: unknown, options: NewParagraphOptions): EditOutcome {
	if (tableRole(p) === 'row') refuse('table-row-mark');
	return replaceText(src, p.cpStart, p.cpStart, `${editableText(text)}\r`, { ...options, before: true, model: p });
}

export function insertParagraphAfter(src: EditSource, p: DocFormatParagraph, text: unknown, options: NewParagraphOptions): EditOutcome {
	const mark = p.cpEnd - 1;
	if (tableRole(p) === 'row') refuse('table-row-mark');
	const value = editableText(text);
	if (tableRole(p) === 'none' && !src.marks.has(mark))
		return replaceText(src, p.cpEnd, p.cpEnd, `${value}\r`, { ...options, before: true, model: p });
	// The mark ends a cell, section, note or story and must stay last, so the new paragraph takes it over.
	return replaceText(src, mark, mark, `\r${value}`, { ...options, tail: true });
}

/** Delete a paragraph. The last one of a cell, note or section leaves its mark to the paragraph before it. */
export function deleteParagraph(src: EditSource, p: DocFormatParagraph): EditOutcome {
	const mark = p.cpEnd - 1;
	if (tableRole(p) === 'row') refuse('table-row-mark');
	const index = paragraphIndexAt(src, p.cpStart);
	const previous = src.paragraphs[index - 1];
	const next = src.paragraphs[index + 1];
	if (tableRole(p) === 'none' && !src.marks.has(mark)) {
		if (previous && next && previous.cpEnd > src.ctx.extents[storyAt(src, p.cpStart, p.cpEnd)].start &&
			depth(p) < depth(previous) && depth(previous) === depth(next)) refuse('adjacent-tables');
		return replaceText(src, p.cpStart, p.cpEnd, '');
	}
	if (!previous || tableRole(previous) !== 'none' || src.marks.has(previous.cpEnd - 1) || depth(previous) !== depth(p)) return refuse('only-paragraph');
	const start = previous.cpEnd - 1;
	checkRemoval(src, start, mark, false);
	const block = readBlock(src, previous.cpStart, p.cpEnd);
	const [kept, owner] = block.paragraphs.map((x) => x.expanded ?? x) as [EditParagraph, EditParagraph];
	const from = start - previous.cpStart;
	const to = mark - previous.cpStart;
	const content: EditBlock = {
		text: block.text.slice(0, from) + block.text.slice(to),
		runs: [...sliceRuns(block.runs, 0, from), ...sliceRuns(block.runs, to, block.text.length)],
		paragraphs: [{ length: from + 1, istd: kept.istd, grpprl: withTableMembership(kept.grpprl, owner.grpprl) }],
	};
	const story = storyAt(src, start, mark);
	return {
		bytes: writeEdit(src, {
			content: { start: previous.cpStart, end: p.cpEnd, block: content },
			change: { at: start, removed: mark - start, inserted: 0, story, dirtyStart: previous.cpStart, dirtyEnd: p.cpEnd },
		}),
		text: src.ctx.text.slice(0, start) + src.ctx.text.slice(mark),
		// The mark changes hands: the paragraph before it is the one that stays.
		moves: [{ at: start, removed: mark - start, inserted: 0, gone: new Set([p.cpStart]) }],
	};
}

export interface RowRange {
	readonly cpStart: number;
	readonly cpEnd: number;
	/** CP of each cell's first character and of its mark. */
	readonly cells: ReadonlyArray<{ readonly cpStart: number; readonly markCp: number }>;
}

/** Insert a row with the formatting of `row` before or after it; `texts` fills the cells from the left. */
/** Marks the last paragraph of a cell in a nested table. */
export const INNER_CELL = 0x244b;

/** Nesting level a paragraph names, 1 when it names none. */
export function namedLevel(grpprl: Uint8Array): number {
	const own = splitPrls(grpprl).filter((x) => x.opcode === 0x6649).at(-1)?.bytes;
	return own ? own[2]! : 1;
}

/** A cell with the given text and formatting; `model` gives the formatting of its text. */
export function cellBlock(model: EditBlock, full: Pick<EditParagraph, 'istd' | 'grpprl'>, markRun: Uint8Array, text: unknown): EditBlock {
	const lines = editableText(text ?? '').split('\r');
	const value = lines.join('\r');
	return {
		text: value + model.text.at(-1)!,
		runs: [{ length: value.length, grpprl: neighbourFormatting(model, 0, model.text.length - 1) }, { length: 1, grpprl: markRun }],
		paragraphs: lines.map((line, i) => ({
			length: line.length + 1, istd: full.istd, grpprl: i === lines.length - 1 ? full.grpprl : inheritablePapx(full.grpprl),
		})),
	};
}

/**
 * The cell a new row or column gets next to the cell `model`: Word formats it
 * like the first paragraph of that cell and its first character.
 */
export function startedCell(model: EditBlock, text: unknown): EditBlock {
	const [first, last] = [model.paragraphs[0]!, model.paragraphs.at(-1)!].map((p) => p.expanded ?? p) as [EditParagraph, EditParagraph];
	// A cell may start with a table of its own.
	if (namedLevel(first.grpprl) !== namedLevel(last.grpprl)) return cellBlock(model, last, inheritableChpx(model.runs.at(-1)!.grpprl), text);
	const inner = splitPrls(last.grpprl).filter((x) => x.opcode === INNER_CELL).map((x) => x.bytes);
	const grpprl = concatBytes([inheritablePapx(first.grpprl), ...inner]);
	return cellBlock(model, { istd: first.istd, grpprl }, inheritableChpx(model.runs[0]!.grpprl), text);
}

export function insertRow(src: EditSource, row: RowRange, after: boolean, texts: readonly unknown[]): EditOutcome {
	if (!Array.isArray(texts) || texts.length > row.cells.length) refuse('invalid-cells');
	const story = storyAt(src, row.cpStart, row.cpEnd);
	const at = after ? row.cpEnd : row.cpStart;
	const block: EditBlock = { text: '', runs: [], paragraphs: [] };
	row.cells.forEach((cell, i) => {
		const added = startedCell(readBlock(src, cell.cpStart, cell.markCp + 1), texts[i]);
		block.text += added.text;
		block.runs.push(...added.runs);
		block.paragraphs.push(...added.paragraphs);
	});
	const end = readBlock(src, row.cpEnd - 1, row.cpEnd);
	block.text += end.text;
	// A row that was inserted or moved while changes were tracked does not make the new one a tracked change.
	block.runs.push(...end.runs.map((r) => ({ ...r, grpprl: inheritableChpx(r.grpprl) })));
	block.paragraphs.push(...end.paragraphs);
	const inserted = block.text.length;
	const change: CpEdit = { at, removed: 0, inserted, story, before: true, dirtyStart: at, dirtyEnd: at };
	return {
		bytes: writeEdit(src, { content: { start: at, end: at, block }, change }),
		text: src.ctx.text.slice(0, at) + block.text + src.ctx.text.slice(at),
		moves: [moveOf(src, at, 0, inserted, true)],
	};
}

export function deleteRow(src: EditSource, row: RowRange): EditOutcome {
	const story = storyAt(src, row.cpStart, row.cpEnd);
	checkRemoval(src, row.cpStart, row.cpEnd, true);
	const removed = row.cpEnd - row.cpStart;
	const change: CpEdit = { at: row.cpStart, removed, inserted: 0, story, dirtyStart: row.cpStart, dirtyEnd: row.cpEnd };
	return {
		bytes: writeEdit(src, { content: { start: row.cpStart, end: row.cpEnd, block: { text: '', runs: [], paragraphs: [] } }, change }),
		text: src.ctx.text.slice(0, row.cpStart) + src.ctx.text.slice(row.cpEnd),
		moves: [moveOf(src, row.cpStart, removed, 0)],
	};
}

/** Direct paragraph properties of the paragraph ending at `cpEnd`. */
export function directParagraphProps(src: EditSource, p: DocFormatParagraph): DocParaProps {
	const props: DocParaProps = {};
	const [paragraph] = readBlock(src, p.cpStart, p.cpEnd).paragraphs;
	applyParaSprms(props, parseGrpprl((paragraph!.expanded ?? paragraph!).grpprl, { remaining: 65_536 }));
	return props;
}

/** Direct character properties of the characters at `cp`. */
export function directCharacterProps(src: EditSource, cp: number): DocCharProps {
	const props: DocCharProps = {};
	const names = new Map(src.formatting.fonts.map((f) => [f.index, f.name]));
	applyCharSprms(props, src.ctx.sprmsAt(cp).filter((s) => sprmGroup(s.opcode) === 2));
	const ids = props.fontIds;
	if (ids) {
		props.fonts = Object.fromEntries(Object.entries(ids).flatMap(([slot, id]) => {
			const name = names.get(id as number);
			return name === undefined ? [] : [[slot, name]];
		}));
	}
	return props;
}

/** Give an empty header or footer story its first paragraphs. `index` counts stories in PlcfHdd. */
export function createHeader(src: EditSource, index: number, sti: number, value: unknown): EditOutcome {
	const text = editableText(value);
	const { ctx } = src;
	const stories = ctx.plc(11, 0) ?? refuse('no-header-story');
	const at = ctx.extents.headers.start + stories.cps[index]!;
	storyAt(src, at, at);
	const next = readBlock(src, paragraphAt(src, at).cpStart, paragraphAt(src, at).cpEnd);
	if (paragraphAt(src, at).cpStart !== at) refuse('invalid-document');
	const istd = src.formatting.styles.find((s) => s?.sti === sti && s.type === 'paragraph')?.istd ?? 0;
	const lines = `${text}\r\r`;
	const block: EditBlock = {
		text: lines + next.text,
		runs: [{ length: lines.length, grpprl: new Uint8Array(0) }, ...next.runs],
		paragraphs: [
			...lines.split('\r').slice(0, -1).map((l) => ({ length: l.length + 1, istd, grpprl: new Uint8Array(0) })),
			...next.paragraphs,
		],
	};
	const end = at + next.text.length;
	const change: CpEdit = { at, removed: 0, inserted: lines.length, story: 'headers', before: true, growHeader: index, dirtyStart: at, dirtyEnd: end };
	return {
		bytes: writeEdit(src, { content: { start: at, end, block }, change }),
		text: ctx.text.slice(0, at) + lines + ctx.text.slice(at),
		moves: [moveOf(src, at, 0, lines.length, true)],
	};
}
