/**
 * Tracked changes: inserted and deleted text, and formatting that remembers
 * what it was before. The marks are ordinary properties of characters,
 * paragraphs, rows and sections; everything after a "wall" record is the
 * change ([MS-DOC] 2.6.1 sprmCFRMarkIns, sprmCFRMarkDel, sprmCWall and
 * sprmCPropRMark, 2.9.217 PropRMark).
 *
 * @module doc-edit-revisions
 */
import { applyCharSprms } from './doc-char-props.js';
import type { DocCharProps } from './doc-char-props.js';
import { hasBookmarksIn, removeBookmarksIn } from './doc-edit-bookmarks.js';
import { refuse } from './doc-edit-error.js';
import { flag } from './doc-edit-format.js';
import { unlinkField } from './doc-edit-fields.js';
import { editRowMark, editSepx } from './doc-edit-layout.js';
import { customMark, removeNote } from './doc-edit-notes.js';
import { checkRemoval, depth, replaceText, storyAt, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, filterPrls, joinPrls, splitPrls } from './doc-edit-prl.js';
import type { RawPrl } from './doc-edit-prl.js';
import { writeParts, writeSplices } from './doc-edit-parts.js';
import { removeShape } from './doc-edit-shapes.js';
import { paragraphAt, paragraphIndexAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditParagraph, EditSource } from './doc-edit-source.js';
import { allowed, TableEditor } from './doc-edit-tables.js';
import { anchorSteps } from './doc-edit-table-removal.js';
import { chain } from './doc-edit-text.js';
import { deleteSectionBreak } from './doc-edit-sections.js';
import { decodeDttm } from './doc-notes.js';
import { applyParaSprms } from './doc-para-props.js';
import type { DocParaProps } from './doc-para-props.js';
import { parseGrpprl } from './doc-sprm.js';
import { STORY_ORDER } from './doc-story.js';
import type { DocStoryId } from './doc-story.js';
import type { DocTable } from './doc-tables.js';

export type DocRevisionType = 'insert' | 'delete' | 'characterFormat' | 'paragraphFormat' | 'rowFormat' | 'sectionFormat';

/** One tracked change: neighbouring characters, paragraphs, rows or one section changed alike at one time. */
export interface DocRevision {
	readonly type: DocRevisionType;
	readonly story: DocStoryId;
	readonly cpStart: number;
	readonly cpEnd: number;
	readonly author: string | undefined;
	/** Local time as `YYYY-MM-DDThh:mm:00`. */
	readonly date: string | undefined;
	/** Direct formatting before the change, for changed characters and paragraphs. */
	readonly before?: Readonly<DocCharProps> | Readonly<DocParaProps>;
	/** Direct formatting after it. */
	readonly after?: Readonly<DocCharProps> | Readonly<DocParaProps>;
	/** Set on a `paragraphFormat` change of Word 97 and 2000 that only says that the paragraph got or lost its list number. */
	readonly numbering?: 'added' | 'removed';
}

const AUTHORS = 51;
const INSERTED = 0x0801, DELETED = 0x0800;
const INSERT_MARKS = new Set([INSERTED, 0x4804, 0x6805, 0x4807]);
const DELETE_MARKS = new Set([DELETED, 0x4863, 0x6864, 0x4867]);
/** The wall and the record of who made the change, for each kind of property. */
export const WALLS = {
	character: { wall: 0x2a83, marks: [0xca89, 0xca57] },
	paragraph: { wall: 0x2664, marks: [0xc66f, 0xc63f] },
	row: { wall: 0x3668, marks: [0xd667] },
	section: { wall: 0x3239, marks: [0xd243, 0xd227] },
} as const;
export type WallKind = keyof typeof WALLS;

const u16 = (b: Uint8Array, at: number) => (b[at] ?? 0) | ((b[at + 1] ?? 0) << 8);
const u32 = (b: Uint8Array, at: number) => (u16(b, at) | (u16(b, at + 2) << 16)) >>> 0;
const isOn = (p: RawPrl | undefined) => p !== undefined && (p.bytes[2] === 1 || p.bytes[2] === 0x81);
const last = (prls: readonly RawPrl[], opcode: number) => prls.filter((p) => p.opcode === opcode).at(-1);

/** Whether characters with these properties are a tracked insertion or deletion. */
export const isMarked = (prls: readonly RawPrl[], type: 'insert' | 'delete') => isOn(last(prls, type === 'insert' ? INSERTED : DELETED));

/** Names in SttbfRMark. */
export function revisionAuthors(src: EditSource): string[] {
	const { fc, lcb } = src.ctx.pair(AUTHORS);
	const b = src.ctx.table.subarray(fc, fc + lcb);
	const out: string[] = [];
	if (u16(b, 0) !== 0xffff) return out;
	const count = u16(b, 2), extra = u16(b, 4);
	for (let i = 0, at = 6; i < count && at + 2 <= b.length; i++) {
		const n = u16(b, at);
		if (at + 2 + n * 2 > b.length) break;
		out.push(String.fromCharCode(...Array.from({ length: n }, (_, k) => u16(b, at + 2 + k * 2))));
		at += 2 + n * 2 + extra;
	}
	return out;
}

/** Whether there is a table of authors. Some programs write one of zeros, which stands for none. */
export function hasAuthorTable(src: EditSource): boolean {
	const { fc, lcb } = src.ctx.pair(AUTHORS);
	return src.ctx.table.subarray(fc, fc + lcb).some((b) => b !== 0);
}

/** The author table with `name` in it, and its index. */
export function addAuthor(src: EditSource, name: string): { index: number; table: Uint8Array | undefined } {
	const names = revisionAuthors(src);
	const known = names.indexOf(name);
	if (known >= 0) return { index: known, table: undefined };
	if (hasAuthorTable(src) && !names.length) refuse('invalid-table-51');
	if (!names.length) names.push('Unknown');
	names.push(name);
	return { index: names.length - 1, table: authorTable(names) };
}

/** The table of authors with these names, or undefined when it holds them already. */
export function addAuthors(src: EditSource, names: readonly string[]): Uint8Array | undefined {
	const present = revisionAuthors(src);
	if (present.length >= names.length) return undefined;
	return hasAuthorTable(src) && !present.length ? refuse('invalid-table-51') : authorTable(names);
}

function authorTable(names: readonly string[]): Uint8Array {
	const word = (v: number) => [v & 255, v >>> 8];
	return Uint8Array.from([255, 255, ...word(names.length), 0, 0, ...names.flatMap((n) => [...word(n.length), ...units(n)])]);
}
const units = (text: string) => Array.from({ length: text.length }, (_, i) => [text.charCodeAt(i) & 255, text.charCodeAt(i) >>> 8]).flat();

interface Wall {
	readonly before: RawPrl[];
	readonly after: RawPrl[];
	readonly author: number;
	readonly date: number;
}

/** Split a property list at its wall; undefined when it holds no tracked formatting. */
export function splitWall(prls: readonly RawPrl[], kind: WallKind): Wall | undefined {
	const { wall, marks } = WALLS[kind];
	const at = prls.map((p) => p.opcode === wall).lastIndexOf(true);
	if (at < 0 || prls[at]!.bytes[2] !== 1) return undefined;
	const own = (p: RawPrl) => p.opcode !== wall && !(marks as readonly number[]).includes(p.opcode);
	const mark = prls.filter((p) => (marks as readonly number[]).includes(p.opcode)).at(-1);
	if (mark?.bytes[3] !== 1) return undefined;
	return {
		before: prls.slice(0, at).filter(own), after: prls.slice(at + 1).filter(own),
		author: u16(mark.bytes, 4), date: u32(mark.bytes, 6),
	};
}

/**
 * Word 97 only marks that characters were formatted, without a wall and what was before. Word shows such a
 * change, and keeps the formatting whether it is accepted or rejected.
 */
function changedCharacters(prls: readonly RawPrl[]): Wall | undefined {
	const wall = splitWall(prls, 'character');
	const { marks, wall: divider } = WALLS.character;
	const isMark = (p: RawPrl) => (marks as readonly number[]).includes(p.opcode);
	const mark = prls.filter(isMark).at(-1);
	if (wall || mark?.bytes[3] !== 1 || prls.some((p) => p.opcode === divider)) return wall;
	return { before: prls.filter((p) => !isMark(p)), after: [], author: u16(mark.bytes, 4), date: u32(mark.bytes, 6) };
}

/** sprmPFNumRMIns and sprmPNumRM: tracked numbers of a paragraph. */
const NUMBER_MARKS: ReadonlySet<number> = new Set([0x2443, 0xc645]);

/**
 * Whether the mark of a tracked number stands for a number that came or went (NumRM, [MS-DOC] 2.9.180). One that
 * only changed is not told apart from one that stayed.
 */
function changedNumber(prls: readonly RawPrl[], numbered: boolean): { numbering: 'added' | 'removed'; author: number; date: number } | undefined {
	const mark = last(prls, 0xc645)?.bytes;
	if (!mark || mark.length < 131) return undefined;
	const before = mark[3] === 1 || u16(mark, 67) !== 0;
	return before === numbered ? undefined : { numbering: numbered ? 'added' : 'removed', author: u16(mark, 5), date: u32(mark, 7) };
}

const withoutNumberMarks = (p: EditParagraph): EditParagraph => {
	const full = p.expanded ?? p, grpprl = withoutMarks(NUMBER_MARKS)(full.grpprl);
	return grpprl.length === full.grpprl.length ? p : { length: p.length, istd: full.istd, grpprl };
};

/** Steps that drop the marks of tracked numbers, as Word does whether changes are accepted or rejected. */
function settleNumbers(src: EditSource): Edit[] {
	return STORY_ORDER.flatMap((story) => {
		const { start, length } = src.ctx.extents[story];
		let at = start, first = -1, end = -1;
		for (const p of length ? readBlock(src, start, start + length).paragraphs : []) {
			const next = at + p.length;
			if (splitPrls((p.expanded ?? p).grpprl).some((x) => NUMBER_MARKS.has(x.opcode))) { if (first < 0) first = at; end = next; }
			at = next;
		}
		return first < 0 ? [] : [(s: EditSource) => rewriteFormatting(s, first, end, (g) => g, withoutNumberMarks)];
	});
}

/** Characters whose special meaning, or a mark on them, does not belong to the formatting. */
export const KEPT_CHARACTER = new Set([...INSERT_MARKS, ...DELETE_MARKS, 0x0855, 0x0806, 0x080a, 0x0856, 0x6a03, 0x6a09, 0x680e, 0x0802, 0x6815, 0x6816, 0x6817]);
export const KEPT_PARAGRAPH = new Set([0x2416, 0x2417, 0x6649, 0x664a, 0x244b, 0x244c, 0x646b, 0x6467, 0xc66c]);

/** The formatting with a tracked change accepted or rejected; unchanged lists come back as they are. */
function settle(grpprl: Uint8Array, kind: WallKind, accept: boolean): Uint8Array {
	const wall = kind === 'character' ? changedCharacters(splitPrls(grpprl)) : splitWall(splitPrls(grpprl), kind);
	if (!wall) return grpprl;
	const kept = kind === 'character' ? KEPT_CHARACTER : KEPT_PARAGRAPH;
	const after = accept ? wall.after : wall.after.filter((p) => kept.has(p.opcode));
	const newer = new Set(after.map((p) => p.opcode));
	return joinPrls([...wall.before.filter((p) => !newer.has(p.opcode) || kind === 'row' || kind === 'section' || p.opcode === 0xc615 || p.opcode === 0xc60d), ...after]);
}

/** The same for a paragraph, whose style can change too: the new one follows the wall as sprmPIstd. */
function settleParagraph(p: EditParagraph, accept: boolean): EditParagraph {
	const full = p.expanded ?? p;
	const wall = splitWall(splitPrls(full.grpprl), 'paragraph');
	if (!wall) return p;
	const style = accept ? last(wall.after, 0x4600) : undefined;
	const grpprl = style
		? joinPrls([...wall.before.filter((x) => KEPT_PARAGRAPH.has(x.opcode)), ...wall.after.filter((x) => x !== style)])
		: settle(full.grpprl, 'paragraph', accept);
	return { length: p.length, istd: style ? u16(style.bytes, 2) : full.istd, grpprl };
}

const allTables = (tables: readonly DocTable[]): DocTable[] => tables.flatMap((t) => [t, ...t.rows.flatMap((r) => r.cells.flatMap((c) => allTables(c.nestedTables)))]);

type Found = DocRevision & { readonly key: string };

/** Every tracked change, story by story. Changes of one author at one time that touch are one. */
export function listRevisions(src: EditSource): DocRevision[] {
	const out: DocRevision[] = [];
	const names = revisionAuthors(src);
	const who = (author: number, date: number) => ({ author: names[author], date: decodeDttm(date) });
	const budget = { remaining: src.ctx.limits.maxSprms };
	const character = (prls: readonly RawPrl[]) => { const p: DocCharProps = {}; applyCharSprms(p, parseGrpprl(joinPrls(prls), budget)); return p; };
	const paragraph = (prls: readonly RawPrl[]) => { const p: DocParaProps = {}; applyParaSprms(p, parseGrpprl(joinPrls(prls), budget)); return p; };
	for (const story of STORY_ORDER) {
		const { start, length } = src.ctx.extents[story];
		if (!length) continue;
		const open = new Map<DocRevisionType, Found>();
		const found: Found[] = [];
		const add = (r: Found) => {
			const old = open.get(r.type);
			if (old && old.cpEnd === r.cpStart && old.key === r.key) {
				const joined = { ...old, cpEnd: r.cpEnd };
				found[found.indexOf(old)] = joined;
				open.set(r.type, joined);
				return;
			}
			open.set(r.type, r);
			found.push(r);
		};
		const block = readBlock(src, start, start + length);
		const split = new Map<Uint8Array, RawPrl[]>();
		const prlsOf = (g: Uint8Array) => {
			const known = split.get(g) ?? splitPrls(g);
			split.set(g, known);
			return known;
		};
		let at = start;
		for (const run of block.runs) {
			const place = { story, cpStart: at, cpEnd: at + run.length };
			at += run.length;
			if (!run.length || !run.grpprl.length) continue;
			const prls = prlsOf(run.grpprl);
			for (const [type, mark, author, date] of [['insert', INSERTED, 0x4804, 0x6805], ['delete', DELETED, 0x4863, 0x6864]] as const) {
				if (!isOn(last(prls, mark))) continue;
				const a = u16(last(prls, author)?.bytes ?? new Uint8Array(0), 2), d = u32(last(prls, date)?.bytes ?? new Uint8Array(0), 2);
				add({ type, ...place, ...who(a, d), key: `${a} ${d}` });
			}
			const wall = changedCharacters(prls);
			if (wall) add({ type: 'characterFormat', ...place, ...who(wall.author, wall.date), before: character(wall.before), after: character([...wall.before, ...wall.after]), key: `${wall.author} ${wall.date} ${joinPrls(wall.after).join()}` });
		}
		at = start;
		for (const p of block.paragraphs) {
			const place = { story, cpStart: at, cpEnd: at + p.length };
			at += p.length;
			const prls = splitPrls((p.expanded ?? p).grpprl);
			const wall = splitWall(prls, 'paragraph');
			if (wall) add({ type: 'paragraphFormat', ...place, ...who(wall.author, wall.date), before: paragraph(wall.before), after: paragraph([...wall.before, ...wall.after]), key: `${wall.author} ${wall.date} ${joinPrls(wall.after).join()}` });
			const number = prls.some((x) => x.opcode === 0xc645) ? changedNumber(prls, Boolean(src.paragraphs[paragraphIndexAt(src, place.cpStart)]?.props.ilfo)) : undefined;
			if (number) found.push({ type: 'paragraphFormat', ...place, ...who(number.author, number.date), numbering: number.numbering, key: '' });
			const row = splitWall(prls, 'row');
			if (row) add({ type: 'rowFormat', ...place, ...who(row.author, row.date), key: `${row.author} ${row.date}` });
		}
		if (story === 'main') {
			src.structure.sections.forEach((s, i) => {
				const prls = s.sprms.map((x): RawPrl => ({ opcode: x.opcode, bytes: concatBytes([Uint8Array.of(x.opcode & 255, x.opcode >>> 8, ...((x.opcode >>> 13) === 6 ? [x.operand.length] : [])), x.operand]) }));
				const wall = splitWall(prls, 'section');
				if (wall) found.push({ type: 'sectionFormat', story, cpStart: s.start, cpEnd: s.end, ...who(wall.author, wall.date), key: String(i) });
			});
		}
		found.sort((a, b) => a.cpStart - b.cpStart);
		out.push(...found.map(({ key: _, ...r }) => r));
	}
	return out;
}

type Edit = (src: EditSource) => EditOutcome;
const unchanged = (src: EditSource): EditOutcome => ({ bytes: src.bytes, text: src.ctx.text, moves: [] });

/** Rewrite the character formatting of `[start, end)`, and optionally that of the paragraphs in it. */
export function rewriteFormatting(src: EditSource, start: number, end: number, run: (grpprl: Uint8Array) => Uint8Array, paragraph?: (p: EditParagraph) => EditParagraph): EditOutcome {
	if (end <= start) return unchanged(src);
	const first = paragraphAt(src, start).cpStart, until = paragraphAt(src, end - 1).cpEnd;
	const block = readBlock(src, first, until);
	const runs: EditBlock['runs'] = [];
	let at = first;
	for (const r of block.runs) {
		const a = Math.max(at, Math.min(at + r.length, start)), b = Math.max(a, Math.min(at + r.length, end));
		if (a > at) runs.push({ length: a - at, grpprl: r.grpprl });
		if (b > a) runs.push({ length: b - a, grpprl: run(r.grpprl) });
		if (at + r.length > b) runs.push({ length: at + r.length - b, grpprl: r.grpprl });
		at += r.length;
	}
	block.runs = runs;
	if (paragraph) block.paragraphs = block.paragraphs.map(paragraph);
	return { bytes: writeEdit(src, { content: { start: first, end: until, block } }), text: src.ctx.text, moves: [] };
}

export const withoutMarks = (marks: ReadonlySet<number>) => (grpprl: Uint8Array): Uint8Array => filterPrls(grpprl, (op) => !marks.has(op));

/**
 * Delete marked text for good. Rows go when all of them is marked; a mark that
 * cannot go, such as the end of a note, stays without its mark. So does the end
 * of a cell unless `cells` asks to join the cell with the next one.
 */
export function removeMarked(src: EditSource, start: number, end: number, marks: ReadonlySet<number>, cells = false): EditOutcome {
	const typed = typedNotes(src, start, end);
	if (typed.length) {
		const size = typed.reduce((n, x) => n + x.size, 0);
		return chain(src, [...typed.map((x) => x.remove), ...(end - size > start ? [(s: EditSource) => removeMarked(s, start, end - size, marks, cells)] : [])]);
	}
	const steps: Edit[] = [];
	const { structure } = src;
	const keep = (cp: number) => steps.push((s) => rewriteFormatting(s, cp, cp + 1, withoutMarks(marks)));
	const notes = new Map<number, Edit>();
	for (const kind of ['footnotes', 'endnotes', 'comments'] as const) structure[kind].forEach((n, i) => notes.set(n.refCp, (s) => removeNote(s, kind, i)));
	const shapes = new Map(src.objects.floatingShapes.map((s) => [s.cp, s.spid]));
	const rows = new Map(allTables(structure.tables).flatMap((t) => t.rows.map((r) => {
		const base = src.ctx.extents[t.story].start;
		return [base + r.end, { table: t, row: r, start: base + r.start }] as const;
	})));
	const ends = new Map(cells ? allTables(structure.tables).flatMap((t) => t.rows.flatMap((r) => r.cells.map((c) => [src.ctx.extents[t.story].start + c.end, { table: t, cell: c }] as const))) : []);
	// An empty cell at the end of a row goes once its text has gone.
	const waiting: { readonly at: number; readonly step: Edit }[] = [];
	let at = end;
	// A row goes with its last cell.
	const whole = cells ? rows.get(end + 1) : undefined;
	if (whole && whole.start >= start) at = end + 1;
	while (at > start) {
		while (waiting.length && waiting.at(-1)!.at >= at) steps.push(waiting.pop()!.step);
		const cp = at - 1;
		const row = rows.get(at);
		if (row && row.start >= start) {
			const { table } = row;
			const from = src.ctx.extents[table.story].start + table.start;
			if (from >= start && src.ctx.extents[table.story].start + table.end === at) {
				steps.push((s) => new TableEditor(s, table).remove());
				at = from;
			} else {
				const n = table.rows.indexOf(row.row);
				// Rows below may be gone by now.
				steps.push((s) => {
					const now = allTables(s.structure.tables).find((t) => t.story === table.story && t.level === table.level && t.start === table.start) ?? refuse('stale-table');
					return new TableEditor(s, now).deleteRow(now.rows[n]!);
				});
				at = row.start;
			}
			continue;
		}
		const section = src.ctx.text[cp] === '\u000c' ? structure.sections.findIndex((s) => s.end === at) : -1;
		if (section >= 0 && section < structure.sections.length - 1) {
			steps.push((s) => deleteSectionBreak(s, section));
			at = cp;
			continue;
		}
		const p = paragraphAt(src, cp);
		const ending = ends.get(at);
		if (ending) {
			const { table, cell } = ending;
			const from = src.ctx.extents[table.story].start + cell.start;
			const join: Edit = (s) => joinCell(s, table.story, from, table.level) ?? rewriteFormatting(s, lastOfCell(s, table.story, from, table.level), lastOfCell(s, table.story, from, table.level) + 1, withoutMarks(marks));
			if (from < cp && from >= start) waiting.push({ at: from, step: join });
			else steps.push(join);
			at = cp;
			continue;
		}
		if ((cp === p.cpEnd - 1 && tableRole(p) !== 'none') || src.marks.has(cp) || src.guards.has(cp)) {
			keep(cp);
			at = cp;
			continue;
		}
		const note = notes.get(cp);
		if (note) {
			steps.push(note);
			at = cp;
			continue;
		}
		const shape = shapes.get(cp);
		if (shape !== undefined) {
			steps.push((s) => removeShape(s, cp, shape));
			at = cp;
			continue;
		}
		const mark = src.ctx.text[cp]!;
		if ('\u0013\u0014\u0015'.includes(mark)) {
			// A link put around text that was there before: only the field goes. Its start and end are separate changes.
			const around = src.fields.find((f) => (f.cpEnd === cp || f.cpSeparator === cp || f.cpBegin === cp) && f.cpBegin < start) ?? src.fields.find((f) => (f.cpSeparator === cp || f.cpBegin === cp) && f.cpEnd >= end);
			if (around) {
				if (around.cpSeparator !== undefined && allMarked(src, around.cpBegin, around.cpSeparator + 1, marks) && allMarked(src, around.cpEnd, around.cpEnd + 1, marks)) {
					steps.push((s) => unlinkField(s, around));
					at = Math.max(start, around.cpEnd === cp ? cp : around.cpBegin);
				} else {
					keep(cp);
					at = cp;
				}
				continue;
			}
		}
		// Text and paragraph marks up to the next thing that needs care.
		const field = src.fields.filter((f) => f.cpEnd === cp && f.cpBegin >= start).sort((a, b) => a.cpBegin - b.cpBegin)[0];
		let from = field ? field.cpBegin : cp;
		if (!field && src.ctx.text[cp] === '\r' && joinsTable(src, p)) {
			keep(cp);
			at = cp;
			continue;
		}
		while (!field && from > start) {
			const prev = from - 1;
			if (src.ctx.text.charCodeAt(prev) < 0x20 && !'\t\u000b\u001e\u001f'.includes(src.ctx.text[prev]!)) break;
			from = prev;
		}
		const to = at;
		steps.push((s) => {
			checkRemoval(s, from, to, false);
			return replaceText(s, from, to, '');
		});
		at = from;
	}
	steps.push(...waiting.reverse().map((x) => x.step));
	return chain(src, steps);
}

/** The cell of a table at this level that starts at `start`. */
function cellAt(src: EditSource, story: DocStoryId, start: number, level: number) {
	const base = src.ctx.extents[story].start;
	for (const table of allTables(src.structure.tables)) {
		if (table.story !== story || table.level !== level || base + table.start > start || base + table.end <= start) continue;
		for (const row of table.rows) {
			const cell = row.cells.find((c) => base + c.start === start);
			if (cell) return { table, row, cell, mark: base + cell.end - 1 };
		}
	}
	return refuse('stale-table');
}

const lastOfCell = (...where: Parameters<typeof cellAt>): number => cellAt(...where).mark;

function joinCell(...where: Parameters<typeof cellAt>): EditOutcome | undefined {
	const { table, row, cell } = cellAt(...where);
	return new TableEditor(where[0], table).dropCellEnd(row, cell);
}

/**
 * Remove one tracked change. A row goes as soon as its end is part of it, as in Word, and takes what stands in it along.
 */
function removeChange(src: EditSource, r: DocRevision, marks: ReadonlySet<number>, cleared = false): EditOutcome {
	if (!cleared && hasBookmarksIn(src, [[r.cpStart, r.cpEnd]])) return chain(src, [(s) => removeBookmarksIn(s, [[r.cpStart, r.cpEnd]]), (s) => removeChange(s, r, marks)]);
	const rows = markedRows(src, [r], cleared);
	if (!rows.length) return removeMarked(src, r.cpStart, r.cpEnd, marks, true);
	let { cpStart, cpEnd } = r;
	const follow = (step: Edit): Edit => (s) => {
		const out = step(s);
		for (const m of out.moves) {
			const moved = (cp: number) => (cp <= m.at ? cp : cp < m.at + m.removed ? m.at + m.inserted : cp + m.inserted - m.removed);
			cpStart = moved(cpStart);
			cpEnd = moved(cpEnd);
		}
		return out;
	};
	return chain(src, [...rows.map(follow), (s) => (cpEnd > cpStart ? removeChange(s, { ...r, cpStart, cpEnd }, marks, true) : unchanged(s))]);
}

/** Notes with a typed mark inside the range, the last one first. Their marks look like any other text. */
function typedNotes(src: EditSource, start: number, end: number): { size: number; remove: Edit }[] {
	return (['footnotes', 'endnotes'] as const).flatMap((kind) => src.structure[kind].flatMap((n, i) => {
		const size = n.refCp >= start && n.refCp < end ? customMark(src, kind, i)?.length ?? 0 : 0;
		return size && n.refCp + size <= end ? [{ size, at: n.refCp, remove: (s: EditSource) => removeNote(s, kind, i) }] : [];
	})).sort((a, b) => b.at - a.at);
}

/** Whether every character in the range has the mark that `marks` starts with. */
function allMarked(src: EditSource, from: number, to: number, marks: ReadonlySet<number>): boolean {
	const type = marks === INSERT_MARKS ? 'insert' : 'delete';
	const p = paragraphAt(src, from);
	const block = readBlock(src, p.cpStart, paragraphAt(src, to - 1).cpEnd);
	let at = p.cpStart;
	return block.runs.every((r) => {
		const start = at;
		at += r.length;
		return at <= from || start >= to || !r.length || isMarked(splitPrls(r.grpprl), type);
	});
}

/** Whether deleting the mark of `p` would join its text to a table. */
function joinsTable(src: EditSource, p: { cpStart: number; cpEnd: number }): boolean {
	const index = paragraphIndexAt(src, p.cpStart);
	const next = src.paragraphs[index + 1];
	return next !== undefined && depth(next) !== depth(src.paragraphs[index]!) && next.cpEnd > p.cpEnd;
}

const DOP = 31;

/** Whether Word records what its user edits (fRevMarking, [MS-DOC] 2.7.2). */
export const tracksChanges = (src: EditSource): boolean => {
	const at = src.ctx.pair(DOP);
	return at.lcb >= 8 && (src.ctx.table[at.fc + 5]! & 0x80) !== 0;
};

export function setTracksChanges(src: EditSource, value: unknown): EditOutcome {
	const at = src.ctx.pair(DOP);
	if (at.lcb < 82) return refuse('invalid-document');
	const dop = src.ctx.table.slice(at.fc, at.fc + at.lcb);
	const on = flag(value);
	// fLockRev: turning it off needs the password.
	if (!on && dop[7]! & 0x40) refuse('protected-document');
	dop[5] = (dop[5]! & 0x7f) | (on << 7);
	return { bytes: writeEdit(src, { tables: new Map([[DOP, dop]]) }), text: src.ctx.text, moves: [] };
}

/** Accept or reject one change. */
export function settleRevision(src: EditSource, r: DocRevision, accept: boolean): EditOutcome {
	const { cpStart, cpEnd } = r;
	storyAt(src, cpStart, cpEnd);
	switch (r.type) {
		case 'insert':
			return accept ? rewriteFormatting(src, cpStart, cpEnd, withoutMarks(INSERT_MARKS)) : removeChange(src, r, INSERT_MARKS);
		case 'delete':
			return accept ? removeChange(src, r, DELETE_MARKS) : rewriteFormatting(src, cpStart, cpEnd, withoutMarks(DELETE_MARKS));
		case 'characterFormat':
			return rewriteFormatting(src, cpStart, cpEnd, (g) => settle(g, 'character', accept));
		case 'paragraphFormat':
			if (r.numbering) return rewriteFormatting(src, cpStart, cpEnd, (g) => g, withoutNumberMarks);
			return rewriteFormatting(src, cpStart, cpEnd, (g) => g, (p) => settleParagraph(p, accept));
		case 'rowFormat': {
			const marks = [];
			for (let i = paragraphIndexAt(src, cpStart); i >= 0 && src.paragraphs[i] && src.paragraphs[i]!.cpStart < cpEnd; i++) marks.push(src.paragraphs[i]!.cpEnd - 1);
			return chain(src, marks.map((cp) => (s) => editRowMark(s, cp, (g) => settle(g, 'row', accept))));
		}
		case 'sectionFormat': {
			const index = src.structure.sections.findIndex((s) => s.start === cpStart);
			return editSepx(src, index, (g) => settle(g, 'section', accept));
		}
	}
}

/** Ranges of changes, with those that touch in one. */
function joined(changes: readonly DocRevision[]): [number, number][] {
	const out: [number, number][] = [];
	for (const r of [...changes].sort((a, b) => a.cpStart - b.cpStart)) {
		const last = out.at(-1);
		if (last && r.cpStart <= last[1]) last[1] = Math.max(last[1], r.cpEnd);
		else out.push([r.cpStart, r.cpEnd]);
	}
	return out;
}

/** Accept or reject every change, from the end of the document to its start. */
export function settleRevisions(src: EditSource, accept: boolean, cleared = false): EditOutcome {
	const all = listRevisions(src);
	const removes = (r: DocRevision) => r.type === (accept ? 'delete' : 'insert');
	const typed = all.filter(removes).flatMap((r) => (r.story === 'main' ? typedNotes(src, r.cpStart, r.cpEnd) : []));
	if (typed.length) return chain(src, [typed[0]!.remove, (s) => settleRevisions(s, accept, cleared)]);
	const gone = joined(all.filter(removes));
	if (!cleared && hasBookmarksIn(src, gone)) return chain(src, [(s) => removeBookmarksIn(s, gone), (s) => settleRevisions(s, accept, cleared)]);
	const rows = markedRows(src, all.filter(removes), cleared);
	if (rows.length) return chain(src, [...rows, (s) => settleRevisions(s, accept, true)]);
	const chosen = (types: readonly DocRevisionType[]) => {
		const ranges = all.filter((r) => types.includes(r.type));
		return ranges.length === 0 ? undefined : (from: number, to: number) => ranges.some((r) => r.cpStart < to && r.cpEnd > from);
	};
	const steps: Edit[] = settleNumbers(src);
	const row = all.filter((r) => r.type === 'rowFormat' || r.type === 'sectionFormat');
	for (const r of row) steps.push((s) => settleRevision(s, r, accept));
	// Marks and formatting change no positions, so all of them are settled in one pass over each story.
	const kept = chosen([accept ? 'insert' : 'delete']), character = chosen(['characterFormat']), paragraph = chosen(['paragraphFormat']);
	if (kept || character || paragraph) steps.push((s) => settleMarks(s, accept, all.filter((r) => !removes(r)), kept !== undefined || character !== undefined, paragraph));
	const removed = all.filter(removes).sort((a, b) => b.cpStart - a.cpStart);
	// Plain text inside paragraphs goes in one step per story; the rest needs care one by one.
	const simple = (r: DocRevision) => !/[\u0000-\u0008\u000c-\u001d]/u.test(src.ctx.text.slice(r.cpStart, r.cpEnd)) && !src.guards.has(r.cpStart);
	for (const r of removed.filter((x) => !simple(x))) {
		// The end of a link takes its start along, so look again.
		steps.push((s) => {
			const now = listRevisions(s).find((x) => x.type === r.type && x.cpStart === r.cpStart);
			return now ? settleRevision(s, now, accept) : unchanged(s);
		});
	}
	const texts = removed.filter(simple);
	if (texts.length) {
		steps.push((s) => {
			const story = (r: DocRevision) => STORY_ORDER.indexOf(r.story);
			// The steps before moved the text, so look again.
			const left = listRevisions(s).filter((r) => r.type === (accept ? 'delete' : 'insert') && !/[\u0000-\u0008\u000c-\u001d]/u.test(s.ctx.text.slice(r.cpStart, r.cpEnd)));
			const order = [...new Set(left.map(story))].sort((a, b) => b - a);
			return left.length ? chain(s, order.map((n) => (x) => writeSplices(x, left.filter((r) => story(r) === n).map((r) => ({ start: r.cpStart, end: r.cpEnd, text: '', runs: [] }))))) : unchanged(s);
		});
	}
	return steps.length ? chain(src, steps) : unchanged(src);
}

/**
 * Word removes a row when the mark at its end is inserted or deleted, whatever the marks of its cells and text say,
 * unless a table in it stays. One step takes all rows of a story. A row that cannot go stays, and the marks in it are settled one by one.
 */
function markedRows(src: EditSource, removed: readonly DocRevision[], cleared: boolean): Edit[] {
	const ranges = [...removed].sort((a, b) => a.cpStart - b.cpStart);
	const marked = (cp: number) => {
		let low = 0, high = ranges.length;
		while (low < high) {
			const middle = (low + high) >>> 1;
			if (ranges[middle]!.cpEnd <= cp) low = middle + 1;
			else high = middle;
		}
		return low < ranges.length && ranges[low]!.cpStart <= cp;
	};
	// A row with a table in it stays when the first row of that table does.
	const goes = (table: DocTable, r: DocTable['rows'][number]): boolean => marked(src.ctx.extents[table.story].start + r.end - 1)
		&& r.cells.every((c) => c.nestedTables.every((t) => !t.rows.length || goes(t, t.rows[0]!)));
	const chosen: { readonly table: DocTable; readonly rows: ReadonlySet<number> }[] = [];
	const visit = (tables: readonly DocTable[]) => {
		for (const table of tables) {
			const rows = new Set(table.rows.flatMap((r, n) => (goes(table, r) ? [n] : [])));
			if (rows.size) chosen.push({ table, rows });
			table.rows.forEach((r, n) => { if (!rows.has(n)) visit(r.cells.flatMap((c) => c.nestedTables)); });
		}
	};
	if (ranges.length) visit(src.structure.tables);
	if (!chosen.length) return [];
	const places = chosen.flatMap(({ table, rows }) => {
		const base = src.ctx.extents[table.story].start;
		return [...rows].map((n) => [base + table.rows[n]!.start, base + table.rows[n]!.end] as const);
	});
	if (!cleared) {
		const held = heldContent(src, places);
		if (hasBookmarksIn(src, places)) held.unshift((s) => removeBookmarksIn(s, places));
		if (held.length) return held;
	}
	return [...STORY_ORDER].reverse().flatMap((story) => {
		const parts = chosen.filter((x) => x.table.story === story).flatMap(({ table, rows }) => new TableEditor(src, table).removal(rows)).sort((a, b) => a.from - b.from);
		return parts.length ? [{ story, parts }] : [];
	}).map(({ parts }) => (s: EditSource) => writeParts(s, parts));
}

/** Steps that remove notes, comments and drawings anchored in these ranges, from the end; what cannot go stays. */
function heldContent(src: EditSource, ranges: readonly (readonly [number, number])[]): Edit[] {
	return anchorSteps(src, ranges).map((run) => (s) => {
		let out = unchanged(s);
		allowed(() => { out = run(s); });
		return out;
	});
}

function settleMarks(src: EditSource, accept: boolean, ranges: readonly DocRevision[], text: boolean, paragraph: ((from: number, to: number) => boolean) | undefined): EditOutcome {
	const start = Math.min(...ranges.map((r) => r.cpStart)), end = Math.max(...ranges.map((r) => r.cpEnd));
	const first = paragraphAt(src, start).cpStart, until = paragraphAt(src, end - 1).cpEnd;
	const block = readBlock(src, first, until);
	if (text) {
		const marks = accept ? INSERT_MARKS : DELETE_MARKS;
		const cuts = [...new Set(ranges.flatMap((r) => [r.cpStart, r.cpEnd]))].sort((a, b) => a - b);
		const runs: EditBlock['runs'] = [];
		const byType = (type: DocRevisionType) => ranges.filter((r) => r.type === type).sort((a, b) => a.cpStart - b.cpStart);
		const lists = { marks: byType(accept ? 'insert' : 'delete'), format: byType('characterFormat') };
		const cursor = { marks: 0, format: 0 };
		const inside = (kind: keyof typeof lists, cp: number) => {
			const list = lists[kind];
			while (cursor[kind] < list.length && list[cursor[kind]]!.cpEnd <= cp) cursor[kind]++;
			return cursor[kind] < list.length && list[cursor[kind]]!.cpStart <= cp;
		};
		let at = first, cut = 0;
		for (const r of block.runs) {
			const stop = at + r.length;
			while (at < stop) {
				while (cut < cuts.length && cuts[cut]! <= at) cut++;
				const to = Math.min(stop, cuts[cut] ?? stop);
				let { grpprl } = r;
				if (inside('marks', at)) grpprl = withoutMarks(marks)(grpprl);
				if (inside('format', at)) grpprl = settle(grpprl, 'character', accept);
				runs.push({ length: to - at, grpprl });
				at = to;
			}
		}
		block.runs = runs;
	}
	let at = first;
	block.paragraphs = block.paragraphs.map((p) => {
		const from = at;
		at += p.length;
		return paragraph?.(from, at) ? settleParagraph(p, accept) : p;
	});
	return { bytes: writeEdit(src, { content: { start: first, end: until, block } }), text: src.ctx.text, moves: [] };
}

export { AUTHORS, DELETE_MARKS, INSERT_MARKS };
