/**
 * Record changes to table rows and sections as tracked changes. As Word does,
 * the former properties stay, followed by who changed them and a wall; what
 * follows the wall is the change ([MS-DOC] 2.6.3 sprmTPropRMark and sprmTWall,
 * 2.6.4 sprmSPropRMark and sprmSWall).
 *
 * @module doc-edit-record-layout
 */
import { editRowMark, editSepx, newerRowProps, TABLE_PROPS } from './doc-edit-layout.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, joinPrls, prl, splitPrls } from './doc-edit-prl.js';
import type { RawPrl } from './doc-edit-prl.js';
import { splitWall, WALLS } from './doc-edit-revisions.js';
import { readBlock, paragraphAt } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { perCellDefault, RANGE_RECORDS } from './doc-edit-tap.js';

type Kind = 'row' | 'section';
type Step = (s: EditSource) => EditOutcome;

/** Session numbers of edits, which are no formatting. */
const NOISE: ReadonlySet<number> = new Set([0x7479, 0x703a]);
const DEFINITION = 0xd608, CELL_WIDTH = 0xd635;
/** Records that merge, split, add or remove cells. Word changes these without tracking them. */
const STRUCTURE: ReadonlySet<number> = new Set([0x5622, 0x7621, 0x5624, 0x5625, 0xd62b]);
const NO_LINES = Array.from({ length: 6 }, () => [0, 0, 0, 0xff, 0, 0, 0, 0]).flat();
/** Operands for properties a change takes away. */
const DEFAULTS: ReadonlyMap<number, readonly number[]> = new Map<number, readonly number[]>([
	[0x5400, [0, 0]], [0x548a, [0, 0]], [0x3403, [0]], [0x3466, [0]], [0x3404, [0]], [0x9407, [0, 0]],
	[0xf617, [3, 0, 0]], [0xf618, [3, 0, 0]], [0xf661, [3, 0, 0]],
	[0xd605, new Array<number>(24).fill(0)], [0xd613, NO_LINES], [0x740a, [0, 0, 0, 0]],
	[0x3011, [0]], [0x501c, [0, 0]], [0x7044, [0, 0, 0, 0]], [0x500b, [0, 0]], [0x3005, [1]], [0x3019, [0]], [0x301d, [0]], [0x300a, [0]],
]);
/** Widths of single columns, without effect once all columns are equal. */
const COLUMN_WIDTHS: ReadonlySet<number> = new Set([0xf203, 0xf204]);

const equal = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((v, i) => v === b[i]);
const isRow = (p: RawPrl) => ((p.opcode >>> 10) & 7) === 5;

/** Records that name edges after the cells. */
const WITH_EDGES: ReadonlySet<number> = new Set([0xd620, 0xd62f, 0xd632]);
const scope = (p: RawPrl) => p.bytes.subarray(0, p.bytes[1] === 0xd6 ? (WITH_EDGES.has(p.opcode) ? 6 : 5) : 4).join();

/** Which cells a row has and how they are merged. */
function shape(prls: readonly RawPrl[]): string {
	const b = prls.filter((p) => p.opcode === DEFINITION).at(-1)?.bytes;
	const merged = prls.filter((p) => STRUCTURE.has(p.opcode)).map((p) => p.bytes.join());
	if (!b) return String(merged);
	const count = b[4]!, from = 5 + (count + 1) * 2;
	return [count, ...Array.from({ length: count }, (_, i) => (b[from + i * 20] ?? 0) & 0x63), ...merged].join();
}

/** Another table style is no tracked change for Word either. Table Normal is the 12th style. */
const styleOf = (prls: readonly RawPrl[]) => prls.filter((p) => p.opcode === 0x563a).map((p) => p.bytes[2]! | (p.bytes[3]! << 8)).at(-1) ?? 11;

/** The list with its change recorded; undefined when nothing changed or Word would not track it. */
function record(kind: Kind, old: Uint8Array, next: Uint8Array, stamp: readonly number[]): Uint8Array | undefined {
	const { wall, marks } = WALLS[kind];
	const isMark = (p: RawPrl) => p.opcode === wall || (marks as readonly number[]).includes(p.opcode);
	const from = splitPrls(old), to = splitPrls(next);
	const mine = (p: RawPrl) => !isMark(p) && (kind === 'section' || isRow(p));
	const before = (splitWall(from, kind)?.before ?? from).filter((p) => !isMark(p));
	const formerly = before.filter((p) => mine(p) && !NOISE.has(p.opcode)), own = to.filter((p) => mine(p) && !NOISE.has(p.opcode));
	if (equal(joinPrls(from.filter((p) => mine(p) && !NOISE.has(p.opcode))), joinPrls(own))) return undefined;
	if (kind === 'row' && (shape(formerly) !== shape(own) || styleOf(formerly) !== styleOf(own))) return undefined;
	const codes = new Set(own.map((p) => p.opcode));
	const cells = own.filter((p) => p.opcode === DEFINITION).at(-1)?.bytes[4] ?? 0;
	const gone: Uint8Array[] = [];
	for (const p of formerly) {
		// Records for single cells add up, so each needs one for the same cells and edges that wins over it.
		if (RANGE_RECORDS.has(p.opcode) ? own.some((o) => scope(o) === scope(p)) : codes.has(p.opcode)) continue;
		if (COLUMN_WIDTHS.has(p.opcode) && codes.has(0x3005)) continue;
		// The new definition of the cells says how wide they are.
		if (p.opcode === CELL_WIDTH && codes.has(DEFINITION)) continue;
		const value = DEFAULTS.get(p.opcode) ?? perCellDefault(p.opcode, cells);
		if (!value) return undefined;
		gone.push(prl(p.opcode, ...(p.opcode >>> 13 === 6 ? [value.length] : []), ...value));
	}
	const changed = kind === 'row' ? own : own.filter((p) => !formerly.some((b) => equal(b.bytes, p.bytes)));
	const others = kind === 'row' ? to.filter((p) => !isRow(p)) : [];
	const mark = prl(marks[0], 7, 1, ...stamp);
	const kept = kind === 'row' ? before.filter(isRow) : before;
	return concatBytes([joinPrls(others), joinPrls(kept), ...(gone.length || changed.length ? [mark, prl(wall, 1), ...gone, joinPrls(changed)] : [])]);
}

const TABLE_WIDTH = 0xf614;
const widthOf = (prls: readonly RawPrl[]) => prls.filter((p) => p.opcode === TABLE_WIDTH).at(-1);

/** A row that has lost or got cells: Word keeps only what this did to the width of the table as a change, and accepts an earlier one. */
function recordCells(old: Uint8Array, next: Uint8Array, stamp: readonly number[]): Uint8Array {
	const { wall, marks } = WALLS.row;
	const isMark = (p: RawPrl) => p.opcode === wall || (marks as readonly number[]).includes(p.opcode);
	const to = splitPrls(next).filter((p) => !isMark(p));
	const before = widthOf(splitPrls(old)), after = widthOf(to);
	// Of what an earlier change set again only the last counts.
	const now = to.filter((p, i) => p.opcode !== TABLE_WIDTH && (RANGE_RECORDS.has(p.opcode) || !isRow(p) || !to.some((q, j) => j > i && q.opcode === p.opcode)));
	if (!after || (before && equal(before.bytes, after.bytes))) return joinPrls([...now, ...(after ? [after] : [])]);
	return concatBytes([joinPrls(now), ...(before ? [before.bytes] : []), prl(marks[0], 7, 1, ...stamp), prl(wall, 1), after.bytes]);
}

/** Steps that record the change of whole columns. `rows` holds the row marks before and after it. */
export function columnSteps(src: EditSource, next: EditSource, rows: readonly (readonly [number, number])[], stamp: readonly number[]): Step[] {
	return rows.flatMap(([was, cp]) => {
		const old = rowLists(src, was), now = rowLists(next, cp);
		if (now.every((g, i) => equal(g, old[i] ?? old.at(-1)!))) return [];
		const lists = now.map((g, i) => recordCells(old[i] ?? old.at(-1)!, g, stamp));
		let i = 0;
		return [(s: EditSource) => editRowMark(s, cp, (g) => lists[i++] ?? g)];
	});
}

/** The property lists of a row: that for old versions of Word and, when there is one, that for newer ones. */
function rowLists(src: EditSource, markCp: number): Uint8Array[] {
	const p = paragraphAt(src, markCp), stored = readBlock(src, p.cpStart, p.cpEnd).paragraphs[0]!;
	const prls = splitPrls((stored.expanded ?? stored).grpprl), pointer = prls.find((x) => x.opcode === TABLE_PROPS);
	return [joinPrls(prls.filter((x) => x !== pointer)), ...(pointer ? [newerRowProps(src, pointer)] : [])];
}

/** Steps that record how rows and sections differ between two states with the same text. */
export function layoutSteps(src: EditSource, next: EditSource, rowMarks: readonly number[], stamp: readonly number[]): Step[] {
	const steps: Step[] = [];
	for (const cp of rowMarks) {
		const old = rowLists(src, cp), now = rowLists(next, cp);
		const recorded = now.map((g, i) => record('row', old[i] ?? old.at(-1)!, g, stamp));
		if (recorded.at(-1) === undefined) continue;
		steps.push((s) => {
			let i = 0;
			return editRowMark(s, cp, (g) => recorded[i++] ?? g);
		});
	}
	const a = src.structure.sections, b = next.structure.sections;
	const listOf = (sprms: (typeof a)[number]['sprms']) => concatBytes(sprms.map((x) => prl(x.opcode, ...(x.opcode >>> 13 === 6 ? [x.operand.length] : []), ...x.operand)));
	if (a.length === b.length) b.forEach((section, i) => {
		const recorded = record('section', listOf(a[i]!.sprms), listOf(section.sprms), stamp);
		if (recorded) steps.push((s) => editSepx(s, i, () => recorded));
	});
	return steps;
}
