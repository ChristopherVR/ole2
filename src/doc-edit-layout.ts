/**
 * Section page setup (Sepx, [MS-DOC] 2.6.4), table row and cell properties
 * (TAP sprms of the row-end mark, 2.6.3) and the odd/even header switch.
 *
 * @module doc-edit-layout
 */
import { refuse } from './doc-edit-error.js';
import { borderOperand, colorRef, flag, integer } from './doc-edit-format.js';
import type { DocBorderInput, DocShadingInput } from './doc-edit-format-types.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, editGrpprl, joinPrls, prl, prl16, splitPrls } from './doc-edit-prl.js';
import type { PrlEdit } from './doc-edit-prl.js';
import { paragraphAt, readBlock, tailOffset, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import type { DocPageNumberFormat, DocSectionBreak } from './doc-sections.js';
import type { DocCellVerticalAlign, DocRowProps } from './doc-table-props.js';

/** Section page setup. Properties left out are unchanged; lengths are twips. */
export interface DocSectionFormatChange {
	breakType?: DocSectionBreak;
	pageWidthTwips?: number;
	pageHeightTwips?: number;
	/** Set the page width and height too when turning the page. */
	orientation?: 'portrait' | 'landscape';
	marginLeftTwips?: number;
	marginRightTwips?: number;
	/** Negative top and bottom margins are exact. */
	marginTopTwips?: number;
	marginBottomTwips?: number;
	gutterTwips?: number;
	headerDistanceTwips?: number;
	footerDistanceTwips?: number;
	/** Evenly spaced columns, 1 to 44. */
	columnCount?: number;
	columnSpacingTwips?: number;
	/** Uneven columns from left to right; sets the column count. The last spacing is ignored. */
	columns?: ReadonlyArray<{ widthTwips: number; spacingTwips?: number | undefined }>;
	lineBetweenColumns?: boolean;
	/** The first page uses its own header and footer. */
	titlePage?: boolean;
	pageNumberFormat?: Exclude<DocPageNumberFormat, 'other'>;
	/** First page number; `null` continues from the section before. */
	pageNumberStart?: number | null;
}

const BREAKS: readonly DocSectionBreak[] = ['continuous', 'newColumn', 'nextPage', 'evenPage', 'oddPage'];
const NUMBERS: readonly DocPageNumberFormat[] = ['decimal', 'upperRoman', 'lowerRoman', 'upperLetter', 'lowerLetter'];
const SECTION_LENGTHS = {
	pageWidthTwips: [0xb01f, 144, 31680], pageHeightTwips: [0xb020, 144, 31680], marginLeftTwips: [0xb021, 0, 31680],
	marginRightTwips: [0xb022, 0, 31680], marginTopTwips: [0x9023, -31680, 31680], marginBottomTwips: [0x9024, -31680, 31680],
	gutterTwips: [0xb025, 0, 31680], headerDistanceTwips: [0xb017, 0, 31680], footerDistanceTwips: [0xb018, 0, 31680],
	columnSpacingTwips: [0x900c, 0, 31680],
} as const;
const SECTION_KEYS = new Set([
	...Object.keys(SECTION_LENGTHS), 'breakType', 'orientation', 'columnCount', 'columns', 'lineBetweenColumns', 'titlePage', 'pageNumberFormat', 'pageNumberStart',
]);

function checkKeys(change: unknown, known: ReadonlySet<string>): void {
	if (change === null || typeof change !== 'object' || Object.keys(change).some((k) => !known.has(k))) refuse('invalid-formatting');
}

function choice<T>(list: readonly T[], value: T): number {
	const at = list.indexOf(value);
	return at < 0 ? refuse('invalid-formatting') : at;
}

/** Change one section's page setup. The new record is appended; other sections keep theirs. */
export function formatSection(src: EditSource, index: number, change: DocSectionFormatChange): EditOutcome {
	checkKeys(change, SECTION_KEYS);
	const { ctx } = src;
	const edits: PrlEdit[] = [];
	const set = (opcode: number, value: unknown, add: () => Uint8Array, remove: number[] = []) => {
		if (value !== undefined) edits.push({ remove: [opcode, ...remove], add: add() });
	};
	for (const [key, [opcode, min, max]] of Object.entries(SECTION_LENGTHS) as [keyof typeof SECTION_LENGTHS, readonly [number, number, number]][])
		set(opcode, change[key], () => prl16(opcode, integer(change[key], min, max)));
	set(0x3009, change.breakType, () => prl(0x3009, choice(BREAKS, change.breakType!)));
	set(0x301d, change.orientation, () => prl(0x301d, choice(['portrait', 'landscape'], change.orientation!) + 1));
	if (change.columns !== undefined) {
		if (!Array.isArray(change.columns) || change.columns.length < 1 || change.columns.length > 44 || change.columnCount !== undefined) refuse('invalid-formatting');
		const last = change.columns.length - 1;
		const widths = change.columns.map((c, i) => prl(0xf203, i, ...word(integer(c.widthTwips, 718, 31680))));
		const gaps = change.columns.slice(0, last).map((c, i) => prl(0xf204, i, ...word(integer(c.spacingTwips ?? 720, 0, 31680))));
		edits.push({ remove: [0x500b, 0x3005, 0xf203, 0xf204], add: concatBytes([prl16(0x500b, last), prl(0x3005, 0), ...widths, ...gaps]) });
	}
	set(0x500b, change.columnCount, () => concatBytes([prl16(0x500b, integer(change.columnCount, 1, 44) - 1), prl(0x3005, 1)]), [0x3005, 0xf203, 0xf204]);
	set(0x3019, change.lineBetweenColumns, () => prl(0x3019, flag(change.lineBetweenColumns)));
	set(0x300a, change.titlePage, () => prl(0x300a, flag(change.titlePage)));
	set(0x300e, change.pageNumberFormat, () => prl(0x300e, choice(NUMBERS, change.pageNumberFormat!)));
	if (change.pageNumberStart === null) edits.push({ remove: [0x3011, 0x501c, 0x7044] });
	else set(0x501c, change.pageNumberStart, () => concatBytes([prl(0x3011, 1), prl16(0x501c, integer(change.pageNumberStart, 0, 0x7fff))]), [0x3011, 0x7044]);
	if (!edits.length) return { bytes: src.bytes, text: ctx.text, moves: [] };

	const plc = ctx.plc(6, 12) ?? refuse('no-sections');
	const table = ctx.table.slice(ctx.pair(6).fc, ctx.pair(6).fc + ctx.pair(6).lcb);
	const slot = plc.dataAt(index) - ctx.pair(6).fc + 2;
	const at = new DataView(table.buffer).getUint32(slot, true);
	let old: Uint8Array = new Uint8Array(0);
	if (at !== 0xffffffff) {
		if (at + 2 > ctx.word.length) return refuse('invalid-document');
		const cb = ctx.word[at]! | (ctx.word[at + 1]! << 8);
		if (at + 2 + cb > ctx.word.length) return refuse('invalid-document');
		old = ctx.word.subarray(at + 2, at + 2 + cb);
	}
	const grpprl = editGrpprl(old, edits);
	if (grpprl.length > 0x7ffd) refuse('formatting-too-large');
	new DataView(table.buffer).setUint32(slot, tailOffset(ctx), true);
	const tail = concatBytes([Uint8Array.of(...word(grpprl.length)), grpprl]);
	return { bytes: writeEdit(src, { tail, tables: new Map([[6, table]]) }), text: ctx.text, moves: [] };
}

const word = (v: number): number[] => [v & 255, (v >> 8) & 255];

/** Use separate headers and footers for odd and even pages (Dop.fFacingPages). */
export function setFacingPages(src: EditSource, value: boolean): EditOutcome {
	const { ctx } = src;
	const at = ctx.pair(31);
	if (at.lcb < 1 || at.fc > ctx.table.length - at.lcb) return refuse('invalid-document');
	const dop = ctx.table.slice(at.fc, at.fc + at.lcb);
	dop[0] = (dop[0]! & ~1) | flag(value);
	return { bytes: writeEdit(src, { tables: new Map([[31, dop]]) }), text: ctx.text, moves: [] };
}

/** Table row properties. Properties left out are unchanged. */
export interface DocRowFormatChange {
	alignment?: 'left' | 'center' | 'right';
	/** Repeat the row at the top of each page. */
	isHeader?: boolean;
	cantSplit?: boolean;
	/** 0 for automatic height. */
	heightTwips?: number;
	/** How {@link heightTwips} applies; `atLeast` when left out. */
	heightRule?: 'atLeast' | 'exact';
}

/** Table cell properties; `null` removes a border or the shading. */
export interface DocCellFormatChange {
	verticalAlign?: DocCellVerticalAlign;
	shading?: DocShadingInput | null;
	borders?: { [K in keyof DocRowProps['cells'][number]['borders']]?: DocBorderInput | null };
}

const TABLE_PROPS = 0x646b;
const MAX_PRC = 0x3fa2;
/** Longest paragraph formatting kept in the formatting page itself. */
const MAX_INLINE = 440;

/**
 * Apply `edit` to the TAP grpprl on a row-end mark. Since Word 2002 that mark
 * usually starts with sprmPTableProps: newer versions read the row from the
 * PrcData it points to in the `Data` stream and ignore what follows, older ones
 * do the reverse (2.6.2). Both copies get the change; the old PrcData stays,
 * as copied rows may share it.
 */
function editRowMark(src: EditSource, markCp: number, edit: (grpprl: Uint8Array) => Uint8Array): EditOutcome {
	const p = paragraphAt(src, markCp);
	const block = readBlock(src, p.cpStart, p.cpEnd);
	const stored = block.paragraphs[0]!;
	const full = stored.expanded ?? stored;
	let { data } = src.ctx;
	/** Append a PrcData and return its offset. */
	const store = (grpprl: Uint8Array): number[] => {
		if (!data) return refuse('formatting-too-large');
		if (grpprl.length > MAX_PRC) refuse('formatting-too-large');
		const at = data.length;
		data = concatBytes([data, Uint8Array.of(...word(grpprl.length)), grpprl]);
		return [at & 255, (at >>> 8) & 255, (at >>> 16) & 255, at >>> 24];
	};
	const prls = splitPrls(full.grpprl);
	const pointer = prls.find((x) => x.opcode === TABLE_PROPS);
	let { istd } = full;
	let grpprl = edit(joinPrls(prls.filter((x) => x !== pointer)));
	if (pointer) {
		const at = new DataView(pointer.bytes.buffer, pointer.bytes.byteOffset).getUint32(2, true);
		if (!data || at + 2 > data.length) return refuse('unreadable-row');
		const cb = data[at]! | (data[at + 1]! << 8);
		if (cb < 10 || cb > MAX_PRC || at + 2 + cb > data.length) return refuse('unreadable-row');
		const current = data.subarray(at + 2, at + 2 + cb);
		// A chain to further PrcData is allowed but not written by Word.
		if (splitPrls(current).some((x) => x.opcode === TABLE_PROPS || x.opcode === 0x6646)) return refuse('unreadable-row');
		grpprl = concatBytes([prl(TABLE_PROPS, ...store(edit(current))), grpprl]);
	}
	if (grpprl.length > MAX_INLINE && data) {
		grpprl = prl(0x6646, ...store(concatBytes([prl16(0x4600, istd), grpprl])));
		istd = 0;
	}
	block.paragraphs = [{ length: stored.length, istd, grpprl }];
	return {
		bytes: writeEdit(src, { content: { start: p.cpStart, end: p.cpEnd, block }, ...(data ? { data } : {}) }),
		text: src.ctx.text, moves: [],
	};
}

export function formatRow(src: EditSource, markCp: number, change: DocRowFormatChange): EditOutcome {
	checkKeys(change, new Set(['alignment', 'isHeader', 'cantSplit', 'heightTwips', 'heightRule']));
	const edits: PrlEdit[] = [];
	if (change.alignment !== undefined) {
		const jc = choice(['left', 'center', 'right'], change.alignment);
		edits.push({ remove: [0x5400, 0x548a], add: concatBytes([prl16(0x5400, jc), prl16(0x548a, jc)]) });
	}
	if (change.isHeader !== undefined) edits.push({ remove: [0x3404], add: prl(0x3404, flag(change.isHeader)) });
	if (change.cantSplit !== undefined) {
		const v = flag(change.cantSplit);
		edits.push({ remove: [0x3403, 0x3466], add: concatBytes([prl(0x3403, v), prl(0x3466, v)]) });
	}
	if (change.heightTwips !== undefined) {
		const height = integer(change.heightTwips, 0, 31680);
		if (change.heightRule !== undefined) choice(['atLeast', 'exact'], change.heightRule);
		edits.push({ remove: [0x9407], add: prl16(0x9407, change.heightRule === 'exact' ? -height : height) });
	} else if (change.heightRule !== undefined) refuse('invalid-formatting');
	if (!edits.length) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	return editRowMark(src, markCp, (grpprl) => editGrpprl(grpprl, edits));
}

/** sprmTDefTableShdRaw and its continuations (22 cells each) win over sprmTSetShd in Word, so their entries change too. */
function patchRawShading(p: { opcode: number; bytes: Uint8Array }, first: number, limit: number, shd: readonly number[]): Uint8Array {
	if (p.opcode < 0xd670 || p.opcode > 0xd672) return p.bytes;
	const out = p.bytes.slice();
	const base = (p.opcode - 0xd670) * 22;
	for (let cell = Math.max(first, base); cell < limit; cell++) {
		const at = 3 + (cell - base) * 10;
		if (at + 10 > out.length) break;
		out.set(shd, at);
	}
	return out;
}

const EDGE_BITS = { top: 1, left: 2, bottom: 4, right: 8 } as const;

/** Format the cells with definition indexes `[first, limit)` of a row. */
export function formatCell(src: EditSource, markCp: number, first: number, limit: number, change: DocCellFormatChange): EditOutcome {
	checkKeys(change, new Set(['verticalAlign', 'shading', 'borders']));
	const added: Uint8Array[] = [];
	let shd: number[] | undefined;
	if (change.verticalAlign !== undefined) added.push(prl(0xd62c, 3, first, limit, choice(['top', 'center', 'bottom'], change.verticalAlign)));
	if (change.shading !== undefined) {
		const s = change.shading;
		shd = s === null ? [0, 0, 0, 0xff, 0, 0, 0, 0xff, 0, 0]
			: [...colorRef(s.foreground), ...colorRef(s.background), ...word(integer(s.pattern, 0, 62))];
		added.push(prl(0xd62d, 12, first, limit, ...shd));
	}
	if (change.borders !== undefined) {
		checkKeys(change.borders, new Set(Object.keys(EDGE_BITS)));
		for (const [edge, bit] of Object.entries(EDGE_BITS) as [keyof typeof EDGE_BITS, number][]) {
			const b = change.borders[edge];
			if (b !== undefined) added.push(prl(0xd62f, 11, first, limit, bit, ...(b === null ? [0, 0, 0, 0xff, 0, 0, 0, 0] : borderOperand(b))));
		}
	}
	if (!added.length) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	return editRowMark(src, markCp, (grpprl) => {
		// A record for exactly the same cells (and edge) is replaced, so repeated changes do not pile up.
		const head = (b: Uint8Array) => b.subarray(0, b[0] === 0x2f ? 6 : 5).join();
		const fresh = new Set(added.map(head));
		const kept = splitPrls(grpprl).filter((p) => !fresh.has(head(p.bytes)));
		return concatBytes([...kept.map((p) => (shd ? patchRawShading(p, first, limit, shd) : p.bytes)), ...added]);
	});
}
