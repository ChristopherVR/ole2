/**
 * Protection of sheets and of the order of the sheets: reads and writes it, and tells which
 * changes Excel does not let its user make. Protection is no encryption; without
 * `enforceProtection` this package changes protected sheets like any other.
 *
 * The rules were compared with Excel 16, one permission at a time.
 *
 * @module legacy-excel-protection
 */
import { xorVerifier } from './encryption/ciphers.js';
import type { DeclaredChange } from './legacy-excel-edit-verify.js';
import { insertTail } from './legacy-excel-layout-edit.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec, type XlsSubstream } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type { XlsCell, XlsRange, XlsSheet, XlsWorkbook } from './legacy-excel-workbook-types.js';

/** What users may do on a protected sheet, in the order of the bits of `EnhancedProtection` (MS-XLS 2.5.104). */
const ACTIONS = [
	'editObjects', 'editScenarios', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks',
	'deleteColumns', 'deleteRows', 'selectLockedCells', 'sort', 'filter', 'pivotTables', 'selectUnlockedCells',
] as const;
export type XlsProtectedAction = (typeof ACTIONS)[number];

/** Cells that stay editable on a protected sheet, for everyone or with a password. */
export interface XlsProtectionRange {
	name: string;
	ranges: XlsRange[];
	/** Hash of the password, when there is one. */
	passwordHash?: string;
	/** Windows users may edit the range without a password. */
	users?: boolean;
}

export interface XlsSheetProtection {
	/** Hash of the password; many passwords have the same one. */
	passwordHash?: string;
	/** Actions that remain possible. */
	allowed?: XlsProtectedAction[];
	/** Cells that remain editable. */
	ranges?: XlsProtectionRange[];
}

export interface XlsProtectInput {
	/** ANSI characters, at most 255. Without one, everybody can remove the protection. */
	password?: string;
	/** Actions that remain possible; selecting cells unless given. */
	allow?: readonly XlsProtectedAction[];
	/** Locked cells that remain editable, for everyone or with a password; keeps the present ranges unless given. */
	ranges?: readonly { name: string; ranges: readonly XlsRange[]; password?: string }[];
}

const PROTECT = 0x0012;
const PASSWORD = 0x0013;
const OBJECTS = 0x0063;
const SCENARIOS = 0x00dd;
const FEATURE_HEADER = 0x0867;
const FEATURE = 0x0868;
/** `ISFPROTECTION`: the shared feature is protection. */
const KIND = 2;
const USUAL: readonly XlsProtectedAction[] = ['selectLockedCells', 'selectUnlockedCells'];
const EDIT = 'sheet-is-protected';

const hex = (hash: number): string => hash.toString(16).toUpperCase().padStart(4, '0');
export function protectionHash(password: string): string {
	if (typeof password !== 'string' || !password || password.length > 255 || needsWide(password)) refuse('invalid-password');
	return hex(xorVerifier([...password].map((char) => char.charCodeAt(0))));
}
const isProtection = ({ op, data }: XlsRec): boolean => (op === FEATURE_HEADER || op === FEATURE) && data.length >= 14 && viewOf(data).getUint16(12, true) === KIND;

/** Collects the records of one sheet while it is read. */
export class ProtectionReader {
	#on = false;
	#objects = false;
	#scenarios = false;
	#hash = 0;
	#rights: number | undefined;
	readonly #ranges: XlsProtectionRange[] = [];

	/** Whether the record is about protection. */
	add(op: number, data: Uint8Array): boolean {
		const flag = data.length >= 2 ? viewOf(data).getUint16(0, true) : 0;
		if (op === PROTECT) this.#on = flag !== 0;
		else if (op === OBJECTS) this.#objects = flag !== 0;
		else if (op === SCENARIOS) this.#scenarios = flag !== 0;
		else if (op === PASSWORD) this.#hash = flag;
		else if (!isProtection({ op, data })) return false;
		else if (op === FEATURE_HEADER) {
			if (data.length >= 23) this.#rights = viewOf(data).getUint32(19, true);
		} else {
			const range = readRange(data);
			if (range) this.#ranges.push(range);
		}
		return true;
	}
	finish(): XlsSheetProtection | undefined {
		if (!this.#on && !this.#hash) return undefined;
		const rights = this.#rights ?? (1 << 10) | (1 << 14);
		const allowed = ACTIONS.filter((action, bit) =>
			action === 'editObjects' ? !this.#objects : action === 'editScenarios' ? !this.#scenarios : ((rights >>> bit) & 1) !== 0,
		);
		return {
			...(this.#hash ? { passwordHash: hex(this.#hash) } : {}),
			allowed,
			...(this.#ranges.length ? { ranges: this.#ranges } : {}),
		};
	}
}

/** `Feat` with `FeatProtection` (MS-XLS 2.4.112 and 2.5.113). */
function readRange(data: Uint8Array): XlsProtectionRange | undefined {
	const r = new ByteReader(data, 19);
	const count = r.u16();
	if (!count || data.length < 27 + count * 8 + 11) return undefined;
	r.skip(6);
	const ranges = Array.from({ length: count }, () => {
		const [firstRow, lastRow, firstCol, lastCol] = [r.u16(), r.u16(), r.u16(), r.u16()];
		return { firstRow, lastRow, firstCol, lastCol };
	});
	const users = (r.u32() & 1) !== 0;
	const hash = r.u32() & 0xffff;
	return { name: r.xlString(), ranges, ...(hash ? { passwordHash: hex(hash) } : {}), ...(users ? { users } : {}) };
}

/** Protect a sheet, or with `null` remove its protection. */
export function protectSheet(sheet: XlsSubstream, input: XlsProtectInput | null): void {
	const { records } = sheet;
	const flags = new Set([PROTECT, PASSWORD, OBJECTS, SCENARIOS]);
	let depth = 0;
	sheet.records = records.filter((record) => {
		if (record.op === 0x0809) depth++;
		if (record.op === 0x000a) depth--;
		if (depth !== 1) return true;
		return !flags.has(record.op) && !(isProtection(record) && (record.op === FEATURE_HEADER || input?.ranges !== undefined));
	});
	if (!input) return;
	const allowed = new Set(input.allow ?? USUAL);
	if ([...allowed].some((action) => !ACTIONS.includes(action))) refuse('invalid-protection');
	const hash = input.password === undefined ? 0 : parseInt(protectionHash(input.password), 16);
	const flag = (op: number, value = 1): XlsRec => rec(op, new ByteWriter().u16(value).done());
	const at = sheet.records.findIndex(({ op }) => [0x0055, 0x007d, 0x0200].includes(op));
	if (at < 0) refuse('malformed-records');
	sheet.records.splice(
		at,
		0,
		flag(PROTECT),
		...(allowed.has('editScenarios') ? [] : [flag(SCENARIOS)]),
		...(allowed.has('editObjects') ? [] : [flag(OBJECTS)]),
		...(hash ? [flag(PASSWORD, hash)] : []),
	);
	const rights = ACTIONS.reduce((sum, action, bit) => sum | (allowed.has(action) ? 1 << bit : 0), 0);
	const head = (op: number): ByteWriter => new ByteWriter().u16(op).bytes(new Uint8Array(10)).u16(KIND);
	insertHead(sheet, rec(FEATURE_HEADER, head(FEATURE_HEADER).u8(1).u32(0xffffffff).u32(rights).done()));
	const names = new Set<string>();
	const ranges = (input.ranges ?? []).map(({ name, ranges: areas, password }) => {
		if (typeof name !== 'string' || !name || name.length > 255 || names.has(name.toLowerCase())) refuse('invalid-protection-range');
		names.add(name.toLowerCase());
		if (!areas.length || areas.length > 1024 || areas.some((area) => !isRange(area))) refuse('invalid-protection-range');
		const body = head(FEATURE).u8(0).u32(0).u16(areas.length).u32(0).u16(0);
		for (const area of areas) body.u16(area.firstRow).u16(area.lastRow).u16(area.firstCol).u16(area.lastCol);
		const wide = needsWide(name);
		body.u32(0).u32(password === undefined ? 0 : parseInt(protectionHash(password), 16)).u16(name.length).u8(wide ? 1 : 0).chars(name, wide);
		if (body.length > 8224) refuse('invalid-protection-range');
		return rec(FEATURE, body.done());
	});
	if (ranges.length) insertTail(sheet, FEATURE, ranges);
}
/** The header comes before the ranges it announces. */
function insertHead(sheet: XlsSubstream, header: XlsRec): void {
	const at = sheet.records.findIndex(({ op }) => op === FEATURE);
	if (at >= 0) sheet.records.splice(at, 0, header);
	else insertTail(sheet, FEATURE_HEADER, [header]);
}
const isRange = ({ firstRow, lastRow, firstCol, lastCol }: XlsRange): boolean =>
	[firstRow, lastRow, firstCol, lastCol].every((value) => Number.isInteger(value) && value >= 0) && firstRow <= lastRow && lastRow < 65536 && firstCol <= lastCol && lastCol < 256;

/** Protect the order, names and visibility of the sheets, or with `null` stop doing so. */
export function protectStructure(globals: XlsRec[], password: string | null | undefined): void {
	const set = (op: number, value: number): void => {
		const data = new ByteWriter().u16(value).done();
		const at = globals.findIndex((record) => record.op === op);
		if (at >= 0) globals[at]!.data = data;
		else {
			const after = globals.findIndex((record) => record.op === (op === PASSWORD ? PROTECT : 0x0019));
			if (after < 0) refuse('malformed-records');
			globals.splice(after + 1, 0, rec(op, data));
		}
	};
	set(PROTECT, password === null ? 0 : 1);
	set(PASSWORD, password ? parseInt(protectionHash(password), 16) : 0);
}
export const structureHash = (globals: readonly XlsRec[]): string | undefined => {
	const data = globals.find(({ op }) => op === PASSWORD)?.data;
	const hash = data && data.length >= 2 ? viewOf(data).getUint16(0, true) : 0;
	return hash ? hex(hash) : undefined;
};

/** Objects a user can change although the sheet is protected (`fLocked` of `FtCmo` is off). */
export function unlockedObjects(records: readonly XlsRec[]): Set<number> {
	const out = new Set<number>();
	for (const { op, data } of records)
		if (op === 0x005d && data.length >= 10 && !(viewOf(data).getUint16(8, true) & 1)) out.add(viewOf(data).getUint16(6, true));
	return out;
}

export interface ProtectionContext {
	/** Unlocked objects of a sheet. */
	objects: (sheet: number) => ReadonlySet<number>;
	/** Whether the password of a range was given. */
	opened: (sheet: number, range: string) => boolean;
}

/** The first change that Excel would not let a user make; undefined when there is none. */
export function protectionBreach(before: XlsWorkbook, after: XlsWorkbook, change: DeclaredChange, context: ProtectionContext): string | undefined {
	const order = change.order ?? before.sheets.map((_, index) => index);
	if (before.structureLocked) {
		const look = ({ name, state, tabColor }: XlsSheet): string => JSON.stringify([name, state, tabColor]);
		if (before.sheets.length !== after.sheets.length || before.sheets.some((sheet, i) => order[i] !== i || look(sheet) !== look(after.sheets[i]!)))
			return 'structure-is-protected';
	}
	for (const [index, sheet] of before.sheets.entries()) {
		const target = order[index];
		if (!sheet.protection || target === undefined) continue;
		if (sheetBreach(before, after, sheet, after.sheets[target]!, index, change, context)) return EDIT;
	}
	return undefined;
}

const differ = (a: unknown, b: unknown): boolean => JSON.stringify(a) !== JSON.stringify(b);

function sheetBreach(before: XlsWorkbook, after: XlsWorkbook, a: XlsSheet, b: XlsSheet, index: number, change: DeclaredChange, context: ProtectionContext): boolean {
	const allowed = new Set(a.protection!.allowed);
	const may = (action: XlsProtectedAction): boolean => allowed.has(action);
	const open = (a.protection!.ranges ?? []).filter((range) => !range.passwordHash || context.opened(index, range.name)).flatMap(({ ranges }) => ranges);
	const within = (row: number, col: number): boolean => open.some((area) => row >= area.firstRow && row <= area.lastRow && col >= area.firstCol && col <= area.lastCol);
	const rowFormats = new Map(a.rows.flatMap(({ row, xf }) => (xf === undefined ? [] : [[row, xf] as const])));
	const formatOf = (row: number, col: number): number => rowFormats.get(row) ?? a.columns.find(({ firstCol, lastCol }) => col >= firstCol && col <= lastCol)?.xf ?? 15;
	const locked = (xf: number): boolean => before.xfs[xf]?.locked ?? true;
	/** Whether what a user types may go into a cell. */
	const writable = (row: number, col: number, cell: XlsCell | undefined): boolean => !locked(cell?.xf ?? formatOf(row, col)) || within(row, col);

	const moved = change.formulas !== undefined || change.order !== undefined;
	const shown = ({ value, formula, formulaUndecoded, arrayRange, richText }: XlsCell): string => JSON.stringify([value, moved ? undefined : formula, formulaUndecoded, arrayRange, richText]);
	const cells = new Map(b.cells.map((cell) => [cell.row * 256 + cell.col, cell]));
	const seen = new Set<number>();
	for (const old of [...a.cells, ...b.cells]) {
		const key = old.row * 256 + old.col;
		if (seen.has(key)) continue;
		seen.add(key);
		const cell = old === cells.get(key) ? undefined : old;
		const next = cells.get(key);
		if (cell && next && cell.xf === next.xf && Object.is(cell.value, next.value) && shown(cell) === shown(next)) continue;
		// A table on a protected sheet writes in locked cells too.
		if (change.pivots && may('pivotTables')) continue;
		const content = cell ? !next || shown(cell) !== shown(next) : next!.value !== null || next!.formula !== undefined;
		if (content && !writable(old.row, old.col, cell)) return true;
		if (!next || (!cell && content)) continue;
		const format = cell?.xf ?? formatOf(old.row, old.col);
		if (format === next.xf) continue;
		const [from, to] = [before.xfs[format], after.xfs[next.xf]];
		if (!may('formatCells') || from?.locked !== to?.locked || from?.hidden !== to?.hidden) return true;
	}

	if (differ(a.columns, b.columns) || a.standardWidth !== b.standardWidth || a.defaultColWidth !== b.defaultColWidth) if (!may('formatColumns')) return true;
	const rows = (sheet: XlsSheet) => sheet.rows.filter((row) => row.customHeight || row.hidden || row.xf !== undefined || row.outlineLevel).sort((x, y) => x.row - y.row);
	const filtered = a.autoFilter !== undefined && b.autoFilter !== undefined && differ(a.autoFilter, b.autoFilter);
	if (filtered && (!may('filter') || differ(a.autoFilter!.range, b.autoFilter!.range))) return true;
	if ((a.autoFilter === undefined) !== (b.autoFilter === undefined) && (!a.autoFilter || !may('filter'))) return true;
	if (differ(rows(a), rows(b)) && !may('formatRows') && !(differ(a.autoFilter, b.autoFilter) && may('filter'))) return true;
	if (differ(a.merges, b.merges) || differ(a.dataValidations, b.dataValidations) || differ(a.lists, b.lists) || differ(a.queries, b.queries)) return !moved;
	if (differ(a.conditionalFormats, b.conditionalFormats) && !moved && !may('formatCells')) return true;
	if (differ(a.phoneticRanges, b.phoneticRanges) && !may('formatCells')) return true;
	if (differ(a.pivotTables, b.pivotTables) && !moved && !may('pivotTables')) return true;
	if (differ(a.hyperlinks, b.hyperlinks)) {
		const known = new Set(a.hyperlinks.map((link) => JSON.stringify(link)));
		const kept = new Set(b.hyperlinks.map((link) => JSON.stringify(link)));
		const touched = [...b.hyperlinks.filter((link) => !known.has(JSON.stringify(link))), ...a.hyperlinks.filter((link) => !kept.has(JSON.stringify(link)))];
		if (touched.length && !may('insertHyperlinks')) return true;
		const at = new Map(a.cells.map((cell) => [cell.row * 256 + cell.col, cell]));
		for (const { range: { firstRow, lastRow, firstCol, lastCol } } of touched)
			for (let row = firstRow; row <= lastRow; row++)
				for (let col = firstCol; col <= lastCol; col++) if (!writable(row, col, at.get(row * 256 + col))) return true;
	}
	if (may('editObjects') || moved) return false;
	if (differ(a.comments, b.comments)) return true;
	const free = context.objects(index);
	return (['pictures', 'charts', 'shapes', 'controls', 'oleObjects'] as const).some((key) => {
		const list = (sheet: XlsSheet): Map<number, string> => new Map((sheet[key] as { id: number }[]).map((item) => [item.id, JSON.stringify(item)]));
		const [old, now] = [list(a), list(b)];
		return [...now.keys()].some((id) => !old.has(id)) || [...old].some(([id, text]) => text !== now.get(id) && !free.has(id));
	});
}
