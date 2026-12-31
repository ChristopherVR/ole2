/**
 * Adds and removes hyperlinks, data validation and conditional formats over an
 * `XlsWorkbookEditor`. Existing records are never rewritten, only removed, so
 * rules this package does not decode keep their exact bytes.
 *
 * @module legacy-excel-rules-edit
 */
import { compileFormula } from './legacy-excel-formula-compile.js';
import { inRange } from './legacy-excel-cell-table.js';
import { buildPreset, type PresetRule } from './legacy-excel-condition-presets.js';
import { topParameters, writeVisuals } from './legacy-excel-condition-visuals.js';
import { insertTail, replaceTail } from './legacy-excel-layout-edit.js';
import { formulaSpans, ptgTokens } from './legacy-excel-ptg-rewrite.js';
import {
	ByteWriter,
	MAX_RECORD_DATA,
	needsWide,
	rec,
	refuse,
	viewOf,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import type { EncodedColor, XlsColorInput } from './legacy-excel-style-editor.js';
import { checkRange, overlaps, type XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import {
	XLS_COMPARISONS,
	XLS_ERROR_STYLES,
	XLS_VALIDATION_TYPES,
} from './legacy-excel-workbook-rules.js';
import { XLS_BORDER_STYLES, XLS_FILL_PATTERNS } from './legacy-excel-workbook-styles.js';
import type {
	XlsConditionalRule,
	XlsDataValidation,
	XlsDifferentialStyle,
	XlsHyperlink,
	XlsRange,
} from './legacy-excel-workbook-types.js';

const HLINK = 0x01b8;
const HLINKTOOLTIP = 0x0800;
const DVAL = 0x01b2;
const DV = 0x01be;
const CONDFMT = 0x01b0;
const CF = 0x01b1;
const CONDFMT12 = 0x0879;
const CF12 = 0x087a;
const CFEX = 0x087b;
const MAX_SQREF = 432;

const HLINK_CLASS = 'd0c9ea79f9bace118c8200aa004ba90b';
const URL_MONIKER = 'e0c9ea79f9bace118c8200aa004ba90b';
const FILE_MONIKER = '0303000000000000c000000000000046';

const hex = (text: string): Uint8Array =>
	Uint8Array.from({ length: text.length / 2 }, (_, i) => parseInt(text.slice(i * 2, i * 2 + 2), 16));

function text(value: unknown, max: number, reason: string): string {
	if (typeof value !== 'string' || value.length > max || value.includes('\u0000')) refuse(reason);
	return value;
}

/** `HyperlinkString`: length with terminator, then UTF-16. */
function linkString(out: ByteWriter, value: string): void {
	out.u32(value.length + 1).chars(`${value}\u0000`, true);
}

const refBytes = (out: ByteWriter, { firstRow, lastRow, firstCol, lastCol }: XlsRange): ByteWriter =>
	out.u16(firstRow).u16(lastRow).u16(firstCol).u16(lastCol);

const refKey = (data: Uint8Array, at: number): string => data.subarray(at, at + 8).join(',');

export type XlsHyperlinkInput = Omit<XlsHyperlink, 'range'>;

/** `HLINK` (MS-XLS 2.4.140, MS-OSHARED 2.3.7.1) and its tooltip. */
function hyperlinkRecords(range: XlsRange, link: XlsHyperlinkInput): XlsRec[] {
	const target = link.target === undefined ? undefined : text(link.target, 2083, 'invalid-hyperlink');
	const location = link.location ? text(link.location, 2083, 'invalid-hyperlink') : undefined;
	if (!target && !location) refuse('invalid-hyperlink');
	const url = target !== undefined && /^[a-z][a-z0-9+.-]+:/i.test(target);
	const out = refBytes(new ByteWriter(), range).bytes(hex(HLINK_CLASS)).u32(2);
	const absolute = url || (target !== undefined && /^\\\\/.test(target));
	out.u32(
		(target ? 0x01 : 0) |
			(absolute ? 0x02 : 0) |
			(location ? 0x08 : 0) |
			(link.display ? 0x14 : 0),
	);
	if (link.display) linkString(out, text(link.display, 2083, 'invalid-hyperlink'));
	if (target && url) {
		out
			.bytes(hex(URL_MONIKER))
			.u32((target.length + 1) * 2)
			.chars(`${target}\u0000`, true);
	} else if (target) {
		// A relative path stores how many folders it climbs; the rest is the path.
		const [, climb, rest] = /^((?:\.\.[\\/])*)([^]*)$/.exec(target)!;
		const path = rest!.replace(/\//g, '\\');
		if (!path) refuse('invalid-hyperlink');
		// The short path is code page text; characters outside ASCII only exist in the long one.
		const ansi = path.replace(/[^\u0020-\u007e]/g, '_');
		out
			.bytes(hex(FILE_MONIKER))
			.u16(climb!.length / 3)
			.u32(ansi.length + 1)
			.chars(`${ansi}\u0000`, false)
			.u16(0xffff)
			.u16(0xdead)
			.bytes(new Uint8Array(20));
		if (ansi === path) out.u32(0);
		else
			out
				.u32(6 + path.length * 2)
				.u32(path.length * 2)
				.u16(3)
				.chars(path, true);
	}
	if (location) linkString(out, location);
	const records = [rec(HLINK, out.done())];
	if (link.tooltip) {
		const tip = refBytes(new ByteWriter().u16(HLINKTOOLTIP), range);
		tip.chars(`${text(link.tooltip, 255, 'invalid-hyperlink')}\u0000`, true);
		records.push(rec(HLINKTOOLTIP, tip.done()));
	}
	return records;
}

/** Link a range, replacing a link on exactly the same range. */
export function setHyperlink(
	editor: XlsWorkbookEditor,
	tab: number,
	range: XlsRange,
	link: XlsHyperlinkInput,
): void {
	const area = checkRange(range);
	const added = hyperlinkRecords(area, link);
	const key = refKey(added[0]!.data, 0);
	dropHyperlinks(editor, tab, (record, at) => refKey(record.data, at) === key);
	insertTail(editor.sheet(tab), HLINK, added);
}

/** Remove every link that covers a cell. */
export function removeHyperlink(
	editor: XlsWorkbookEditor,
	tab: number,
	row: number,
	col: number,
): void {
	const removed = dropHyperlinks(editor, tab, (record, at) => {
		const view = viewOf(record.data);
		const [firstRow, lastRow, firstCol, lastCol] = [0, 2, 4, 6].map((offset) =>
			view.getUint16(at + offset, true),
		) as [number, number, number, number];
		return inRange({ firstRow, lastRow, firstCol, lastCol }, row, col);
	});
	if (!removed) refuse('hyperlink-not-found');
}

/** Remove the links whose cells are all in a range. */
export function clearHyperlinks(editor: XlsWorkbookEditor, tab: number, range: XlsRange): void {
	dropHyperlinks(editor, tab, (record, at) => {
		const view = viewOf(record.data);
		return view.getUint16(at, true) >= range.firstRow && view.getUint16(at + 2, true) <= range.lastRow
			&& view.getUint16(at + 4, true) >= range.firstCol && view.getUint16(at + 6, true) <= range.lastCol;
	});
}

function dropHyperlinks(
	editor: XlsWorkbookEditor,
	tab: number,
	match: (record: XlsRec, at: number) => boolean,
): number {
	const links = editor.records(tab, HLINK).filter((record) => {
		if (record.data.length < 32) refuse('malformed-records');
		return match(record, 0);
	});
	const tips = editor
		.records(tab, HLINKTOOLTIP)
		.filter((record) => record.data.length >= 10 && match(record, 2));
	removeRecords(editor, tab, [...links, ...tips]);
	return links.length;
}

function removeRecords(editor: XlsWorkbookEditor, tab: number, removed: readonly XlsRec[]): void {
	if (!removed.length) return;
	const { records } = editor.sheet(tab);
	const drop = new Set(removed);
	const kept: XlsRec[] = [];
	let dropping = false;
	for (const record of records) {
		// Continuations go with the record they extend.
		dropping = drop.has(record) || (dropping && record.op === 0x003c);
		if (!dropping) kept.push(record);
	}
	records.splice(0, records.length, ...kept);
}

function checkRanges(ranges: readonly XlsRange[]): XlsRange[] {
	if (!Array.isArray(ranges) || !ranges.length || ranges.length > MAX_SQREF) refuse('invalid-range');
	return ranges.map(checkRange);
}

function sqref(out: ByteWriter, ranges: readonly XlsRange[]): ByteWriter {
	out.u16(ranges.length);
	for (const range of ranges) refBytes(out, range);
	return out;
}

/** Tokens of a rule formula; relative references count from the first cell of the first range. */
function ruleFormula(
	editor: XlsWorkbookEditor,
	tab: number,
	kind: 'condition' | 'list',
	formula: string | undefined,
	ranges: readonly XlsRange[],
): Uint8Array {
	if (formula === undefined) return new Uint8Array();
	if (typeof formula !== 'string') refuse('invalid-rule');
	editor.references.scopeSheet = tab;
	const { rgce, extra } = compileFormula(formula, editor.references, {
		kind,
		row: ranges[0]!.firstRow,
		col: ranges[0]!.firstCol,
		sheet: editor.references.sheetNames()[tab],
	});
	if (extra.length) refuse('rule-formula-not-supported');
	return rgce;
}

export type XlsDataValidationInput = Partial<Omit<XlsDataValidation, 'ranges' | 'type'>> &
	Pick<XlsDataValidation, 'type'>;

const flag = (value: boolean | undefined, fallback: boolean): boolean => {
	if (value === undefined) return fallback;
	if (typeof value !== 'boolean') refuse('invalid-rule');
	return value;
};

/** `DV` (MS-XLS 2.4.96). */
function validationRecord(
	editor: XlsWorkbookEditor,
	tab: number,
	ranges: readonly XlsRange[],
	rule: XlsDataValidationInput,
): XlsRec {
	const type = XLS_VALIDATION_TYPES.indexOf(rule.type);
	const style = XLS_ERROR_STYLES.indexOf(rule.errorStyle ?? 'stop');
	const compares = type > 0 && ![3, 7].includes(type);
	const operator = compares ? XLS_COMPARISONS.indexOf(rule.operator ?? 'between') : 0;
	if (type < 0 || style < 0 || operator < 0) refuse('invalid-rule');
	const needsSecond = compares && operator < 2;
	if ((rule.formula1 === undefined) !== (type === 0) || (rule.formula2 === undefined) === needsSecond)
		refuse('invalid-rule');
	const literal = type === 3 ? /^=?"((?:[^"]|"")*)"$/.exec(rule.formula1!) : null;
	let first: Uint8Array;
	if (literal) {
		const items = literal[1]!.replace(/""/g, '"').replace(/,/g, '\u0000');
		if (!items || items.length > 255) refuse('validation-list-too-long');
		const wide = needsWide(items);
		first = new ByteWriter()
			.u8(0x17)
			.u8(items.length)
			.u8(wide ? 1 : 0)
			.chars(items, wide)
			.done();
	} else first = ruleFormula(editor, tab, type === 3 ? 'list' : 'condition', rule.formula1, ranges);
	const second = ruleFormula(editor, tab, 'condition', rule.formula2, ranges);
	const dropDown = flag(rule.showDropDown, true);
	const out = new ByteWriter().u32(
		type |
			(style << 4) |
			(literal ? 0x80 : 0) |
			(flag(rule.allowBlank, true) ? 0x100 : 0) |
			(type === 3 && !dropDown ? 0x200 : 0) |
			(flag(rule.showPrompt, true) ? 0x40000 : 0) |
			(flag(rule.showError, true) ? 0x80000 : 0) |
			(operator << 20),
	);
	for (const [value, max] of [
		[rule.promptTitle, 32],
		[rule.errorTitle, 32],
		[rule.prompt, 255],
		[rule.error, 225],
	] as const) {
		const stored = value ? text(value, max, 'invalid-rule-text') : '\u0000';
		const wide = needsWide(stored);
		out
			.u16(stored.length)
			.u8(wide ? 1 : 0)
			.chars(stored, wide);
	}
	out.u16(first.length).u16(0).bytes(first).u16(second.length).u16(0).bytes(second);
	const { data } = rec(DV, sqref(out, ranges).done());
	if (data.length > MAX_RECORD_DATA) refuse('rule-too-long');
	return { op: DV, data };
}

/** Write the sheet's `DV` list; `DVAL` counts it and must not remain without entries. */
function writeValidations(editor: XlsWorkbookEditor, tab: number, list: readonly XlsRec[]): void {
	const old = editor.records(tab, DVAL)[0]?.data;
	if (list.length > 65534) refuse('validation-limit');
	const head = old?.length === 18 ? old.slice() : new Uint8Array(18);
	const view = viewOf(head);
	if (!old) view.setUint32(10, 0xffffffff, true);
	view.setUint32(14, list.length, true);
	replaceTail(editor.sheet(tab), [DVAL, DV], list.length ? [rec(DVAL, head), ...list] : []);
}

export function addDataValidation(
	editor: XlsWorkbookEditor,
	tab: number,
	ranges: readonly XlsRange[],
	rule: XlsDataValidationInput,
	/** Replaces the rule at this position instead of appending one. */
	index?: number,
): void {
	const area = checkRanges(ranges);
	const list = validationList(editor, tab);
	if (index !== undefined && !list[index]) refuse('rule-not-found');
	// A cell has at most one validation rule.
	list.forEach((record, at) => {
		if (at !== index && validationRanges(record).some((a) => area.some((b) => overlaps(a, b))))
			refuse('validation-overlap');
	});
	list.splice(index ?? list.length, 1, validationRecord(editor, tab, area, rule));
	writeValidations(editor, tab, list);
}

export function removeDataValidation(editor: XlsWorkbookEditor, tab: number, index: number): void {
	const list = validationList(editor, tab);
	if (!list[index]) refuse('rule-not-found');
	list.splice(index, 1);
	writeValidations(editor, tab, list);
}

function validationList(editor: XlsWorkbookEditor, tab: number): XlsRec[] {
	return editor.records(tab, DV);
}

/** The `SqRefU` that ends a `DV`. */
function validationRanges({ data }: XlsRec): XlsRange[] {
	const view = viewOf(data);
	let at = 4;
	const u16 = (offset: number): number =>
		offset + 2 > data.length ? refuse('malformed-records') : view.getUint16(offset, true);
	for (let i = 0; i < 4; i++) at += 3 + u16(at) * (data[at + 2]! & 1 ? 2 : 1);
	for (let i = 0; i < 2; i++) at += 4 + u16(at);
	const count = u16(at);
	if (at + 2 + count * 8 > data.length) refuse('malformed-records');
	return Array.from({ length: count }, (_, i) => ({
		firstRow: u16(at + 2 + i * 8),
		lastRow: u16(at + 4 + i * 8),
		firstCol: u16(at + 6 + i * 8),
		lastCol: u16(at + 8 + i * 8),
	}));
}

export type XlsConditionalRuleInput = Pick<
	XlsConditionalRule,
	| 'type'
	| 'operator'
	| 'formula1'
	| 'formula2'
	| 'priority'
	| 'colorScale'
	| 'dataBar'
	| 'iconSet'
	| 'top10'
	| 'preset'
	| 'standardDeviations'
	| 'text'
	| 'textMatch'
> & {
	/** For `cellIs`, `expression` and `top10`; the other types have no style. */
	style?: XlsDifferentialStyle;
	stopIfTrue?: boolean;
};

/** `DXFN` with the full colours the palette cannot hold. */
function differentialStyle(
	editor: XlsWorkbookEditor,
	style: XlsDifferentialStyle,
): { dxf: Uint8Array; full: [number, Uint8Array][] } {
	const full: [number, Uint8Array][] = [];
	const color = (input: XlsColorInput, automatic: number, type: number): number => {
		const encoded: EncodedColor = editor.styles.color(input, automatic);
		if (encoded.full) full.push([type, encoded.full]);
		return encoded.index;
	};
	// Every "not included" bit starts set; the reserved ones as Excel writes them.
	let flags = 0x803fffff;
	const body = new ByteWriter();
	const { font, fill, border, numFmt } = style;
	const invalid = (): never => refuse('invalid-style');
	if (numFmt !== undefined) {
		if (typeof numFmt !== 'string' || !numFmt || numFmt.length > 255) invalid();
		flags = (flags | (1 << 25)) & ~(1 << 19);
		const wide = needsWide(numFmt);
		body
			.u16(5 + numFmt.length * (wide ? 2 : 1))
			.u16(numFmt.length)
			.u8(wide ? 1 : 0)
			.chars(numFmt, wide);
	}
	if (font) {
		flags |= 1 << 26;
		const { bold, italic, underline, strike } = font;
		const keepShape = bold === undefined && italic === undefined;
		const lines = ['none', 'single', 'double'].indexOf(underline ?? 'none');
		if (lines < 0) invalid();
		body
			.bytes(new Uint8Array(64))
			.u32(0xffffffff)
			.u32((italic ? 0x02 : 0) | (strike ? 0x80 : 0))
			.u16(keepShape ? 0xffff : bold ? 700 : 400)
			.u16(0xffff)
			.u8(underline === undefined ? 0xff : lines)
			.bytes(new Uint8Array(3))
			.u32(font.color ? color(font.color, 0x7fff, 13) : 0xffffffff)
			.u32(0)
			.u32((0xffffffff & ~(keepShape ? 0 : 0x02) & ~(strike === undefined ? 0 : 0x80)) >>> 0)
			.u32(1)
			.u32(underline === undefined ? 1 : 0)
			.u32(keepShape ? 1 : 0)
			.u32(1)
			.u32(0)
			.u32(0)
			.u16(1);
	}
	if (border) {
		flags |= 1 << 28;
		let first = 0;
		let second = 0;
		(['left', 'right', 'top', 'bottom'] as const).forEach((key, i) => {
			const edge = border[key];
			if (edge === undefined) return;
			flags &= ~(1 << (10 + i));
			if (edge === null) return;
			const kind = XLS_BORDER_STYLES.indexOf(edge.style);
			if (kind < 0) invalid();
			const index = color(edge.color ?? { auto: true }, 64, [9, 10, 7, 8][i]!) & 0x7f;
			first |= kind << (i * 4);
			if (i < 2) first |= index << (16 + i * 7);
			else second |= index << ((i - 2) * 7);
		});
		body.u32(first >>> 0).u32(second >>> 0);
	}
	if (fill) {
		flags |= 1 << 29;
		const solid = fill.pattern === 'solid';
		const pattern = XLS_FILL_PATTERNS.indexOf(fill.pattern);
		if (pattern < 0) invalid();
		const front = solid ? fill.bg : fill.fg;
		const back = solid ? fill.fg : fill.bg;
		if (!solid) flags &= ~(1 << 16);
		if (front) flags &= ~(1 << 17);
		if (back) flags &= ~(1 << 18);
		body
			.u16(solid ? 0 : pattern << 10)
			.u16(
				(front ? color(front, 64, 4) & 0x7f : 0x40) |
					((back ? color(back, 65, 5) & 0x7f : 0x41) << 7),
			);
	}
	const dxf = new ByteWriter().u32(flags >>> 0).u16(numFmt === undefined ? 0x8002 : 0x8003).bytes(body.done()).done();
	return { dxf, full };
}

/** `DXFN12`: the differential style with its size and full colours. */
function extendedStyle({ dxf, full }: ReturnType<typeof differentialStyle>): Uint8Array {
	const out = new ByteWriter();
	const size = 8 + full.reduce((sum, [, value]) => sum + 4 + value.length, 0);
	out.u32(dxf.length + (full.length ? size : 0)).bytes(dxf);
	if (full.length) out.u16(0).u16(0xffff).u16(0).u16(full.length);
	for (const [type, value] of full)
		out
			.u16(type)
			.u16(value.length + 4)
			.bytes(value);
	return out.done();
}

/** Tokens of a formula whose references are all absolute. */
function fixedFormula(
	editor: XlsWorkbookEditor,
	tab: number,
	formula: string,
	reason = 'relative-reference-in-rule-value',
): Uint8Array {
	const [first, second] = [0, 1].map((at) =>
		ruleFormula(editor, tab, 'condition', formula, [
			{ firstRow: at, lastRow: at, firstCol: at, lastCol: at },
		]),
	) as [Uint8Array, Uint8Array];
	if (first.join() !== second.join()) refuse(reason);
	return first;
}

const CONDITION_TYPES = ['cellIs', 'expression', 'colorScale', 'dataBar', 'top10', 'iconSet'];
/** `icfTemplate` by condition type. */
const TEMPLATES = [0, 1, 2, 3, 5, 4];

const conditionId = (record: XlsRec): number =>
	viewOf(record.data).getUint16(record.op === CONDFMT ? 2 : 14, true) >>> 1;

/** Add up to three rules to ranges, as one `CONDFMT` group with `CFEX` details. */
export function addConditionalFormat(
	editor: XlsWorkbookEditor,
	tab: number,
	ranges: readonly XlsRange[],
	rules: readonly XlsConditionalRuleInput[],
): void {
	const area = checkRanges(ranges);
	if (!Array.isArray(rules) || rules.length < 1 || rules.length > 3)
		refuse('conditional-format-rule-count');
	const sheet = editor.sheet(tab);
	const headers = [...editor.records(tab, CONDFMT), ...editor.records(tab, CONDFMT12)];
	const id = Math.max(0, ...headers.map(conditionId)) + 1;
	if (id > 0x7fff) refuse('conditional-format-limit');
	const bound: XlsRange = {
		firstRow: Math.min(...area.map((range) => range.firstRow)),
		lastRow: Math.max(...area.map((range) => range.lastRow)),
		firstCol: Math.min(...area.map((range) => range.firstCol)),
		lastCol: Math.max(...area.map((range) => range.lastCol)),
	};
	// A `CF` holds neither number formats nor the rule types of Excel 2007.
	const modern = rules.some(
		(rule) => !['cellIs', 'expression'].includes(rule.type) || rule.style?.numFmt !== undefined,
	);
	const head = modern ? refBytes(new ByteWriter().u16(CONDFMT12).u16(1), bound) : new ByteWriter();
	refBytes(head.u16(rules.length).u16(id << 1), bound);
	const group = [rec(modern ? CONDFMT12 : CONDFMT, sqref(head, area).done())];
	const details: XlsRec[] = [];
	let next = highestPriority(editor, tab);
	rules.forEach((input, index) => {
		const preset = presetRule(input, area);
		const rule = preset ? { ...input, formula1: preset.formula } : input;
		const cellIs = rule.type === 'cellIs';
		const operator = cellIs ? XLS_COMPARISONS.indexOf(rule.operator ?? 'equal') + 1 : 0;
		const type = CONDITION_TYPES.indexOf(rule.type) + 1;
		if (type === 0 || (cellIs && operator === 0)) refuse('invalid-rule');
		const two = cellIs && operator < 3;
		if ((rule.formula1 === undefined) !== type > 2 || (rule.formula2 !== undefined) !== two) refuse('invalid-rule');
		const first = ruleFormula(editor, tab, 'condition', rule.formula1, area);
		const second = ruleFormula(editor, tab, 'condition', rule.formula2, area);
		const priority = rule.priority ?? ++next;
		if (!Number.isInteger(priority) || priority < 1 || priority > 0xffff) refuse('invalid-rule');
		const styled = type < 3 || type === 5;
		if (!styled && (rule.style || rule.stopIfTrue)) refuse('rule-type-without-style');
		const style = differentialStyle(editor, rule.style ?? {});
		const stop = flag(rule.stopIfTrue, styled) ? 0x02 : 0;
		if (modern) {
			// Excel drops such a rule when it opens the file, even one that it wrote itself.
			if (rule.formula2 !== undefined)
				fixedFormula(editor, tab, rule.formula2, 'relative-second-formula-with-number-format');
			const settings =
				type > 2
					? writeVisuals(rule, {
							color: (input) => editor.styles.color(input, 64),
							formula: (text) => fixedFormula(editor, tab, text),
						})
					: new Uint8Array();
			const parameters = new Uint8Array(16);
			if (preset) parameters.set(preset.parameters);
			else if (rule.top10 && type === 5) parameters.set(topParameters(rule.top10));
			const { data } = rec(
				CF12,
				new ByteWriter()
					.u16(CF12)
					.bytes(new Uint8Array(10))
					.u8(type)
					.u8(operator)
					.u16(first.length)
					.u16(second.length)
					.bytes(styled ? extendedStyle(style) : new Uint8Array(6))
					.bytes(first)
					.bytes(second)
					.u16(0)
					.u8(stop)
					.u16(priority)
					.u16(preset?.template ?? TEMPLATES[type - 1]!)
					.u8(16)
					.bytes(parameters)
					.bytes(settings)
					.done(),
			);
			if (data.length > MAX_RECORD_DATA) refuse('rule-too-long');
			group.push({ op: CF12, data });
			return;
		}
		const { dxf, full } = style;
		group.push(
			rec(
				CF,
				new ByteWriter()
					.u8(cellIs ? 1 : 2)
					.u8(operator)
					.u16(first.length)
					.u16(second.length)
					.bytes(dxf)
					.bytes(first)
					.bytes(second)
					.done(),
			),
		);
		const out = refBytes(new ByteWriter().u16(CFEX).u16(1), bound)
			.u32(0)
			.u16(id)
			.u16(index)
			.u8(operator)
			.u8(preset?.template ?? (cellIs ? 0 : 1))
			.u16(priority)
			.u8(stop)
			.u8(full.length ? 1 : 0);
		if (full.length) out.bytes(extendedStyle(style));
		details.push(rec(CFEX, out.u8(16).bytes(preset?.parameters ?? new Uint8Array(16)).done()));
	});
	// `CFEX` records follow every group of the sheet.
	const firstDetail = sheet.records.indexOf(editor.records(tab, CFEX)[0]!);
	if (firstDetail >= 0) sheet.records.splice(firstDetail, 0, ...group);
	else insertTail(sheet, CONDFMT, group);
	insertTail(sheet, CFEX, details);
}

/** Formula and settings of a rule with a name; its `formula1` is always made anew. */
function presetRule(
	rule: XlsConditionalRuleInput,
	ranges: readonly XlsRange[],
): PresetRule | undefined {
	if (typeof rule !== 'object' || rule === null) refuse('invalid-rule');
	if (rule.preset === undefined) {
		if ((rule.standardDeviations ?? rule.text ?? rule.textMatch) !== undefined) refuse('invalid-rule');
		return undefined;
	}
	if (rule.type !== 'expression' || rule.formula2 !== undefined) refuse('invalid-rule');
	return buildPreset(rule, ranges);
}

function highestPriority(editor: XlsWorkbookEditor, tab: number): number {
	let highest = 0;
	for (const { data } of editor.records(tab, CFEX)) {
		const view = viewOf(data);
		if (data.length >= 24 && view.getUint32(12, true) === 0)
			highest = Math.max(highest, view.getUint16(22, true));
	}
	for (const { data } of editor.records(tab, CF12)) highest = Math.max(highest, newerPriority(data));
	return highest;
}

/** Priority of a `CF12`. */
function newerPriority(data: Uint8Array): number {
	const view = viewOf(data);
	if (data.length < 24) refuse('malformed-records');
	// Header, type, sizes, style, formulas, active formula and flags precede it.
	let at = 18 + 4 + (view.getUint32(18, true) || 2);
	at += view.getUint16(14, true) + view.getUint16(16, true);
	if (at + 2 > data.length) refuse('malformed-records');
	at += 2 + view.getUint16(at, true) + 1;
	if (at + 2 > data.length) refuse('malformed-records');
	return view.getUint16(at, true);
}

/** A group of rules as the records hold it. */
export interface ConditionGroup {
	header: XlsRec;
	/** The header, its rules and what later versions add to them. */
	records: XlsRec[];
	ranges: XlsRange[];
	priorities: number[];
}

const CONDITION_RECORDS = [CONDFMT, CF, CONDFMT12, CF12, CFEX];

/** The groups of rules on a sheet, in the order of `sheet.conditionalFormats`. */
export function conditionGroups(editor: XlsWorkbookEditor, tab: number): ConditionGroup[] {
	const records = editor.sheet(tab).records.filter((record) => CONDITION_RECORDS.includes(record.op));
	return records.flatMap((header, start) => {
		if (header.op !== CONDFMT && header.op !== CONDFMT12) return [];
		const group: ConditionGroup = { header, records: [header], ranges: [], priorities: [] };
		const { data } = header;
		const at = header.op === CONDFMT ? 12 : 24;
		if (data.length < at + 2) refuse('malformed-records');
		const count = viewOf(data).getUint16(at, true);
		if (data.length < at + 2 + count * 8) refuse('malformed-records');
		for (let i = 0; i < count; i++) {
			const [firstRow, lastRow, firstCol, lastCol] = [0, 2, 4, 6].map((skip) => viewOf(data).getUint16(at + 2 + i * 8 + skip, true)) as [number, number, number, number];
			group.ranges.push({ firstRow, lastRow, firstCol, lastCol });
		}
		for (let next = start + 1; [CF, CF12].includes(records[next]?.op ?? 0); next++) {
			group.records.push(records[next]!);
			if (records[next]!.op === CF12) group.priorities.push(newerPriority(records[next]!.data));
		}
		if (header.op === CONDFMT) {
			const id = conditionId(header);
			records.forEach((record, i) => {
				if (record.op !== CFEX || record.data.length < 18 || viewOf(record.data).getUint16(16, true) !== id) return;
				group.records.push(record);
				// A CF12 right after such a CFEX holds one more rule of the group.
				const more = records[i + 1];
				if (viewOf(record.data).getUint32(12, true) !== 0) {
					if (more?.op !== CF12) return;
					group.records.push(more);
					group.priorities.push(newerPriority(more.data));
				} else if (record.data.length >= 24) group.priorities.push(viewOf(record.data).getUint16(22, true));
			});
		}
		return [group];
	});
}

/** A rule for the largest values has a formula over all of its cells for versions before 2007. */
function followArea(record: XlsRec, from: XlsRange, to: XlsRange): void {
	const data = record.data.slice();
	for (const { start, length } of formulaSpans(record)) {
		const rgce = data.subarray(start, start + length);
		const view = viewOf(rgce);
		for (const { at, base } of ptgTokens(rgce)) {
			if (base !== 0x25) continue;
			const places = [1, 3, 5, 7].map((skip) => view.getUint16(at + skip, true));
			if (places.join() !== [from.firstRow, from.lastRow, from.firstCol, from.lastCol].join()) continue;
			[to.firstRow, to.lastRow, to.firstCol, to.lastCol].forEach((place, i) => view.setUint16(at + 1 + i * 2, place, true));
		}
	}
	record.data = data;
}

/** Gives a group of rules other cells, or takes it away when there are none. */
export function moveConditionGroup(editor: XlsWorkbookEditor, tab: number, { header, records, ranges: old }: ConditionGroup, ranges: readonly XlsRange[]): void {
	if (!ranges.length) return removeRecords(editor, tab, records);
	if (old.length === 1 && ranges.length === 1) for (const record of records) if (record.op === CF) followArea(record, old[0]!, ranges[0]!);
	const bound: XlsRange = {
		firstRow: Math.min(...ranges.map((range) => range.firstRow)),
		lastRow: Math.max(...ranges.map((range) => range.lastRow)),
		firstCol: Math.min(...ranges.map((range) => range.firstCol)),
		lastCol: Math.max(...ranges.map((range) => range.lastCol)),
	};
	const later = (record: XlsRec): boolean => record.op === CONDFMT12 || record.op === CFEX;
	for (const record of records) {
		if (!later(record)) continue;
		record.data = new Uint8Array(record.data);
		record.data.set(refBytes(new ByteWriter(), bound).done(), 4);
	}
	const start = header.op === CONDFMT ? 0 : 12;
	header.data = rec(header.op, sqref(refBytes(new ByteWriter().bytes(header.data.subarray(0, start + 4)), bound), ranges).done()).data;
}

/** Remove one group of rules by its position in `sheet.conditionalFormats`. */
export function removeConditionalFormat(
	editor: XlsWorkbookEditor,
	tab: number,
	index: number,
): void {
	const group = conditionGroups(editor, tab)[index];
	if (!group) refuse('rule-not-found');
	removeRecords(editor, tab, group.records);
}
