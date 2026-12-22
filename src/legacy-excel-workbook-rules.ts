/**
 * Reads data validation (`DV`) and conditional format (`CONDFMT`, `CF`,
 * `CONDFMT12`, `CF12`, `CFEX`) records of a worksheet.
 *
 * @module legacy-excel-workbook-rules
 */
import { readTop, readVisuals } from './legacy-excel-condition-visuals.js';
import { decodeFormulaBounded, type PtgContext } from './legacy-excel-workbook-ptg.js';
import { ByteReader, joinedData, type XlsRecord } from './legacy-excel-workbook-records.js';
import { readRef8 } from './legacy-excel-workbook-sheet-extras.js';
import {
	fullColor,
	paletteColor,
	XLS_BORDER_STYLES,
	XLS_BUILTIN_FORMATS,
	XLS_FILL_PATTERNS,
} from './legacy-excel-workbook-styles.js';
import type {
	XlsColor,
	XlsComparison,
	XlsConditionalFormat,
	XlsConditionalRule,
	XlsConditionPreset,
	XlsDataValidation,
	XlsDifferentialStyle,
	XlsRange,
	XlsUnderline,
} from './legacy-excel-workbook-types.js';

export const XLS_COMPARISONS: readonly XlsComparison[] = [
	'between',
	'notBetween',
	'equal',
	'notEqual',
	'greaterThan',
	'lessThan',
	'greaterThanOrEqual',
	'lessThanOrEqual',
];
export const XLS_VALIDATION_TYPES: readonly XlsDataValidation['type'][] = [
	'any',
	'whole',
	'decimal',
	'list',
	'date',
	'time',
	'textLength',
	'custom',
];
export const XLS_ERROR_STYLES: readonly XlsDataValidation['errorStyle'][] = [
	'stop',
	'warning',
	'information',
];
const RULE_TYPES: Readonly<Record<number, XlsConditionalRule['type']>> = {
	1: 'cellIs',
	2: 'expression',
	3: 'colorScale',
	4: 'dataBar',
	5: 'top10',
	6: 'iconSet',
};
const PRESETS: Readonly<Record<number, XlsConditionPreset>> = {
	0x07: 'uniqueValues',
	0x08: 'containsText',
	0x09: 'containsBlanks',
	0x0a: 'notContainsBlanks',
	0x0b: 'containsErrors',
	0x0c: 'notContainsErrors',
	0x0f: 'today',
	0x10: 'tomorrow',
	0x11: 'yesterday',
	0x12: 'last7Days',
	0x13: 'lastMonth',
	0x14: 'nextMonth',
	0x15: 'thisWeek',
	0x16: 'nextWeek',
	0x17: 'lastWeek',
	0x18: 'thisMonth',
	0x19: 'aboveAverage',
	0x1a: 'belowAverage',
	0x1b: 'duplicateValues',
	0x1d: 'aboveOrEqualAverage',
	0x1e: 'belowOrEqualAverage',
};
/** Text and work budget of all rule formulas of one sheet. */
const MAX_CHARS = 65536;
const MAX_WORK = 8_000_000;

interface Style {
	style?: XlsDifferentialStyle;
}

/** Collects the rule records of one sheet; `finish` resolves them. */
export class SheetRules {
	readonly #validations: XlsDataValidation[] = [];
	readonly #formats: XlsConditionalFormat[] = [];
	readonly #byId = new Map<number, XlsConditionalFormat>();
	#current: XlsConditionalFormat | undefined;
	/** Format the next `CF12` after a `CFEX` belongs to. */
	#extended: XlsConditionalFormat | undefined;
	#work = MAX_WORK;

	constructor(
		private readonly context: PtgContext,
		private readonly palette: readonly string[],
	) {}

	#formula(rgce: Uint8Array, ranges: readonly XlsRange[]): string | undefined {
		if (!rgce.length || this.#work <= 0) return undefined;
		const base = ranges[0];
		const result = decodeFormulaBounded(
			rgce,
			new Uint8Array(),
			this.context,
			{ row: base?.firstRow ?? 0, col: base?.firstCol ?? 0 },
			{ maxChars: MAX_CHARS, work: this.#work },
		);
		this.#work -= result.work;
		return result.text;
	}

	/** Returns whether the opcode was a rule record. */
	add(record: XlsRecord): boolean {
		const { opcode } = record;
		if (opcode === 0x01be) this.#validation(joinedData(record));
		else if (opcode === 0x01b0) this.#header(new ByteReader(record.data));
		else if (opcode === 0x0879) this.#header(new ByteReader(record.data, 12));
		else if (opcode === 0x01b1) this.#rule(new ByteReader(joinedData(record)));
		else if (opcode === 0x087b) this.#extension(new ByteReader(joinedData(record), 12));
		else if (opcode === 0x087a) this.#rule12(new ByteReader(joinedData(record), 12));
		else return opcode === 0x01b2;
		return true;
	}

	finish(): { validations: XlsDataValidation[]; formats: XlsConditionalFormat[] } {
		return { validations: this.#validations, formats: this.#formats };
	}

	#validation(data: Uint8Array): void {
		const r = new ByteReader(data);
		const flags = r.u32();
		const [promptTitle, errorTitle, prompt, error] = [0, 1, 2, 3].map(() => {
			const text = r.xlString();
			// An empty text is stored as one NUL character.
			return text === '\u0000' ? '' : text;
		});
		const formulas = [0, 1].map(() => {
			const size = r.u16();
			r.skip(2);
			const rgce = data.subarray(r.pos, r.pos + size);
			r.skip(size);
			return rgce;
		});
		const ranges = readRanges(r);
		const type = XLS_VALIDATION_TYPES[flags & 0x0f] ?? 'any';
		let formula1 = this.#formula(formulas[0]!, ranges);
		// Literal lists separate their items with NUL characters.
		if (flags & 0x80) formula1 = formula1?.replace(/\u0000/g, ',');
		const formula2 = this.#formula(formulas[1]!, ranges);
		this.#validations.push({
			ranges,
			type,
			...(['any', 'list', 'custom'].includes(type)
				? {}
				: { operator: XLS_COMPARISONS[(flags >>> 20) & 0x0f] ?? 'between' }),
			...(formula1 === undefined ? {} : { formula1 }),
			...(formula2 === undefined ? {} : { formula2 }),
			allowBlank: (flags & 0x100) !== 0,
			showDropDown: type === 'list' && (flags & 0x200) === 0,
			errorStyle: XLS_ERROR_STYLES[(flags >>> 4) & 0x07] ?? 'stop',
			showError: (flags & 0x80000) !== 0,
			...(errorTitle ? { errorTitle } : {}),
			...(error ? { error } : {}),
			showPrompt: (flags & 0x40000) !== 0,
			...(promptTitle ? { promptTitle } : {}),
			...(prompt ? { prompt } : {}),
		});
	}

	#header(r: ByteReader): void {
		r.skip(2);
		const id = r.u16() >>> 1;
		r.skip(8);
		this.#current = { ranges: readRanges(r), rules: [] };
		this.#formats.push(this.#current);
		this.#byId.set(id, this.#current);
	}

	#body(
		r: ByteReader,
		type: number,
		operator: number,
		sizes: readonly number[],
		style: Style,
		ranges: readonly XlsRange[],
	): XlsConditionalRule {
		const [formula1, formula2] = sizes.map((size) => {
			const rgce = r.bytes.subarray(r.pos, r.pos + size);
			r.skip(size);
			return this.#formula(rgce, ranges);
		});
		const comparison = type === 1 ? XLS_COMPARISONS[operator - 1] : undefined;
		return {
			type: RULE_TYPES[type] ?? 'expression',
			...(comparison ? { operator: comparison } : {}),
			...(formula1 === undefined ? {} : { formula1 }),
			...(formula2 === undefined ? {} : { formula2 }),
			...(style.style && Object.keys(style.style).length ? { style: style.style } : {}),
			// Excel 2003 and earlier apply only the first rule that matches.
			stopIfTrue: true,
		};
	}

	#rule(r: ByteReader): void {
		if (!this.#current) return;
		const [type, operator, first, second] = [r.u8(), r.u8(), r.u16(), r.u16()];
		const style = { style: this.#style(r) };
		// The formulas end the record.
		r.pos = Math.max(r.pos, r.bytes.length - first - second);
		this.#current.rules.push(
			this.#body(r, type, operator, [first, second], style, this.#current.ranges),
		);
	}

	#extension(r: ByteReader): void {
		const extended = r.u32() !== 0;
		const format = this.#byId.get(r.u16());
		this.#extended = extended ? format : undefined;
		if (extended || !format) return;
		const rule = format.rules[r.u16()];
		r.skip(1);
		const template = r.u8();
		const priority = r.u16();
		const flags = r.u8();
		if (!rule) return;
		const preset = PRESETS[template];
		if (preset) rule.preset = preset;
		rule.priority = priority;
		rule.stopIfTrue = (flags & 0x02) !== 0;
		if (r.u8()) {
			const style = this.#extendedStyle(r);
			if (style && Object.keys(style).length) rule.style = style;
		}
		if (template === 5) {
			rule.type = 'top10';
			if (r.u8() >= 3) Object.assign(rule, readTop(r));
		}
	}

	#rule12(r: ByteReader): void {
		const format = this.#extended ?? this.#current;
		this.#extended = undefined;
		if (!format) return;
		const [type, operator, first, second] = [r.u8(), r.u8(), r.u16(), r.u16()];
		const style = this.#extendedStyle(r);
		const rule = this.#body(r, type, operator, [first, second], { style }, format.ranges);
		r.skip(r.u16());
		rule.stopIfTrue = (r.u8() & 0x02) !== 0;
		rule.priority = r.u16();
		const preset = PRESETS[r.u16()];
		if (preset) rule.preset = preset;
		r.skip(r.u8());
		if (type >= 3)
			Object.assign(
				rule,
				readVisuals(r, type, this.palette, (rgce) => this.#formula(rgce, format.ranges)),
			);
		format.rules.push(rule);
	}

	/** `DXFN12`: a size, `DXFN` and full colours; two unused bytes when there is no style. */
	#extendedStyle(r: ByteReader): XlsDifferentialStyle | undefined {
		const size = r.u32();
		if (!size) {
			r.skip(2);
			return undefined;
		}
		const end = Math.min(r.pos + size, r.bytes.length);
		const inner = new ByteReader(r.bytes.subarray(0, end), r.pos);
		const style = this.#style(inner);
		if (inner.remaining >= 8) {
			inner.skip(6);
			for (let i = inner.u16(); i > 0 && inner.remaining >= 4; i--) {
				const start = inner.pos;
				const type = inner.u16();
				const length = inner.u16();
				if (length < 4) break;
				if (length >= 20) applyColor(style, type, fullColor(inner, this.palette));
				inner.pos = start + length;
			}
		}
		r.pos = end;
		return style;
	}

	/** `DXFN` (MS-XLS 2.5.90): a "not included" bit per property, then the used blocks. */
	#style(r: ByteReader): XlsDifferentialStyle {
		const flags = r.u32();
		const more = r.u16();
		const unset = (bit: number): boolean => ((flags >>> bit) & 1) !== 0;
		const style: XlsDifferentialStyle = {};
		if (unset(25)) {
			let code: string | undefined;
			if (more & 1) {
				const end = r.pos + r.u16();
				code = r.xlString();
				r.pos = end;
			} else {
				r.skip(1);
				code = XLS_BUILTIN_FORMATS[STYLE_FORMATS[r.u8()] ?? -1];
			}
			if (code !== undefined && !unset(19)) style.numFmt = code;
		}
		if (unset(26)) {
			r.skip(68);
			const font: NonNullable<XlsDifferentialStyle['font']> = {};
			const bits = r.u32();
			const weight = r.u16();
			r.skip(2);
			const underline = r.u8();
			r.skip(3);
			const color = r.u32();
			r.skip(4);
			const keepBits = r.u32();
			r.skip(4);
			const keepUnderline = r.u32();
			const keepWeight = r.u32();
			r.skip(14);
			if (!keepWeight && weight !== 0xffff) font.bold = weight >= 600;
			if (!(keepBits & 0x02)) font.italic = (bits & 0x02) !== 0;
			if (!(keepBits & 0x80)) font.strike = (bits & 0x80) !== 0;
			if (!keepUnderline) font.underline = UNDERLINES[underline] ?? 'none';
			if (color !== 0xffffffff) font.color = paletteColor(color, this.palette);
			if (Object.keys(font).length) style.font = font;
		}
		if (unset(27)) r.skip(8);
		if (unset(28)) {
			const first = r.u32();
			const second = r.u32();
			const colors = [first >>> 16, first >>> 23, second, second >>> 7];
			(['left', 'right', 'top', 'bottom'] as const).forEach((key, i) => {
				if (unset(10 + i)) return;
				const kind = XLS_BORDER_STYLES[(first >>> (i * 4)) & 0x0f];
				style.border ??= {};
				style.border[key] = kind
					? { style: kind, color: paletteColor(colors[i]! & 0x7f, this.palette) }
					: null;
			});
		}
		if (unset(29)) {
			const pattern = r.u16() >>> 10;
			const colors = r.u16();
			const front = unset(17) ? undefined : paletteColor(colors & 0x7f, this.palette);
			const back = unset(18) ? undefined : paletteColor((colors >>> 7) & 0x7f, this.palette);
			const name = unset(16) ? 'solid' : (XLS_FILL_PATTERNS[pattern] ?? 'solid');
			// A solid conditional fill stores the cell colour as the background.
			const [fg, bg] = name === 'solid' ? [back, front] : [front, back];
			style.fill = { pattern: name, ...(fg ? { fg } : {}), ...(bg ? { bg } : {}) };
		}
		if (unset(30)) r.skip(2);
		return style;
	}
}

/** Built-in formats in the order `DXFNumIFmt` counts them, which is that of Excel 4. */
const STYLE_FORMATS = [
	0, 1, 2, 3, 4, 37, 38, 39, 40, 5, 6, 7, 8, 9, 10, 11, 48, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22,
	45, 47, 49, 46, 42, 41, 44, 43,
];
const UNDERLINES: Readonly<Record<number, XlsUnderline>> = {
	0x00: 'none',
	0x01: 'single',
	0x02: 'double',
	0x21: 'singleAccounting',
	0x22: 'doubleAccounting',
};

function applyColor(style: XlsDifferentialStyle, type: number, color: XlsColor | undefined): void {
	if (!color) return;
	const solid = style.fill?.pattern === 'solid';
	if ((type === 4 || type === 5) && style.fill) style.fill[(type === 5) === solid ? 'fg' : 'bg'] = color;
	else if (type === 13) (style.font ??= {}).color = color;
	else {
		const key = ({ 7: 'top', 8: 'bottom', 9: 'left', 10: 'right' } as const)[type as 7];
		const edge = key && style.border?.[key];
		if (edge) edge.color = color;
	}
}

/** `SqRefU`: a count and `Ref8U` ranges. */
function readRanges(r: ByteReader): XlsRange[] {
	const out: XlsRange[] = [];
	for (let i = r.u16(); i > 0 && r.remaining >= 8; i--) out.push(readRef8(r));
	return out;
}
