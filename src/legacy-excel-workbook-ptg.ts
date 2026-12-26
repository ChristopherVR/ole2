/**
 * BIFF8 parsed-formula (`Rgce`) decoding to A1 formula text.
 *
 * Covers the operand, operator, control and function tokens Excel writes
 * for ordinary worksheet formulas, defined names and shared formulas:
 * constants (`PtgInt`, `PtgNum`, `PtgStr`, `PtgBool`, `PtgErr`,
 * `PtgMissArg`, `PtgArray`), references (`PtgRef`, `PtgArea`, `PtgRefN`,
 * `PtgAreaN`, `PtgRef3d`, `PtgArea3d` and their `#REF!` forms), names
 * (`PtgName`, `PtgNameX`), all binary/unary operators, `PtgParen`,
 * `PtgAttr` (sum, if, choose, goto, volatile, whitespace) and functions
 * (`PtgFunc`, `PtgFuncVar`, including add-in calls through id 255). The
 * `PtgMem*` tokens only cache reference evaluation and are skipped. Any other
 * token makes the whole decode return `undefined` rather than a guess.
 *
 * @module legacy-excel-workbook-ptg
 */
import { XLS_FUNCTIONS, XLS_USER_FUNCTION_ID } from './legacy-excel-workbook-functions.js';
import {
	areaText,
	BIFF_ERRORS,
	BINARY,
	cellText,
	formatNumber,
	readArrayConstant,
	readLoc,
	stringLiteral,
	type PtgContext,
	type PtgOptions,
} from './legacy-excel-workbook-ptg-text.js';
import { XLS_ADDIN_FUNCTIONS, XLS_FUTURE_FUNCTIONS } from './legacy-excel-function-signatures.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

export {
	BIFF_ERRORS,
	columnName,
	quoteSheetName,
	type PtgContext,
	type PtgOptions,
} from './legacy-excel-workbook-ptg-text.js';

/**
 * Decode a parsed formula to text without the leading `=`. `rgce` holds the
 * tokens, `extra` the trailing data (`PtgArray` constants, `PtgMemArea`
 * reference caches). Returns `undefined` for any token it cannot represent.
 */
export function decodeFormula(
	rgce: Uint8Array,
	extra: Uint8Array,
	context: PtgContext,
	options: PtgOptions,
): string | undefined {
	try {
		return decode(rgce, new ByteReader(extra), context, options, UNBOUNDED, { used: 0, read: 0 });
	} catch {
		return undefined;
	}
}

/** Bounds of one decode: the longest text any intermediate may reach, and the work it may spend. */
export interface DecodeLimit {
	maxChars: number;
	work: number;
}

export interface BoundedDecode {
	text: string | undefined;
	/** Token bytes read plus characters produced, charged even when the decode failed or was refused. */
	work: number;
	/** True when a limit stopped the decode before it finished. */
	refused: boolean;
}

const UNBOUNDED: DecodeLimit = { maxChars: Infinity, work: Infinity };

/**
 * `decodeFormula` that stops as soon as an intermediate text passes `limit.maxChars` or the work
 * spent passes `limit.work`, so a refused decode costs about the limit rather than its full expansion.
 */
export function decodeFormulaBounded(
	rgce: Uint8Array,
	extra: Uint8Array,
	context: PtgContext,
	options: PtgOptions,
	limit: DecodeLimit,
): BoundedDecode {
	const meter = { used: 0, read: 0 };
	try {
		const text = decode(rgce, new ByteReader(extra), context, options, limit, meter);
		return { text, work: meter.used + meter.read, refused: false };
	} catch (error) {
		return { text: undefined, work: meter.used + meter.read, refused: error instanceof Refused };
	}
}

/** Functions that Excel 365 takes to have several results whatever their arguments are. */
const LISTS = new Set(
	('LINEST TREND LOGEST GROWTH TRANSPOSE CELL INDIRECT MINVERSE MMULT FREQUENCY MODE.MULT FILTERXML MUNIT IFS SWITCH SORTBY UNIQUE SEQUENCE ' +
		'RANDARRAY TEXTSPLIT VSTACK HSTACK TOCOL TOROW TAKE DROP WRAPROWS WRAPCOLS EXPAND CHOOSECOLS CHOOSEROWS STOCKHISTORY FILTER SORT').split(' '),
);
function givesSeveral(name: string, args: readonly string[], spread: readonly boolean[], outside: boolean): boolean {
	if (LISTS.has(name)) return true;
	switch (name) {
		case 'IF':
		case 'CHOOSE':
		case 'IFERROR':
		case 'IFNA':
			return spread.includes(true);
		case 'XLOOKUP':
			// It depends on the shapes of both lists in a way that was not found out.
			throw new Unsupported();
		case 'ROW':
		case 'COLUMN':
		case 'FORMULATEXT':
		case 'ISFORMULA':
			return spread[0] === true;
		case 'OFFSET':
			return spread[0] === true || args.slice(3).some((arg) => arg !== '1' && arg !== '');
		case 'INDEX':
			// A row or column of 0 takes all of them.
			return (spread[0] === true && args.slice(1, 3).some((arg) => !(Number(arg) > 0))) || spread.slice(1).includes(true);
		case 'N':
		case 'T':
			return args[0]!.startsWith('{');
	}
	return outside && !XLS_FUTURE_FUNCTIONS.has(name) && !XLS_ADDIN_FUNCTIONS.has(name);
}

class Unsupported extends Error {}
class Refused extends Error {}

function decode(
	rgce: Uint8Array,
	extra: ByteReader,
	context: PtgContext,
	options: PtgOptions,
	limit: DecodeLimit,
	meter: { used: number; read: number },
): string | undefined {
	const reader = new ByteReader(rgce);
	const stack: string[] = [];
	// Which operands can have several values; only followed for `marks`.
	const several: boolean[] = [];
	const { marks = false } = options;
	/** Ends of reference expressions that get a mark, with the depth of the stack before them. */
	const spans: { end: number; depth: number }[] = [];
	// Characters produced so far plus token bytes read; checked at every token and every result.
	const note = (text: string): string => {
		meter.used += text.length + 1;
		if (text.length > limit.maxChars || meter.used + reader.pos > limit.work) {
			meter.read = reader.pos;
			throw new Refused();
		}
		return text;
	};
	let space = '';
	let closeSpace = '';
	const pop = (): string => {
		const value = stack.pop();
		if (value === undefined) throw new Unsupported();
		many = several.pop() ?? false;
		return value;
	};
	/** Whether the operand taken last can have several values. */
	let many = false;
	let single = false;
	const push = (text: string, spread = false): void => {
		const mark = marks && spread && single;
		stack.push(note(space + (mark ? '@' : '') + text));
		several.push(spread && !mark);
		space = '';
	};
	const call = (name: string, argc: number): void => {
		const args: string[] = [];
		const spread: boolean[] = [];
		for (let i = 0; i < argc; i++) {
			args.unshift(pop());
			spread.unshift(many);
		}
		let fn = name;
		if (name === '') {
			const first = args.shift();
			if (first === undefined) throw new Unsupported();
			spread.shift();
			fn = first.trim().replace(/^_xlfn\.(_xlws\.)?/, '');
			if (marks && fn === 'SINGLE' && args.length === 1) {
				push(`@${args[0]!}`);
				return;
			}
			if (fn === 'ANCHORARRAY' && args.length === 1) {
				push(`${args[0]!}#${closeSpace}`);
				closeSpace = '';
				return;
			}
		}
		// The row or column to look in is a single value, whatever its token says.
		if (marks && single && spread[2] && /^[HV]LOOKUP$/.test(fn)) {
			const inner = /^[ \n]*\([^"{(]*\)$/.test(args[2]!) && !/[<>=&+\-*/^%]/.test(args[2]!);
			args[2] = args[2]!.replace(inner ? /^[ \n(]*/ : /^[ \n]*/, '$&@');
		}
		if (marks && single && /^(IF|CHOOSE)$/.test(fn) && spread[0] && spread.slice(1).includes(true)) args[0] = `@${args[0]}`;
		push(`${fn}(${args.join(',')}${closeSpace})`, marks && givesSeveral(fn, args, spread, name === ''));
		closeSpace = '';
	};
	const prefix = (ixti: number): string => {
		const sheet = context.sheetPrefix(ixti);
		if (sheet === undefined) throw new Unsupported();
		return `${sheet}!`;
	};
	/** A reference expression over the next bytes. */
	const span = (size: number): void => {
		if (marks && single) spans.push({ end: reader.pos + size, depth: stack.length });
	};
	const closeSpans = (): void => {
		while (spans.length && reader.pos >= spans.at(-1)!.end) {
			const { depth } = spans.pop()!;
			if (stack.length !== depth + 1) continue;
			const text = stack[depth]!;
			const lead = /^[ \n]*/.exec(text)![0];
			stack[depth] = note(`${lead}@${text.slice(lead.length)}`);
			several[depth] = false;
		}
	};
	while (reader.remaining > 0) {
		meter.read = reader.pos;
		closeSpans();
		if (meter.used + reader.pos > limit.work) throw new Refused();
		const ptg = reader.u8();
		if (ptg >= 0x03 && ptg <= 0x11) {
			const right = pop();
			const wide = many;
			const left = pop();
			const symbol = BINARY[ptg] ?? '';
			stack.push(note(`${left}${space}${symbol}${right}`));
			// How Excel marks what takes a list of references was not found out.
			if (marks && ptg === 0x10) throw new Unsupported();
			several.push(ptg >= 0x0f || wide || many);
			space = '';
			continue;
		}
		switch (ptg) {
			case 0x12:
				single = false;
				push(`+${pop()}`, many);
				continue;
			case 0x13:
				single = false;
				push(`-${pop()}`, many);
				continue;
			case 0x14:
				stack.push(note(`${pop()}${space}%`));
				several.push(many);
				space = '';
				continue;
			case 0x15:
				single = false;
				push(`(${pop()}${closeSpace})`, many);
				closeSpace = '';
				continue;
			case 0x16:
				push('');
				continue;
			case 0x17:
				push(stringLiteral(reader.shortXlString()));
				continue;
			case 0x18: {
				const field = reader.u8() === 0x1d ? context.field?.(reader.u32()) : undefined;
				if (field === undefined) return undefined;
				push(field);
				continue;
			}
			case 0x19:
				readAttr(
					reader,
					() => call('SUM', 1),
					(kind, text) => {
						if (kind === 'open') space += text;
						else if (kind === 'close') closeSpace += text;
					},
				);
				continue;
			case 0x1c:
				push(BIFF_ERRORS[reader.u8()] ?? '#N/A');
				continue;
			case 0x1d:
				push(reader.u8() ? 'TRUE' : 'FALSE');
				continue;
			case 0x1e:
				push(String(reader.u16()));
				continue;
			case 0x1f:
				push(formatNumber(reader.f64()));
				continue;
		}
		if (ptg < 0x20 || ptg > 0x7f) return undefined;
		const base = ptg & 0x1f;
		single = (ptg & 0x60) === 0x40;
		switch (base) {
			case 0x00:
				reader.skip(7);
				push(readArrayConstant(extra), true);
				break;
			case 0x01: {
				const info = XLS_FUNCTIONS.get(reader.u16());
				if (!info || info.argc < 0) return undefined;
				call(info.name, info.argc);
				break;
			}
			case 0x02: {
				const argc = reader.u8() & 0x7f;
				const tab = reader.u16();
				if (tab & 0x8000) return undefined;
				if (tab === XLS_USER_FUNCTION_ID) call('', argc);
				else {
					const info = XLS_FUNCTIONS.get(tab);
					if (!info) return undefined;
					call(info.name, argc);
				}
				break;
			}
			case 0x03: {
				const index = reader.u32();
				const name = context.name(index);
				if (name === undefined) return undefined;
				push(name, marks && context.nameSpans?.(index) === true);
				break;
			}
			case 0x04:
			case 0x0c: {
				const row = reader.u16();
				push(cellText(readLoc(row, reader.u16(), base === 0x0c, options)));
				break;
			}
			case 0x05:
			case 0x0d: {
				const rows = [reader.u16(), reader.u16()] as const;
				const cols = [reader.u16(), reader.u16()] as const;
				const relative = base === 0x0d;
				const [first, last] = [readLoc(rows[0], cols[0], relative, options), readLoc(rows[1], cols[1], relative, options)];
				push(areaText(first, last), true);
				break;
			}
			case 0x06: // PtgMemArea: skip header and its cached reference list in the extra data
				reader.skip(4);
				span(reader.u16());
				extra.skip(extra.u16() * 8);
				break;
			case 0x07:
			case 0x08:
				reader.skip(4);
				span(reader.u16());
				break;
			case 0x09:
				span(reader.u16());
				break;
			case 0x0a:
				reader.skip(4);
				push('#REF!');
				break;
			case 0x0b:
				reader.skip(8);
				push('#REF!');
				break;
			case 0x19: {
				const ixti = reader.u16();
				const index = reader.u16();
				reader.skip(2);
				const name = context.externName(ixti, index);
				if (name === undefined) return undefined;
				push(name, marks && context.externNameSpans?.(ixti, index) === true);
				break;
			}
			case 0x1a: {
				const ixti = reader.u16();
				const sheet = prefix(ixti);
				const row = reader.u16();
				push(sheet + cellText(readLoc(row, reader.u16(), options.shared === true, options)), context.sheetSpans?.(ixti));
				break;
			}
			case 0x1b: {
				const sheet = prefix(reader.u16());
				const rows = [reader.u16(), reader.u16()] as const;
				const cols = [reader.u16(), reader.u16()] as const;
				const relative = options.shared === true;
				const [first, last] = [readLoc(rows[0], cols[0], relative, options), readLoc(rows[1], cols[1], relative, options)];
				push(sheet + areaText(first, last), true);
				break;
			}
			case 0x1c:
				push(`${prefix(reader.u16())}#REF!`);
				reader.skip(4);
				break;
			case 0x1d:
				push(`${prefix(reader.u16())}#REF!`);
				reader.skip(8);
				break;
			default:
				return undefined;
		}
	}
	meter.read = reader.pos;
	closeSpans();
	return stack.length === 1 ? stack[0] : undefined;
}

/** `PtgAttr`: control tokens that do not change the formula text, `SUM` shortcut, whitespace. */
function readAttr(
	reader: ByteReader,
	sum: () => void,
	whitespace: (kind: 'open' | 'close', text: string) => void,
): void {
	const flags = reader.u8();
	if (flags & 0x04) {
		const count = reader.u16();
		reader.skip((count + 1) * 2);
		return;
	}
	if (flags & 0x40) {
		const type = reader.u8();
		const count = reader.u8();
		const char = type % 2 === 1 && type < 6 ? '\n' : ' ';
		if (type === 0 || type === 1 || type === 2 || type === 3)
			whitespace('open', char.repeat(count));
		else if (type === 4 || type === 5) whitespace('close', char.repeat(count));
		return;
	}
	reader.skip(2);
	if (flags & 0x10) sum();
}
