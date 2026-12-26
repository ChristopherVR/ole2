/**
 * Writes the lines of an Excel 5.0/95 module as source text. The code of a
 * line keeps everything the editor needs to show it again, down to where
 * comments and continued lines stand, so this gives back the text of the line.
 *
 * @module vba3-source
 */

import { decodeVbaText } from './vba-codepage.js';
import { malformedVba3, Vba3Reader, type Vba3Directory } from './vba3-project.js';
import { VBA3_NAMED, type Vba3ModuleData, type Vba3Procedure, type Vba3Type, type Vba3Variable } from './vba3-module.js';
import { VBA3_OPCODES } from './vba3-opcodes.js';

const TYPES: Readonly<Record<number, string>> = {
	2: 'Integer', 3: 'Long', 4: 'Single', 5: 'Double', 6: 'Currency', 7: 'Date', 8: 'String', 9: 'Object', 11: 'Boolean', 12: 'Variant', 17: 'Byte',
};
/** Of a parameter of a DLL. The samples have it only without a second copy to compare. */
const ANY = 24;
/** Characters behind a name that give its type. */
const SUFFIXES: Readonly<Record<number, string>> = { 0: '', 2: '%', 3: '&', 4: '!', 5: '#', 6: '@', 8: '$' };
/** In place of a type: the name stands in brackets, as a cell reference does. */
const BRACKETS = 32;
const CONVERSIONS: Readonly<Record<number, string>> = { 2: 'CInt', 3: 'CLng', 4: 'CSng', 5: 'CDbl', 6: 'CCur', 7: 'CDate', 8: 'CStr', 11: 'CBool', 12: 'CVar', 17: 'CByte' };
const BINARY = new Set(['Imp', 'Eqv', 'Xor', 'Or', 'And', '=', '<>', '<=', '>=', '<', '>', '+', '-', 'Mod', '\\', '*', '/', '&', 'Like', '^', 'Is']);
/** Functions with an instruction of their own, which take all they are given. */
const FUNCTIONS: Readonly<Record<string, readonly [string, number]>> = {
	Abs: ['Abs', 1], Fix: ['Fix', 1], Int: ['Int', 1], Sgn: ['Sgn', 1], Len: ['Len', 1], LenB: ['LenB', 1], Dir: ['Dir', 2], CurDir: ['CurDir', 1], FreeFile: ['FreeFile', 1],
	InStr: ['InStr', 2], InStr3: ['InStr', 3], InStr4: ['InStr', 4], InStrB: ['InStrB', 2], InStrB3: ['InStrB', 3], InStrB4: ['InStrB', 4], StrComp: ['StrComp', 2], StrComp3: ['StrComp', 3],
	Format: ['Format', 2], ErrorFn: ['Error', 1], Mid: ['Mid', 3], MidB: ['MidB', 3], StringVariant: ['String', 2], String: ['String$', 2],
};
/** Statements that are only words. */
const WORDS: Readonly<Record<string, string>> = {
	Do: 'Do', Loop: 'Loop', Wend: 'Wend', Stop: 'Stop', End: 'End', Next: 'Next', Return: 'Return', CloseAll: 'Close', CaseElse: 'Case Else', ElseBlock: 'Else', EndWith: 'End With',
	EndSelect: 'End Select', EndType: 'End Type', EndIfBlock: 'End If', EndSub: 'End Sub', EndFunction: 'End Function', EndProperty: 'End Property', ExitDo: 'Exit Do', ExitFor: 'Exit For',
	ExitSub: 'Exit Sub', ExitFunction: 'Exit Function', ExitProperty: 'Exit Property', DoEvents: 'DoEvents',
};
const PREFIXED: Readonly<Record<string, readonly [string, string]>> = {
	DoWhile: ['Do While ', ''], DoUntil: ['Do Until ', ''], LoopWhile: ['Loop While ', ''], LoopUntil: ['Loop Until ', ''], While: ['While ', ''], With: ['With ', ''],
	If: ['If ', ' Then'], IfBlock: ['If ', ' Then'], ElseIf: ['ElseIf ', ' Then'], SelectCase: ['Select Case ', ''], NextVariable: ['Next ', ''], Error: ['Error ', ''],
};
const OPTIONS = ['Option Base 0', 'Option Base 1', 'Option Compare Text', 'Option Compare Binary', 'Option Explicit', 'Option Private Module'];
/** The numbers that `FileAttr` gives for them. */
const MODES: Readonly<Record<number, string>> = { 1: 'Input', 2: 'Output', 4: 'Random', 8: 'Append', 32: 'Binary' };
const SPECIAL = ['False', 'True', 'Null', 'Empty'];

/**
 * Instructions that no sample has. Their numbers follow from the order of all, which is that of later
 * versions: between any two that samples have, the number of those in the middle is right.
 */
const UNCONFIRMED = new Set((
	'Imp Eqv \\ Fix LenB LoadLeft Bang Index CallBang StoreBang StoreIndex StoreBangArgs SetMember SetBang SetIndex SetMemberArgs SetBangArgs WithBang WithCallBang StoreWithBang ' +
	'StoreWithBangArgs SetWith SetWithBang SetWithArgs SetWithBangArgs Case> Case>= Case<= Case<> DoEvents EndProperty Erase Error ExitProperty CurDir InStr InStr3 InStr4 InStrB InStrB3 ' +
	'InStrB4 MidB StrComp StrComp3 StringVariant String GoSub TypeOf Let LineInput Date Octal OctalLong Single Lock LSet Me MidStatement MidBStatement Name New OnGoSub OnGoTo ' +
	'PrintComma PrintItemComma PrintLine Tab Rem Return Seek Unlock'
).split(' '));

/** A token of a source line, as continued lines count them. */
const TOKEN = /"(?:[^"]|"")*"|'.*$|#[\d/ :APM-]*[/:][\d/ :APM-]*#|&[HO][0-9A-F]+&?|(?:\d+\.?\d*|\.\d+)(?:E[+-]\d+)?[%&!#@]?|\[[^\]]*\]|[\p{L}_][\p{L}\p{N}_]*[%&!#@$]?|:=|<>|<=|>=|\S/gu;

/** A number as Visual Basic shows it, with 15 digits or, for `Single`, seven. */
export function vbaNumber(value: number, digits: number): string {
	if (!Number.isFinite(value)) return malformedVba3('a number that is none');
	if (value === 0) return '0';
	const [mantissa, power] = value.toExponential(digits - 1).split('e') as [string, string];
	const exponent = Number(power);
	const kept = mantissa.replace('.', '').replace(/0+$/, '');
	const sign = kept.startsWith('-') ? '-' : '';
	const plain = kept.replace('-', '');
	if (exponent >= digits || exponent < 0 && plain.length - exponent - 1 > digits) {
		return `${sign}${plain[0]}${plain.length > 1 ? `.${plain.slice(1)}` : ''}E${exponent < 0 ? '-' : '+'}${String(Math.abs(exponent)).padStart(2, '0')}`;
	}
	if (exponent < 0) return `${sign}0.${'0'.repeat(-exponent - 1)}${plain}`;
	const whole = plain.slice(0, exponent + 1).padEnd(exponent + 1, '0');
	return `${sign}${whole}${plain.length > exponent + 1 ? `.${plain.slice(exponent + 1)}` : ''}`;
}

/** A `Currency` value, which counts ten-thousandths, with its suffix. */
function vbaCurrency(value: bigint): string {
	const sign = value < 0n ? '-' : '';
	const size = value < 0n ? -value : value;
	const part = String(size % 10000n).padStart(4, '0').replace(/0+$/, '');
	return `${sign}${size / 10000n}${part && `.${part}`}@`;
}

/** A date between `#`, which Visual Basic always writes the American way. */
function vbaDate(value: number): string {
	if (!Number.isFinite(value) || value < -657434 || value >= 2958466) return malformedVba3('a date that is none');
	const seconds = Math.round(Math.abs(value % 1) * 86400);
	const date = new Date(Date.UTC(1899, 11, 30) + Math.trunc(value) * 86400000);
	const day = `${date.getUTCMonth() + 1}/${date.getUTCDate()}/${date.getUTCFullYear()}`;
	const [hour, minute, second] = [Math.floor(seconds / 3600), Math.floor(seconds / 60) % 60, seconds % 60];
	const time = `${hour % 12 || 12}:${String(minute).padStart(2, '0')}:${String(second).padStart(2, '0')} ${hour < 12 ? 'AM' : 'PM'}`;
	return `#${[Math.trunc(value) || !seconds ? day : '', seconds ? time : ''].filter(Boolean).join(' ')}#`;
}

const unsupported = (what: string): never => malformedVba3(`${what} of which no sample was found`);

class LineWriter {
	/** Whether an instruction was read by its place alone. */
	unconfirmed = false;
	readonly #stack: (string | undefined)[] = [];
	#text = '';
	#breaks: Uint8Array | undefined;
	#cases: string[] = [];
	#first = false;
	#set = '';
	#comment = 0;
	#label = false;

	constructor(readonly directory: Vba3Directory, readonly module: Vba3ModuleData, readonly indent: number) {}

	#pop(): string {
		if (!this.#stack.length) malformedVba3('code that takes more than there is');
		return this.#stack.pop() ?? '';
	}
	#take(count: number): string[] {
		if (count > this.#stack.length) malformedVba3('code that takes more than there is');
		return count ? this.#stack.splice(-count).map((item) => item ?? '') : [];
	}
	#push(text: string): void {
		this.#stack.push(text);
	}
	#name(id: number, type = 0): string {
		if (type === BRACKETS) return `[${this.directory.name(id)}]`;
		const suffix = SUFFIXES[type] ?? unsupported('a name with a type');
		const name = this.directory.name(id);
		return (/^(?:[\p{L}_][\p{L}\p{N}_]*|\d+)$/u.test(name) ? name : `[${name}]`) + suffix;
	}
	#type(type: Vba3Type): string {
		if (type.code === VBA3_NAMED) return this.#name(type.name!);
		if (type.code === ANY) {
			this.unconfirmed = true;
			return 'Any';
		}
		return TYPES[type.code] ?? unsupported('a type');
	}
	#args(count: number): string {
		return this.#take(count).join(', ');
	}

	/** A variable with its bounds or value from the stack. */
	#variable({ name, type, typed }: Vba3Variable, constant: boolean, column: number | undefined, suffix: number): string {
		let text = this.#name(name, suffix);
		let as = type.element ?? type;
		let length = '';
		const values = this.#stack.splice(0);
		const value = constant ? values.pop() : undefined;
		if (as.code === 0x20) {
			length = ` * ${values.pop() ?? ''}`;
			as = { code: 8 };
		}
		if (type.element || values.length) text += `(${bounds(values)})`;
		if (typed) {
			const gap = column === undefined ? 1 : column - this.indent - this.#text.length - text.length;
			text += `${' '.repeat(Math.max(1, gap))}As ${this.#type(as)}${length}`;
		}
		return constant ? `${text} = ${value ?? ''}` : text;
	}

	#procedure(item: Vba3Procedure, kind: number): string {
		const isFunction = (item.shape & 0x8000) !== 0;
		const scope = kind & 4 ? 'Public ' : item.flags & 8 ? '' : 'Private ';
		if (isFunction !== ((kind & 2) !== 0)) malformedVba3('a procedure of two kinds');
		const word = isFunction ? 'Function' : 'Sub';
		const parameters = item.parameters.map((parameter, index) => {
			const array = parameter.type.element ? '()' : '';
			const type = parameter.typed ? ` As ${this.#type(parameter.type.element ?? parameter.type)}` : '';
			return `${index >= item.parameters.length - item.optional ? 'Optional ' : ''}${parameter.byValue ? 'ByVal ' : ''}${this.#name(parameter.name)}${array}${type}`;
		});
		const name = this.#name(item.name);
		let from = '';
		if (item.library !== undefined) {
			const entry = decodeVbaText(item.entry!, this.directory.codePage);
			from = ` Lib "${this.directory.name(item.library)}"${entry === name ? '' : ` Alias "${entry}"`} `;
		}
		const result = isFunction && item.flags & 0x20 && item.result ? ` As ${this.#type(item.result)}` : '';
		return `${scope}${from ? 'Declare ' : ''}${word} ${name}${from}(${parameters.join(', ')})${result}`;
	}

	#call(target: string, count: number, bare: boolean): string {
		const args = this.#args(count);
		if (bare) return args ? `${target} ${args}` : target;
		return args || count ? `Call ${target}(${args})` : `Call ${target}`;
	}

	#store(target: string): void {
		this.#say(`${this.#set}${target} = ${this.#pop()}`);
		this.#set = '';
	}

	#say(text: string): void {
		this.#text += text;
	}

	/** Pad so that the next character stands in a column of the editor; 0 stands for one space. */
	#to(column: number): void {
		// The column counts in the last line of a continued one.
		const last = this.#breaks && this.#text ? this.#broken(true).split('\r\n') : [];
		const gap = column - (last.length > 1 ? last.at(-1)!.length : this.indent + this.#text.length);
		this.#say(' '.repeat(column ? Math.max(this.#text ? 1 : 0, gap) : this.#text ? 1 : 0));
	}

	/** The line with the spaces in front of it, unless a label stands there. */
	write(code: Uint8Array): string {
		const stream = new Vba3Reader(code);
		while (stream.at < code.length) {
			const word = stream.u16();
			const item = VBA3_OPCODES[word & 0x3ff];
			if (item === undefined) malformedVba3(`an unknown instruction ${word & 0x3ff}`);
			const [op, operands] = /:[a-z]+$/.test(item!) ? (item!.split(/:(?=[a-z]+$)/) as [string, string]) : [item!, ''];
			this.#run(op, word >> 10, operands, stream);
		}
		if (this.#stack.length) malformedVba3('code that leaves something over');
		const text = this.#broken();
		return this.#label ? text : ' '.repeat(this.indent) + text;
	}

	#run(op: string, kind: number, operands: string, stream: Vba3Reader): void {
		if (UNCONFIRMED.has(op)) this.unconfirmed = true;
		const text = (): string => {
			const size = stream.u16();
			const data = stream.take(size);
			if (size & 1) stream.take(1);
			return decodeVbaText(data, this.directory.codePage);
		};
		const name = (): string => this.#name(stream.u16(), kind);
		if (BINARY.has(op)) {
			const [left, right] = this.#take(2);
			return this.#push(`${left} ${op} ${right}`);
		}
		if (Object.hasOwn(FUNCTIONS, op)) {
			const [word, count] = FUNCTIONS[op]!;
			if (count > this.#stack.length) malformedVba3('code that takes more than there is');
			const args = this.#stack.splice(-count);
			while (args.length && args.at(-1) === undefined) args.pop();
			return this.#push(`${word}${SUFFIXES[kind] ?? unsupported('a name with a type')}${args.length ? `(${args.map((item) => item ?? '').join(', ')})` : ''}`);
		}
		if (Object.hasOwn(WORDS, op)) return this.#say(WORDS[op]!);
		if (Object.hasOwn(PREFIXED, op)) return this.#say(PREFIXED[op]![0] + this.#pop() + PREFIXED[op]![1]);
		switch (op) {
			case 'Not': return this.#push(`Not ${this.#pop()}`);
			case 'Neg': return this.#push(`-${this.#pop()}`);
			case 'Paren': return this.#push(`(${this.#pop()})`);
			case 'Sharp': return this.#push(`#${this.#pop()}`);
			case 'ByVal': return this.#push(`ByVal ${this.#pop()}`);
			case 'Omitted': return this.#push('');
			case 'Named': { const word = name(); return this.#push(`${word}:=${this.#pop()}`); }
			// Values.
			case 'Load': case 'LoadLeft': return this.#push(name());
			case 'Member': return this.#push(`${this.#pop()}.${name()}`);
			case 'Bang': return this.#push(`${this.#pop()}!${name()}`);
			case 'WithMember': return this.#push(`.${name()}`);
			case 'WithBang': return this.#push(`!${name()}`);
			case 'Index': { const target = this.#pop(); return this.#push(`${target}(${this.#args(stream.u16())})`); }
			case 'Call': { const target = name(); return this.#push(`${target}(${this.#args(stream.u16())})`); }
			case 'CallMember': { const target = `${this.#pop()}.${name()}`; return this.#push(`${target}(${this.#args(stream.u16())})`); }
			case 'CallBang': { const target = `${this.#pop()}!${name()}`; return this.#push(`${target}(${this.#args(stream.u16())})`); }
			case 'WithCall': { const target = `.${name()}`; return this.#push(`${target}(${this.#args(stream.u16())})`); }
			case 'WithCallBang': { const target = `!${name()}`; return this.#push(`${target}(${this.#args(stream.u16())})`); }
			case 'Me': return this.#push('Me');
			case 'Nothing': return this.#push('Nothing');
			case 'Special': return this.#push(SPECIAL[kind] ?? unsupported('a constant'));
			case 'Number': return this.#push(String(stream.u16()));
			case 'NumberLong': { const value = stream.u32() | 0; return this.#push(`${value}${value >= -0x8000 && value < 0x8000 ? '&' : ''}`); }
			case 'Hex': return this.#push(`&H${stream.u16().toString(16).toUpperCase()}`);
			case 'HexLong': { const value = stream.u32(); return this.#push(`&H${value.toString(16).toUpperCase()}${value < 0x10000 ? '&' : ''}`); }
			case 'Octal': return this.#push(`&O${stream.u16().toString(8)}`);
			case 'OctalLong': { const value = stream.u32(); return this.#push(`&O${value.toString(8)}${value < 0x10000 ? '&' : ''}`); }
			case 'Currency': { const data = stream.take(8); return this.#push(vbaCurrency(new DataView(data.buffer, data.byteOffset, 8).getBigInt64(0, true))); }
			case 'Date': { const data = stream.take(8); return this.#push(vbaDate(new DataView(data.buffer, data.byteOffset, 8).getFloat64(0, true))); }
			case 'New': return this.#push(`New ${this.#type(this.module.type(stream.u16()))}`);
			case 'TypeOf': return this.#push(`TypeOf ${this.#pop()} Is ${this.#type(this.module.type(stream.u16()))}`);
			case 'Double': { const data = stream.take(8); const value = vbaNumber(new DataView(data.buffer, data.byteOffset, 8).getFloat64(0, true), 15); return this.#push(/[.E]/.test(value) ? value : `${value}#`); }
			case 'Single': { const data = stream.take(4); return this.#push(`${vbaNumber(new DataView(data.buffer, data.byteOffset, 4).getFloat32(0, true), 7)}!`); }
			case 'Text': return this.#push(`"${text().replaceAll('"', '""')}"`);
			case 'OptionBase': this.#stack.push(undefined); return;
			case 'Default': this.#stack.push(undefined); return;
			case 'Convert': return this.#push(`${CONVERSIONS[kind] ?? unsupported('a conversion')}(${this.#pop()})`);
			case 'ConvertVariant': return this.#push(`CVErr(${this.#pop()})`);
			case 'LBound': case 'UBound': { const args = this.#take(stream.u16() + 1); return this.#push(`${op}(${args.join(', ')})`); }
			// Statements that give or call.
			case 'SetStatement': this.#set = 'Set '; return;
			case 'Let': this.#set = 'Let '; return;
			case 'Store': case 'Set': return this.#store(name());
			case 'StoreMember': case 'SetMember': return this.#store(`${this.#pop()}.${name()}`);
			case 'StoreBang': case 'SetBang': return this.#store(`${this.#pop()}!${name()}`);
			case 'StoreWith': case 'SetWith': return this.#store(`.${name()}`);
			case 'StoreArgs': case 'SetArgs': { const target = name(); return this.#store(`${target}(${this.#args(stream.u16())})`); }
			case 'StoreMemberArgs': case 'SetMemberArgs': { const target = `${this.#pop()}.${name()}`; return this.#store(`${target}(${this.#args(stream.u16())})`); }
			case 'StoreWithArgs': case 'SetWithArgs': { const target = `.${name()}`; return this.#store(`${target}(${this.#args(stream.u16())})`); }
			case 'StoreIndex': case 'SetIndex': { const target = this.#pop(); return this.#store(`${target}(${this.#args(stream.u16())})`); }
			case 'Do_': case 'DoMember': case 'DoWithMember': {
				const target = (op === 'DoMember' ? `${this.#pop()}.` : op === 'DoWithMember' ? '.' : '') + this.#name(stream.u16());
				return this.#say(this.#call(target, stream.u16(), (kind & 16) !== 0));
			}
			case 'LSet': case 'RSet': { const [value, target] = this.#take(2); return this.#say(`${op} ${target} = ${value}`); }
			case 'MidStatement': case 'MidBStatement': {
				const [target, start, count, value] = this.#stack.splice(-4);
				if (target === undefined || start === undefined || value === undefined) malformedVba3('code that takes more than there is');
				return this.#say(`${op === 'MidStatement' ? 'Mid' : 'MidB'}${SUFFIXES[kind] ?? ''}(${target}, ${start}${count === undefined ? '' : `, ${count}`}) = ${value}`);
			}
			case 'Name': { const [from, to] = this.#take(2); return this.#say(`Name ${from} As ${to}`); }
			// Blocks.
			case 'Then_': return this.#say(' ');
			case 'Else': return this.#say(' Else');
			case 'EndIf': case 'EndContext': case 'EndImmediate': case 'Context': return;
			case 'Colon': stream.u16(); return this.#say(': ');
			case 'For': { const [variable, from, to] = this.#take(3); return this.#say(`For ${variable} = ${from} To ${to}`); }
			case 'ForStep': { const [variable, from, to, step] = this.#take(4); return this.#say(`For ${variable} = ${from} To ${to} Step ${step}`); }
			case 'ForEach': { const [variable, group] = this.#take(2); return this.#say(`For Each ${variable} In ${group}`); }
			case 'Case': this.#cases.push(this.#pop()); return;
			case 'CaseTo': { const [from, to] = this.#take(2); this.#cases.push(`${from} To ${to}`); return; }
			case 'Case>': case 'Case<': case 'Case>=': case 'Case<=': case 'Case<>': case 'Case=': this.#cases.push(`Is ${op.slice(4)} ${this.#pop()}`); return;
			case 'CaseDone': this.#say(`Case ${this.#cases.splice(0).join(', ')}`); return;
			case 'GoTo': case 'GoSub': return this.#say(`${op} ${name()}`);
			case 'OnError': {
				const label = stream.u16();
				if (kind === 2) this.unconfirmed = true;
				return this.#say(kind === 1 ? 'On Error Resume Next' : kind === 2 ? 'On Error GoTo 0' : `On Error GoTo ${this.#name(label)}`);
			}
			case 'Resume': { const label = stream.u16(); if (kind !== 1) this.unconfirmed = true; return this.#say(kind === 1 ? 'Resume Next' : label === 0xffff ? 'Resume' : `Resume ${this.#name(label)}`); }
			case 'Label': this.#say(`${name()}:`); return this.#gap(stream);
			case 'LineNumber': this.#say(this.directory.name(stream.u16())); return this.#gap(stream);
			// Declarations.
			case 'Option': if (kind === 2 || kind === 3 || kind === 5) this.unconfirmed = true; return this.#say(OPTIONS[kind] ?? unsupported('an option'));
			case 'Dim': {
				if (![0, 1, 4, 5, 8, 9, 16, 17, 32].includes(kind)) unsupported('a kind of declaration');
				const scope = kind & 8 ? 'Public ' : kind & 4 ? 'Global ' : kind & 16 ? 'Private ' : kind & 32 ? 'Static ' : '';
				this.#say(`${scope}${kind & 1 ? 'Const ' : scope ? '' : 'Dim '}`);
				this.#first = true;
				return;
			}
			case 'DimNext': this.#first = true; return;
			case 'Variable': {
				const variable = this.module.variable(stream.u16());
				const column = kind & 16 ? stream.u16() : undefined;
				if (!this.#first) this.#say(', ');
				this.#first = false;
				return this.#say(this.#variable(variable, (kind & 3) === 2, column, 0));
			}
			case 'Type': return this.#say(`${kind & 1 ? 'Private ' : ''}Type ${this.#name(this.module.typeName(stream.u16()))}`);
			case 'Procedure': if (kind & ~4 && (kind & ~4) !== 1 && (kind & ~4) !== 2) unsupported('a kind of procedure'); return this.#say(this.#procedure(this.module.procedure(stream.u16()), kind));
			case 'Redim': case 'RedimAs': {
				const target = this.#name(stream.u16());
				const count = stream.u16();
				const type = this.module.type(stream.u16());
				const values = this.#stack.splice(0);
				if (values.length !== count * 2) malformedVba3('bounds that do not fit');
				this.#say(this.#text.startsWith('ReDim') ? ', ' : `ReDim ${kind & 16 ? 'Preserve ' : ''}`);
				return this.#say(`${target}(${bounds(values)})${op === 'RedimAs' ? ` As ${this.#type(type.element ?? type)}` : ''}`);
			}
			case 'Erase': return this.#say(`Erase ${this.#args(stream.u16())}`);
			// Files and printing.
			case 'Debug': return this.#push('Debug');
			case 'PrintObject': return this.#say(`${this.#pop()}.Print`);
			case 'PrintChannel': return this.#say(`Print ${this.#pop()},`);
			case 'Write': return this.#say(`Write ${this.#pop()},`);
			case 'Spc': case 'Tab': return this.#say(` ${op}(${this.#pop()})`);
			case 'PrintItemLine': return this.#say(` ${this.#pop()}`);
			case 'PrintItemSemicolon': return this.#say(` ${this.#pop()};`);
			case 'PrintItemComma': return this.#say(` ${this.#pop()},`);
			case 'PrintSemicolon': return this.#say(';');
			case 'PrintComma': return this.#say(',');
			case 'PrintEnd': case 'PrintLine': return;
			case 'Input': this.#say(`Input ${this.#pop()}`); return;
			case 'InputItem': return this.#say(`, ${this.#pop()}`);
			case 'InputDone': return;
			case 'Close': return this.#say(`Close ${this.#args(stream.u16())}`);
			case 'Open': return this.#open(stream.u16());
			case 'Get': case 'Put': { const [channel, record, variable] = this.#take(3); return this.#say(`${op} ${channel}, ${record}, ${variable}`); }
			case 'LineInput': { const [channel, variable] = this.#take(2); return this.#say(`Line Input ${channel}, ${variable}`); }
			case 'Seek': { const [channel, place] = this.#take(2); return this.#say(`Seek ${channel}, ${place}`); }
			case 'Lock': case 'Unlock': {
				const [channel, from, to] = this.#stack.splice(-3);
				if (channel === undefined) malformedVba3('code that takes more than there is');
				return this.#say(`${op} ${channel}${from === undefined ? '' : `, ${from}`}${to === undefined ? '' : ` To ${to}`}`);
			}
			case 'OnGoTo': case 'OnGoSub': {
				const labels = new Vba3Reader(stream.take(stream.u16()));
				if (labels.bytes.length & 1) malformedVba3('a jump without places');
				const names = Array.from({ length: labels.bytes.length / 2 }, () => this.#name(labels.u16()));
				return this.#say(`On ${this.#pop()} ${op.slice(2)} ${names.join(', ')}`);
			}
			// Text.
			case 'Continue': { const size = stream.u16(); this.#breaks = stream.take(size); if (size & 3) malformedVba3('a continued line without places'); return; }
			case 'Comment': { this.#to(stream.u16()); this.#comment = this.#text.length + 1; return this.#say(`'${text()}`); }
			case 'Rem': return this.#say(`Rem${text()}`);
			case 'Raw': return this.#say(text());
			default: return unsupported(`the instruction ${op}${operands && ` ${operands}`}`);
		}
	}

	#gap(stream: Vba3Reader): void {
		this.#label = true;
		if (stream.at < stream.bytes.length) this.#say(' '.repeat(Math.max(1, this.indent - this.#text.length)));
	}

	#open(mode: number): void {
		const [name, channel, length] = this.#stack.splice(-3);
		const use = MODES[mode] ?? unsupported(`the file mode ${mode}`);
		if (name === undefined || channel === undefined) malformedVba3('code that takes more than there is');
		this.#say(`Open ${name} For ${use} As ${channel}${length === undefined ? '' : ` Len = ${length}`}`);
	}

	/** The line with its breaks: for each the number of tokens in front of it and the column behind it. */
	#broken(partly = false): string {
		if (!this.#breaks) return this.#text;
		const places = new Vba3Reader(this.#breaks);
		const tokens = [...this.#text.matchAll(TOKEN)];
		let result = '';
		let from = 0;
		while (places.at < places.bytes.length) {
			const token = places.u16();
			const place = places.u16();
			if (place & 0x8000) {
				// Inside a comment the place counts its characters, from the end of the 16-bit range down.
				const next = this.#comment + 0x10000 - place;
				result += `${this.#text.slice(from, next).trimEnd()} _\r\n`;
				from = Math.max(from, next);
				continue;
			}
			if (partly && token >= tokens.length) break;
			// A break behind the last token continues with an empty line.
			const next = tokens[token]?.index ?? (token === tokens.length ? this.#text.length : malformedVba3('a continued line that ends too soon'));
			const column = Math.min(place, 1023);
			result += `${this.#text.slice(from, next).trimEnd()} _\r\n${next < this.#text.length ? ' '.repeat(column) : ''}`;
			from = next;
		}
		return result + this.#text.slice(from);
	}
}

function bounds(values: readonly (string | undefined)[]): string {
	if (values.length % 2) malformedVba3('bounds that do not fit');
	return Array.from({ length: values.length / 2 }, (_, index) => {
		const [from, to] = [values[index * 2], values[index * 2 + 1]];
		return from === undefined ? to : `${from} To ${to}`;
	}).join(', ');
}

/** The text of a line, and whether all its instructions are ones that samples confirm. */
export function vba3LineText(directory: Vba3Directory, module: Vba3ModuleData, indent: number, code: Uint8Array): { text: string; confirmed: boolean } {
	const line = new LineWriter(directory, module, indent);
	const text = line.write(code);
	return { text, confirmed: !line.unconfirmed };
}
