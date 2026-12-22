/**
 * Form fields: the FFData a FORMTEXT, FORMCHECKBOX or FORMDROPDOWN field keeps
 * in the `Data` stream ([MS-DOC] 2.9.78 FFData, 2.9.79 FFDataBits, 2.9.158
 * NilPICFAndBinData).
 *
 * @module doc-form-fields
 */
import { findSprm, sprmFlag, sprmUint } from './doc-sprm.js';
import type { StoryContext } from './doc-story.js';

export type DocFormFieldType = 'text' | 'checkbox' | 'dropdown';
export type DocFormTextType = 'regular' | 'number' | 'date' | 'currentDate' | 'currentTime' | 'calculation';

export interface DocFormField {
	readonly type: DocFormFieldType;
	/** Also the name of the bookmark around the field. */
	readonly name: string;
	/** False when the user cannot fill it in. */
	readonly enabled: boolean;
	readonly calculateOnExit: boolean;
	readonly helpText: string | undefined;
	readonly statusText: string | undefined;
	readonly entryMacro: string;
	readonly exitMacro: string;
	/** Text fields. */
	readonly textType?: DocFormTextType;
	/** Default text, or the expression of a calculation. */
	readonly defaultText?: string;
	/** Longest text in characters; 0 for any length. */
	readonly maxLength?: number;
	/** Number or date picture, or a case such as `Uppercase`. */
	readonly format?: string;
	/** Check boxes. */
	readonly checked?: boolean;
	readonly defaultChecked?: boolean;
	/** Size of the box; undefined when it follows the text. */
	readonly sizePt?: number | undefined;
	/** Drop-down lists. */
	readonly entries?: readonly string[];
	/** Index of the chosen entry. */
	readonly selected?: number;
	readonly defaultSelected?: number;
	/** Where the record starts in the `Data` stream. */
	readonly dataOffset: number;
}

export const FORM_FIELD_TYPES = { text: 0x46, checkbox: 0x47, dropdown: 0x53 } as const;
export const FORM_TYPES: readonly DocFormFieldType[] = ['text', 'checkbox', 'dropdown'];
export const FORM_TEXT_TYPES: readonly DocFormTextType[] = ['regular', 'number', 'date', 'currentDate', 'currentTime', 'calculation'];
/** Selection or state that was never set: the default applies. */
export const UNSET = 25;
const HEADER = 0x44;

/** Position of the character in `[from, to)` that points at form data, and that offset. */
export function formDataAt(ctx: StoryContext, from: number, to: number): { cp: number; offset: number } | undefined {
	for (let cp = ctx.text.indexOf('\u0001', from); cp >= 0 && cp < to; cp = ctx.text.indexOf('\u0001', cp + 1)) {
		const sprms = ctx.sprmsAt(cp);
		const at = findSprm(sprms, 0x6a03);
		if (at && sprmFlag(sprms, 0x0806)) return { cp, offset: sprmUint(at) };
	}
	return undefined;
}

/** The form data at `offset` of the `Data` stream; undefined when it is damaged. */
export function readFormField(data: Uint8Array | undefined, offset: number): DocFormField | undefined {
	if (!data || offset + HEADER + 10 > data.length) return undefined;
	const v = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const end = offset + v.getInt32(offset, true);
	let at = offset + v.getUint16(offset + 4, true);
	if (end > data.length || at + 10 > end || v.getUint32(at, true) !== 0xffffffff) return undefined;
	const bits = v.getUint16(at + 4, true);
	const maxLength = v.getUint16(at + 6, true);
	const hps = v.getUint16(at + 8, true);
	at += 10;
	let bad = false;
	const word = (): number => {
		if (at + 2 > end) {
			bad = true;
			return 0;
		}
		at += 2;
		return v.getUint16(at - 2, true);
	};
	const string = (terminated: boolean): string => {
		const cch = word();
		if (bad || at + cch * 2 + (terminated ? 2 : 0) > end) {
			bad = true;
			return '';
		}
		let out = '';
		for (let i = 0; i < cch; i++) out += String.fromCharCode(v.getUint16(at + i * 2, true));
		at += cch * 2 + (terminated ? 2 : 0);
		return out;
	};
	const type = FORM_TYPES[bits & 3];
	if (!type) return undefined;
	const state = (bits >> 2) & 31;
	const name = string(true);
	const defaultText = type === 'text' ? string(true) : '';
	const standard = type === 'text' ? 0 : word();
	const format = string(true), help = string(true), status = string(true), entryMacro = string(true), exitMacro = string(true);
	const entries: string[] = [];
	if (type === 'dropdown' && !bad) {
		const extended = word() === 0xffff;
		const count = word(), extra = word();
		if (!extended || count > 0x7ff0) bad = true;
		for (let i = 0; i < count && !bad; i++) {
			entries.push(string(false));
			at += extra;
		}
	}
	if (bad || at > end) return undefined;
	const common = {
		type, name, enabled: !(bits & 0x200), calculateOnExit: (bits & 0x4000) !== 0,
		helpText: bits & 0x80 ? help : undefined, statusText: bits & 0x100 ? status : undefined, entryMacro, exitMacro, dataOffset: offset,
	};
	if (type === 'text') return { ...common, textType: FORM_TEXT_TYPES[(bits >> 11) & 7] ?? 'regular', defaultText, maxLength, format };
	if (type === 'checkbox') {
		return { ...common, checked: (state === UNSET ? standard : state) === 1, defaultChecked: standard === 1, sizePt: bits & 0x400 ? hps / 2 : undefined };
	}
	return { ...common, entries, selected: state === UNSET ? standard : state, defaultSelected: standard };
}

const u16 = (v: number) => [v & 255, v >>> 8];
const chars = (s: string) => Array.from({ length: s.length }, (_, i) => u16(s.charCodeAt(i))).flat();
const xstz = (s: string) => [...u16(s.length), ...chars(s), 0, 0];

/** A record for the `Data` stream. */
export function buildFormField(field: Omit<DocFormField, 'dataOffset'>): Uint8Array {
	const { type } = field;
	const state = type === 'text' ? 0 : type === 'checkbox' ? Number(field.checked) : field.selected!;
	const bits = FORM_TYPES.indexOf(type) | (state << 2) | (field.helpText === undefined ? 0 : 0x80) | (field.statusText === undefined ? 0 : 0x100) |
		(field.enabled ? 0 : 0x200) | (type === 'checkbox' && field.sizePt !== undefined ? 0x400 : 0) |
		(type === 'text' ? FORM_TEXT_TYPES.indexOf(field.textType!) << 11 : 0) | (field.calculateOnExit ? 0x4000 : 0) | (type === 'dropdown' ? 0x8000 : 0);
	const body = [
		255, 255, 255, 255, ...u16(bits), ...u16(type === 'text' ? field.maxLength! : 0), ...u16(type === 'checkbox' ? Math.round((field.sizePt ?? 10) * 2) : 0),
		...xstz(field.name), ...(type === 'text' ? xstz(field.defaultText!) : u16(type === 'checkbox' ? Number(field.defaultChecked) : field.defaultSelected!)),
		...xstz(type === 'text' ? field.format! : ''), ...xstz(field.helpText ?? ''), ...xstz(field.statusText ?? ''), ...xstz(field.entryMacro), ...xstz(field.exitMacro),
		...(type === 'dropdown' ? [255, 255, ...u16(field.entries!.length), 0, 0, ...field.entries!.flatMap((e) => [...u16(e.length), ...chars(e)])] : []),
	];
	const out = new Uint8Array(HEADER + body.length);
	const v = new DataView(out.buffer);
	v.setInt32(0, out.length, true);
	v.setUint16(4, HEADER, true);
	out.set(body, HEADER);
	return out;
}
