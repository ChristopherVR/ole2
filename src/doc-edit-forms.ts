/**
 * Add, fill in and change form fields. The settings of a field are one FFData
 * record; a change stores a new record, because the old one can be shared.
 *
 * @module doc-edit-forms
 */
import { addBookmark, removeBookmark, renameBookmark } from './doc-edit-bookmarks.js';
import { refuse } from './doc-edit-error.js';
import { removeField, wrapField } from './doc-edit-fields.js';
import type { DocNewFieldOptions } from './doc-edit-fields.js';
import { flag, integer } from './doc-edit-format.js';
import { replaceText } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { relocate } from './doc-edit-pictures.js';
import { DataStore, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { buildFormField, FORM_FIELD_TYPES, FORM_TEXT_TYPES, formDataAt } from './doc-form-fields.js';
import type { DocFormField, DocFormFieldType } from './doc-form-fields.js';
import type { DocField } from './doc-objects-types.js';

type Mutable<T> = { -readonly [K in keyof T]?: T[K] };

/** Changes to a form field. Settings of another type of field are refused; properties left out are unchanged. */
export interface DocFormFieldChange extends Omit<Mutable<DocFormField>, 'type' | 'dataOffset' | 'helpText' | 'statusText' | 'sizePt'> {
	/** `null` leaves the text to Word. */
	helpText?: string | null;
	statusText?: string | null;
	/** `null` makes the box follow the size of the text. */
	sizePt?: number | null;
}

export interface DocNewFormFieldOptions extends DocFormFieldChange, DocNewFieldOptions {
	type: DocFormFieldType;
	/** Text of a text field; its default text when left out. */
	text?: string;
}

const COMMON = ['name', 'enabled', 'calculateOnExit', 'helpText', 'statusText', 'entryMacro', 'exitMacro'];
const OWN: Record<DocFormFieldType, readonly string[]> = {
	text: ['textType', 'defaultText', 'maxLength', 'format'],
	checkbox: ['checked', 'defaultChecked', 'sizePt'],
	dropdown: ['entries', 'selected', 'defaultSelected'],
};
/** What Word shows for an empty text field. */
const BLANK = '\u2002'.repeat(5);

const text = (value: unknown, max: number): string =>
	typeof value === 'string' && value.length <= max && !/[\u0000-\u0008\u000a-\u001f]/u.test(value) ? value : refuse('invalid-form-field');

type Settings = Omit<DocFormField, 'dataOffset'>;

/** `old` with the change applied, checked against the limits of FFData. */
function merge(old: Settings, change: DocFormFieldChange, extra: readonly string[] = []): Settings {
	if (change === null || typeof change !== 'object') return refuse('invalid-form-field');
	const allowed = [...COMMON, ...OWN[old.type], ...extra];
	for (const [key, value] of Object.entries(change)) if (value !== undefined && !allowed.includes(key)) refuse('invalid-form-field');
	const pick = <K extends keyof DocFormFieldChange & keyof Settings>(key: K) => (change[key] === undefined ? old[key] : change[key] ?? undefined);
	const common = {
		type: old.type, name: text(pick('name'), 20), enabled: flag(pick('enabled')) === 1, calculateOnExit: flag(pick('calculateOnExit')) === 1,
		helpText: pick('helpText') === undefined ? undefined : text(pick('helpText'), 255),
		statusText: pick('statusText') === undefined ? undefined : text(pick('statusText'), 138),
		entryMacro: text(pick('entryMacro'), 32), exitMacro: text(pick('exitMacro'), 32),
	};
	if (old.type === 'text') {
		const textType = pick('textType')!;
		if (!FORM_TEXT_TYPES.includes(textType)) refuse('invalid-form-field');
		const defaultText = text(pick('defaultText'), 255);
		if (defaultText && (textType === 'currentDate' || textType === 'currentTime')) refuse('invalid-form-field');
		return { ...common, textType, defaultText, maxLength: integer(pick('maxLength'), 0, 32767), format: text(pick('format'), 64) };
	}
	if (old.type === 'checkbox') {
		const size = pick('sizePt');
		if (size !== undefined) integer(size * 2, 2, 3168);
		return { ...common, checked: flag(pick('checked')) === 1, defaultChecked: flag(pick('defaultChecked')) === 1, sizePt: size };
	}
	const entries = pick('entries');
	if (!Array.isArray(entries) || entries.length > 25) return refuse('invalid-form-field');
	const last = Math.max(0, entries.length - 1);
	// A shorter list keeps the choice only while it exists.
	const index = (key: 'selected' | 'defaultSelected') => (change[key] === undefined ? Math.min(old[key]!, last) : integer(change[key], 0, last));
	return { ...common, entries: entries.map((e) => text(e, 255)), selected: index('selected'), defaultSelected: index('defaultSelected') };
}

const formOf = (field: DocField): DocFormField => field.formField ?? refuse('not-a-form-field');

/** The bookmark Word keeps around a form field. */
const ownBookmark = (src: EditSource, field: DocField) =>
	src.bookmarks.find((b) => b.name === formOf(field).name && b.cpStart >= field.cpBegin && b.cpStart <= field.cpBegin + 1 && b.cpEnd === field.cpEnd + 1);

/** Add a form field with its bookmark. */
export function insertFormField(src: EditSource, at: number, options: DocNewFormFieldOptions): EditOutcome {
	const { type, text: value, characterFormat, ...change } = options ?? refuse('invalid-form-field');
	if (!Object.hasOwn(FORM_FIELD_TYPES, type)) return refuse('invalid-form-field');
	if (value !== undefined && type !== 'text') refuse('invalid-form-field');
	const names = new Set(src.bookmarks.map((b) => b.name.toLowerCase()));
	const stem = { text: 'Text', checkbox: 'Check', dropdown: 'Dropdown' }[type];
	let n = 1;
	while (names.has(`${stem}${n}`.toLowerCase())) n++;
	const base = { type, name: `${stem}${n}`, enabled: true, calculateOnExit: false, helpText: undefined, statusText: undefined, entryMacro: '', exitMacro: '' };
	const settings = merge(
		type === 'text' ? { ...base, textType: 'regular', defaultText: '', maxLength: 0, format: '' }
			: type === 'checkbox' ? { ...base, checked: change.defaultChecked === true, defaultChecked: false, sizePt: undefined }
				: { ...base, entries: [], selected: change.defaultSelected ?? 0, defaultSelected: 0 }, change,
	);
	const store = new DataStore(src.ctx.data);
	const offset = store.add(buildFormField(settings));
	const shown = type !== 'text' ? '' : value !== undefined && value !== '' ? checkedText(settings, value) : settings.textType === 'calculation' ? BLANK : settings.defaultText || BLANK;
	const code = ` ${{ text: 'FORMTEXT', checkbox: 'FORMCHECKBOX', dropdown: 'FORMDROPDOWN' }[type]} `;
	let end = 0;
	return chain(src, [
		(s) => {
			const outcome = wrapField(s, at, at, { text: code, type: FORM_FIELD_TYPES[type], data: { offset, store }, endFlags: type === 'text' ? 0 : 0x20 }, shown, { characterFormat });
			end = at + code.length + shown.length + 4;
			return outcome;
		},
		(s) => ({ ...addBookmark(s, settings.name, at + 1, end), items: { bookmarks: 1 } }),
	]);
}

function checkedText(settings: Settings, value: unknown): string {
	if (typeof value !== 'string' || (settings.maxLength! > 0 && value.length > settings.maxLength!)) return refuse('invalid-form-field');
	return value;
}

/** Fill in a text field. */
export function setFormText(src: EditSource, field: DocField, value: string): EditOutcome {
	const form = formOf(field);
	if (form.type !== 'text') return refuse('field-without-result');
	const next = checkedText(form, value) || BLANK;
	return replaceText(src, field.cpSeparator! + 1, field.cpEnd, next);
}

export function formatFormField(src: EditSource, field: DocField, change: DocFormFieldChange): EditOutcome {
	const old = formOf(field);
	const next = merge(old, change);
	const at = formDataAt(src.ctx, field.cpBegin, field.cpSeparator ?? field.cpEnd)!;
	const mark = ownBookmark(src, field);
	return chain(src, [
		(s) => relocate(s, at.cp, buildFormField(next), true),
		...(next.name !== old.name && mark ? [(s: EditSource) => renameBookmark(s, mark.name, next.name)] : []),
	]);
}

export function removeFormField(src: EditSource, field: DocField): EditOutcome {
	const mark = ownBookmark(src, field);
	return chain(src, [
		...(mark ? [(s: EditSource) => ({ ...removeBookmark(s, mark.name), items: { bookmarks: -1 } })] : []),
		(s) => removeField(s, field),
	]);
}

const DOP = 31;

/** Whether only form fields can be filled in (fProtEnabled, [MS-DOC] 2.7.2). */
export const formsOnly = (src: EditSource): boolean => {
	const at = src.ctx.pair(DOP);
	return at.lcb >= 8 && (src.ctx.table[at.fc + 7]! & 2) !== 0;
};

/** Turn the protection on without a password, or off. A password is dropped with it. */
export function setFormsOnly(src: EditSource, value: boolean): EditOutcome {
	const at = src.ctx.pair(DOP);
	if (at.lcb < 82) return refuse('invalid-document');
	const dop = src.ctx.table.slice(at.fc, at.fc + at.lcb);
	const on = flag(value);
	if (on && (dop[6]! & 0x10 || dop[7]! & 0x40)) refuse('protected-document');
	dop[7] = (dop[7]! & ~2) | (on << 1);
	if (!on) dop.fill(0, 78, 82);
	return { bytes: writeEdit(src, { tables: new Map([[DOP, dop]]) }), text: src.ctx.text, moves: [] };
}
