/**
 * Form controls of publications for the web: check boxes, buttons, lists and
 * text fields. Publisher draws them itself, so they have no picture.
 *
 * @module pub/form-controls
 */

import { PROP } from '../ppt/edit/shape-props.js';
import { PO } from './contents.js';
import { baseFields, insertShape, setFields } from './edit-shapes.js';
import { childrenOf, fieldOf, FT, isTrue, longField, numberOf, structField, textField, textOf, trueField, withField, type PubField } from './fields.js';
import type { Rect } from './geometry.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';

/** Kinds by their stored number; a single line of text states none. */
const KINDS = ['textBox', 'textArea', 'optionButton', 'checkBox', 'listBox', 'button'] as const;
export type PubFormControlType = (typeof KINDS)[number];
export interface PubFormControlItem {
	readonly text: string;
	readonly value: string;
	readonly selected: boolean;
}
/** Settings that a kind of control does not use are left out. */
export interface PubFormControl {
	readonly type: PubFormControlType;
	/** Name the value is sent with. For option buttons this is the group, of which one button can be selected. */
	readonly name?: string;
	/** Value a selected check box or option button sends. */
	readonly value?: string;
	readonly selected?: boolean;
	/** Text a text box starts with. */
	readonly text?: string;
	/** Most characters a single line takes. */
	readonly maximumLength?: number;
	readonly caption?: string;
	/** What a button does with the form. */
	readonly action?: 'submit' | 'reset';
	readonly multiSelect?: boolean;
	readonly required?: boolean;
	/** Show asterisks for what is typed. */
	readonly password?: boolean;
	readonly items?: readonly PubFormControlItem[];
}
export type PubFormControlChange = Partial<Omit<PubFormControl, 'type' | 'items'>> & {
	/** An item without a value sends its text. */
	readonly items?: readonly { readonly text: string; readonly value?: string; readonly selected?: boolean }[];
};
type Key = Exclude<keyof PubFormControl, 'type'>;

const SETTING = { name: 1, group: 2, value: 3, selected: 4, text: 5, maximumLength: 6, caption: 7, multiSelect: 8, required: 9, password: 0x0a, action: 0x0b, items: 0x0d } as const;
const ITEM = { text: 0, value: 1, selected: 2 } as const;
const USES: Readonly<Record<PubFormControlType, readonly Key[]>> = {
	textBox: ['name', 'text', 'maximumLength', 'required', 'password'],
	textArea: ['name', 'text', 'required'],
	optionButton: ['name', 'value', 'selected'],
	checkBox: ['name', 'value', 'selected'],
	listBox: ['name', 'multiSelect', 'items'],
	button: ['caption', 'action'],
};
const TEXTS: readonly Key[] = ['name', 'value', 'text', 'caption'];
const RESET = 1;
const MAX_TEXT = 4096;
const MAX_ITEMS = 1000;
const DEFAULT_LENGTH = 255;

const idOf = (type: PubFormControlType, key: Key): number => (type === 'optionButton' && key === 'name' ? SETTING.group : SETTING[key]);

export function decodeControl(kind: number, settings: readonly PubField[]): PubFormControl | undefined {
	const type = KINDS[kind];
	if (!type) return undefined;
	const read = (key: Key): unknown => {
		const id = idOf(type, key);
		if (TEXTS.includes(key)) return textOf(settings, id) || undefined;
		if (key === 'maximumLength') return numberOf(settings, id);
		if (key === 'action') return numberOf(settings, id) === RESET ? 'reset' : 'submit';
		if (key !== 'items') return isTrue(settings, id);
		return Object.freeze(
			childrenOf(settings, id).map(({ fields }): PubFormControlItem =>
				Object.freeze({ text: textOf(fields, ITEM.text) ?? '', value: textOf(fields, ITEM.value) ?? '', selected: isTrue(fields, ITEM.selected) }),
			),
		);
	};
	const values = USES[type].map((key) => [key, read(key)] as const).filter((entry) => entry[1] !== undefined);
	return Object.freeze({ type, ...Object.fromEntries(values) }) as PubFormControl;
}
export function readFormControl(session: PubSession, shape: number): PubFormControl | undefined {
	const fields = session.fields(shape);
	const settings = fieldOf(fields, SHAPE.controlSettings)?.fields;
	return settings && decodeControl(numberOf(fields, SHAPE.controlKind) ?? 0, settings);
}

const checkText = (value: unknown): string =>
	typeof value !== 'string' || value.length > MAX_TEXT || /[^\P{Cc}\r\n\t]/u.test(value) ? refusePub(`Texts of a form control have at most ${MAX_TEXT} printable characters`) : value;
const flag = (id: number, value: unknown): PubField | undefined =>
	typeof value !== 'boolean' ? refusePub('Settings of a form control such as selected must be true or false') : value ? trueField(id) : undefined;
function itemField(item: NonNullable<PubFormControlChange['items']>[number]): PubField {
	if (typeof item !== 'object' || item === null) refusePub('A list item needs a text');
	const text = checkText(item.text);
	const selected = flag(ITEM.selected, item.selected ?? false);
	return structField(0, [textField(ITEM.text, `${text}\0`), textField(ITEM.value, `${checkText(item.value ?? text)}\0`), ...(selected ? [selected] : [])]);
}
function encodeSetting(type: PubFormControlType, key: Key, value: unknown): PubField | undefined {
	const id = idOf(type, key);
	if (TEXTS.includes(key)) return checkText(value) ? textField(id, `${value as string}\0`) : undefined;
	if (key === 'maximumLength') {
		if (!Number.isInteger(value) || (value as number) < 1 || (value as number) > DEFAULT_LENGTH) refusePub(`The maximum length is 1 to ${DEFAULT_LENGTH}`);
		return longField(id, value as number);
	}
	if (key === 'action') {
		if (value !== 'submit' && value !== 'reset') refusePub('A button submits or resets the form');
		return value === 'reset' ? longField(id, RESET) : undefined;
	}
	if (key !== 'items') return flag(id, value);
	if (!Array.isArray(value) || value.length > MAX_ITEMS) refusePub(`A list box has at most ${MAX_ITEMS} items`);
	return { id, type: FT.array, fields: (value as NonNullable<PubFormControlChange['items']>).map(itemField) };
}
function changed(type: PubFormControlType, settings: readonly PubField[], change: PubFormControlChange): readonly PubField[] {
	if (typeof change !== 'object' || change === null) refusePub('A form control change must be an object');
	return Object.entries(change).reduce<readonly PubField[]>((fields, [key, value]) => {
		if (value === undefined) return fields;
		if (!USES[type].includes(key as Key)) refusePub(`A form control of type ${type} has no ${key}`);
		return withField(fields, idOf(type, key as Key), encodeSetting(type, key as Key, value));
	}, settings);
}
export function setFormControl(session: PubSession, shape: number, change: PubFormControlChange): void {
	const control = readFormControl(session, shape) ?? refusePub('The shape is not a form control');
	setFields(session, shape, (fields) => {
		const settings = changed(control.type, childrenOf(fields, SHAPE.controlSettings), change);
		return withField(fields, SHAPE.controlSettings, structField(SHAPE.controlSettings, settings));
	});
}
const HOST = 201;
const DEFAULTS: Readonly<Record<PubFormControlType, PubFormControlChange>> = {
	textBox: { name: 'TEXT_1', maximumLength: DEFAULT_LENGTH },
	textArea: { name: 'TEXT_AREA_1' },
	optionButton: { name: 'GROUP_1', value: 'OPTION_1' },
	checkBox: { name: 'CHECK_BOX_1', value: 'Yes' },
	listBox: { name: 'LIST_BOX_1', items: [] },
	button: { caption: 'Submit' },
};
export function addFormControl(session: PubSession, page: number, type: PubFormControlType, frame: Rect, change: PubFormControlChange, defaults = DEFAULTS[type]): number {
	const kind = KINDS.indexOf(type);
	if (kind < 0) refusePub('Unknown kind of form control');
	return insertShape(session, page, {
		type: HOST,
		object: PO.control,
		frame,
		properties: [[PROP.protection, 0x1040104], [383, 0x90000], [PROP.lineFlags, 0x80000]],
		fields: [
			...baseFields(256),
			...(kind ? [longField(SHAPE.controlKind, kind)] : []),
			structField(SHAPE.controlSettings, changed(type, [], { ...defaults, ...change })),
			longField(0xb7, 0),
		],
	});
}
