/**
 * Parts of a publication for the web: HTML fragments, and what happens to the
 * data of the form on a page. A fragment is a rectangle with the web component
 * properties of the drawing format (`webComponentWzHtml` and its switch).
 *
 * @module pub/web-parts
 */

import { getProp, getTextProp, setProps, setTextProp } from '../ppt/edit/shape-props.js';
import { bare, baseFields, extent, insertShape, setFields } from './edit-shapes.js';
import { PO } from './contents.js';
import type { ArtNode } from './escher.js';
import { childrenOf, FT, longField, numberOf, structField, textField, textOf, withField, type PubField } from './fields.js';
import type { Rect } from './geometry.js';
import { refusePub } from './refusal.js';
import { PAGE, type PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';
import { flagOf } from './shape-look.js';

const WEB = { html: 0x680, name: 0x681, address: 0x682, flags: 0x6bf } as const;
const IS_COMPONENT = 1;
const RECTANGLE = 1;
const MAX_HTML = 1_000_000;

/** Other web components have an address or a name beside their code. */
export const isHtmlFragment = (shape: ArtNode): boolean =>
	flagOf(shape, WEB.flags, IS_COMPONENT) && getProp(shape, WEB.address) === undefined && getProp(shape, WEB.name) === undefined;
export const readHtml = (shape: ArtNode): string | undefined => (isHtmlFragment(shape) ? (getTextProp(shape, WEB.html) ?? '') : undefined);
function checkHtml(html: unknown): string {
	if (typeof html !== 'string' || !html || html.length > MAX_HTML || /[^\P{Cc}\t\r\n]|\p{Cs}/u.test(html)) refusePub(`An HTML fragment has 1 to ${MAX_HTML} printable characters`);
	return html;
}
export function setHtml(shape: ArtNode, html: string): void {
	if (!isHtmlFragment(shape)) refusePub('The shape is not an HTML fragment');
	setTextProp(shape, WEB.html, checkHtml(html));
}
export function addHtmlFragment(session: PubSession, page: number, html: string, frame: Rect): number {
	checkHtml(html);
	const handle = insertShape(session, page, {
		type: RECTANGLE,
		object: PO.shape,
		frame,
		properties: bare,
		fields: [...baseFields(259), longField(SHAPE.orientation, 0), ...extent(frame), longField(0xb7, 0)],
	});
	const { shape } = session.shape(handle);
	setProps(shape, new Map([[WEB.flags, (IS_COMPONENT << 16) | IS_COMPONENT]]));
	setTextProp(shape, WEB.html, html);
	return handle;
}

const FORM = { delivery: 0x0c, email: 0x0e, subject: 0x0f, reply: 0x10, fileName: 0x13, fileFormat: 0x14, address: 0x18, get: 0x19, hidden: 0x1a } as const;
const DELIVERIES = ['file', 'email', 'program'] as const;
const FORMATS = ['html', 'richText', 'csv', 'tab'] as const;
const MAX_TEXT = 1024;
const MAX_HIDDEN = 1000;

/** What happens to the data of the form on a page. All submit buttons of the page share it. */
export interface PubFormSettings {
	/** Save the data in a file on the server, send it by e-mail, or pass it to a program. */
	readonly delivery: (typeof DELIVERIES)[number];
	readonly email: string;
	readonly subject: string;
	readonly fileName: string;
	readonly fileFormat: (typeof FORMATS)[number];
	/** Web address of the program. */
	readonly address: string;
	readonly method: 'post' | 'get';
	/** Text the sender of the form is shown. */
	readonly reply: string;
	/** Values that are sent with the form without being shown. */
	readonly hiddenFields: readonly { readonly name: string; readonly value: string }[];
}
export type PubFormSettingsChange = Partial<PubFormSettings>;
const TEXTS = ['email', 'subject', 'reply', 'fileName', 'address'] as const;

export function readFormSettings(session: PubSession, page: number): PubFormSettings | undefined {
	const handle = numberOf(session.fields(page), PAGE.form);
	const fields = handle === undefined || !session.contents.objects.has(handle) ? undefined : session.object(handle).fields;
	if (!fields) return undefined;
	const text = (id: number): string => textOf(fields, id) ?? '';
	return Object.freeze({
		delivery: DELIVERIES[numberOf(fields, FORM.delivery) ?? 0] ?? 'program',
		email: text(FORM.email),
		subject: text(FORM.subject),
		fileName: text(FORM.fileName),
		fileFormat: FORMATS[numberOf(fields, FORM.fileFormat) ?? 0] ?? 'html',
		address: text(FORM.address),
		method: numberOf(fields, FORM.get) ? 'get' : 'post',
		reply: text(FORM.reply),
		hiddenFields: Object.freeze(childrenOf(fields, FORM.hidden).map((item) => Object.freeze({ name: textOf(item.fields, 0) ?? '', value: textOf(item.fields, 1) ?? '' }))),
	});
}
function checkText(value: unknown, what: string): string {
	if (typeof value !== 'string' || value.length > MAX_TEXT || /[^\P{Cc}\t\r\n]/u.test(value)) refusePub(`${what} must be text of at most ${MAX_TEXT} characters`);
	return value;
}
export function setFormSettings(session: PubSession, page: number, change: PubFormSettingsChange): void {
	session.publicationPage(page);
	const handle = numberOf(session.fields(page), PAGE.form) ?? refusePub('The page has no form settings');
	if (typeof change !== 'object' || change === null) refusePub('Form settings must be an object');
	const { delivery, fileFormat, method, hiddenFields } = change;
	const choice = (id: number, value: string | undefined, all: readonly string[]): readonly [number, PubField | undefined][] => {
		if (value === undefined) return [];
		const index = all.indexOf(value);
		if (index < 0) refusePub(`Unknown form setting ${String(value)}`);
		return [[id, index ? longField(id, index) : undefined]];
	};
	const hidden = (): readonly [number, PubField | undefined][] => {
		if (hiddenFields === undefined) return [];
		if (!Array.isArray(hiddenFields) || hiddenFields.length > MAX_HIDDEN) refusePub(`A form has at most ${MAX_HIDDEN} hidden fields`);
		const items = hiddenFields.map((item) => structField(0, [textField(0, `${checkText(item?.name, 'The name of a hidden field')}\0`), textField(1, `${checkText(item?.value, 'The value of a hidden field')}\0`)]));
		return [[FORM.hidden, items.length ? { id: FORM.hidden, type: FT.array, fields: items } : undefined]];
	};
	const values = [
		...choice(FORM.delivery, delivery, DELIVERIES),
		...choice(FORM.fileFormat, fileFormat, FORMATS),
		...choice(FORM.get, method, ['post', 'get']),
		...TEXTS.flatMap((key) => (change[key] === undefined ? [] : [[FORM[key], textField(FORM[key], `${checkText(change[key], `The ${key} of a form`)}\0`)] as const])),
		...hidden(),
	];
	setFields(session, handle, (fields) => values.reduce<readonly PubField[]>((list, [id, field]) => withField(list, id, field), fields));
}
