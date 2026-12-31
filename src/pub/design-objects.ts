/**
 * What Publisher remembers about a group from the Design Gallery: the wizard that
 * made it, the options that were chosen, and which part every shape is. Publisher
 * draws such a group again from its own templates; without these records it is a
 * group like any other.
 *
 * @module pub/design-objects
 */

import { objectType, PO } from './contents.js';
import { entryOf, nextHandle, ownedObjects, putObjects, removeObjects, setFields } from './edit-shapes.js';
import { childrenOf, fieldOf, FT, joinBytes, longField, numberOf, structField, textOf, trueField, u16, u32, viewOf, withField, wordField, type PubField } from './fields.js';
import { refusePub } from './refusal.js';
import { isGroup, type PubSession } from './session.js';
import { BAR_SET, SHAPE } from './shape-fields.js';

const WIZARD = { version: 1, options: 4, months: 5, kind: 0x0b } as const;
const VERSION = 0xb2;
const OPTIONS = { used: 0, values: 1 } as const;
const MONTHS = 6;
/** Calendars: those of web publications, and the others. */
export const CALENDARS: readonly number[] = [35, 77];
const WEB_CALENDAR = 35;
const MAX_ID = 0xffff;
const MAX_OPTIONS = 100;
/** The two lowest bits of the type of a field are the ninth and tenth bit of its number. */
const MAX_OPTION = 0x3ff;
const TENTH_BIT = 2;

export interface PubMonth {
	readonly year: number;
	/** 1 to 12. */
	readonly month: number;
}
/** A group that Publisher made from its Design Gallery. */
export interface PubDesignObject {
	/** `PbWizardGroup` of Publisher: 4 is a logo, 35 a calendar. */
	readonly wizardId: number;
	/** Chosen options in Publisher's numbers; 0 is the design. */
	readonly options: readonly { readonly id: number; readonly value: number }[];
	/** First and last month of a calendar. */
	readonly months?: { readonly first: PubMonth; readonly last: PubMonth };
}
export interface PubDesignObjectChange {
	readonly wizardId: number;
	readonly options?: PubDesignObject['options'];
	readonly months?: PubDesignObject['months'];
}
/** The part of a design that a shape is, `PbWizardTag` of Publisher. */
export interface PubDesignPart {
	readonly tag: number;
	readonly instance: number;
}

const isWhole = (value: unknown, low: number, high: number): value is number => Number.isInteger(value) && (value as number) >= low && (value as number) <= high;
const optionsOf = (fields: readonly PubField[] | undefined): PubDesignObject['options'] =>
	Object.freeze((fieldOf(fields, OPTIONS.values)?.fields ?? []).flatMap((field) => {
		const value = numberOf([field], field.id);
		return value === undefined ? [] : [Object.freeze({ id: field.id | ((field.type & TENTH_BIT) << 8), value })];
	}));

export function readDesignObject(session: PubSession, handle: number): PubDesignObject | undefined {
	const wizard = numberOf(session.fields(handle), SHAPE.wizard);
	if (wizard === undefined || !session.contents.objects.has(wizard)) return undefined;
	const fields = session.object(wizard).fields;
	const owned = (id: number): readonly PubField[] | undefined => session.contents.objects.get(numberOf(fields, id) ?? 0)?.fields;
	const data = fieldOf(owned(WIZARD.months), MONTHS)?.data;
	const month = (at: number): PubMonth => ({ year: viewOf(data!).getUint16(at, true), month: viewOf(data!).getUint16(at + 2, true) });
	return Object.freeze({
		wizardId: numberOf(fields, WIZARD.kind) ?? 0,
		options: optionsOf(owned(WIZARD.options)),
		...(data?.length === 8 ? { months: Object.freeze({ first: Object.freeze(month(0)), last: Object.freeze(month(4)) }) } : {}),
	});
}

/** Forget the wizard of a group, so that it is a plain one. */
export function dropDesign(session: PubSession, handle: number): void {
	const wizard = numberOf(session.fields(handle), SHAPE.wizard);
	setFields(session, handle, (fields) => [SHAPE.wizard, SHAPE.wizardMark, SHAPE.wizardMade].reduce<readonly PubField[]>((list, id) => withField(list, id, undefined), fields));
	if (wizard !== undefined && session.contents.objects.has(wizard)) removeObjects(session, ownedObjects(session, wizard));
}
export function setDesignObject(session: PubSession, handle: number, value: PubDesignObjectChange | null): void {
	const found = session.shape(handle);
	if (!isGroup(found.unit) || objectType(session.object(handle)) !== PO.group) refusePub('Only a group can be a design object');
	if (value === null) return dropDesign(session, handle);
	const { wizardId, options = [{ id: 0, value: 1 }], months } = value;
	if (!isWhole(wizardId, 1, MAX_ID)) refusePub(`A wizard number is 1 to ${MAX_ID}`);
	if (!Array.isArray(options) || options.length > MAX_OPTIONS || options.some((item) => !isWhole(item?.id, 0, MAX_OPTION) || !isWhole(item.value, 0, 0x7fffffff))) refusePub('Options of a design are pairs of numbers');
	if (new Set(options.map((item) => item.id)).size !== options.length) refusePub('An option of a design can be given once');
	if (months !== undefined && ![months?.first, months?.last].every((item) => isWhole(item?.year, 1900, 9999) && isWhole(item.month, 1, 12))) refusePub('Months of a calendar need a year and a month');
	if (wizardId === WEB_CALENDAR && !months) refusePub('A calendar needs its first and last month');
	dropDesign(session, handle);
	const wizard = nextHandle(session);
	const [list, span] = [wizard + 1, wizard + 2];
	const values = [...options].sort((a, b) => a.id - b.id).map((item) => longField(item.id, item.value, FT.long | (item.id >> 8)));
	putObjects(session, [
		{
			handle: wizard,
			entry: entryOf(PO.wizard, handle, 258, 20, true),
			fields: [longField(WIZARD.version, VERSION), longField(WIZARD.options, list, FT.own), ...(months ? [longField(WIZARD.months, span, FT.own)] : []), longField(WIZARD.kind, wizardId)],
		},
		{ handle: list, entry: entryOf(PO.wizardOptions, wizard, 258, 1), fields: [longField(OPTIONS.used, 1), structField(OPTIONS.values, values)] },
		...(months
			? [{
				handle: span,
				entry: entryOf(PO.wizardMonths, wizard, 258, 1),
				fields: [{ id: MONTHS, type: FT.blob, data: joinBytes([months.first, months.last].flatMap((item) => [u16(item.year), u16(item.month)])) }],
			}]
			: []),
	]);
	const marks = [longField(SHAPE.wizard, wizard, FT.own), wordField(SHAPE.wizardMark, 0xffff), trueField(SHAPE.wizardMade)];
	setFields(session, handle, (fields) => marks.reduce<readonly PubField[]>((all, field) => withField(all, field.id, field), fields));
}

/** The field holds an empty byte, the instance, and the tag in three bytes. */
export function readDesignPart(session: PubSession, handle: number): PubDesignPart | undefined {
	const data = fieldOf(session.fields(handle), SHAPE.part)?.data;
	if (data?.length !== 8) return undefined;
	const tag = viewOf(data).getUint32(4, true) >>> 8;
	return tag ? Object.freeze({ tag, instance: viewOf(data).getUint32(1, true) }) : undefined;
}
export function setDesignPart(session: PubSession, handle: number, part: { readonly tag: number; readonly instance?: number } | null): void {
	const { tag, instance = 0 } = part ?? { tag: 0 };
	if (part && (!isWhole(tag, 1, 0xffffff) || !isWhole(instance, 0, 0xffffff))) refusePub('A part of a design has a tag from 1 and an instance from 0');
	const data = new Uint8Array(8);
	viewOf(data).setUint32(4, tag << 8, true);
	data.set(u32(instance), 1);
	setFields(session, handle, (fields) => withField(fields, SHAPE.part, { id: SHAPE.part, type: FT.pair, data }));
}

/** Name of the web navigation bar that a group is one copy of. */
export function readNavigationBar(session: PubSession, handle: number): string | undefined {
	for (const object of session.contents.objects.values()) {
		if (objectType(object) !== PO.navigationSet) continue;
		for (const set of object.fields ?? [])
			if (childrenOf(set.fields, BAR_SET.bars).some((bar) => numberOf([bar], bar.id) === handle)) return textOf(set.fields, BAR_SET.name) ?? '';
	}
	return undefined;
}
