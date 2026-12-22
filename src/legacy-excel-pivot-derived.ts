/**
 * Fields of a pivot cache that the source does not have: groups of other fields and
 * calculated fields. Works out which ones a table keeps, gets and loses.
 *
 * @module legacy-excel-pivot-derived
 */
import type { CacheField, PivotCacheData } from './legacy-excel-pivot-cache.js';
import { compileCalculated, type CalculatedField } from './legacy-excel-pivot-formula.js';
import {
	fitRange,
	gather,
	rangeIndex,
	rangeItems,
	refreshGroup,
	type FieldGroup,
	type GroupRange,
	type RangeKind,
} from './legacy-excel-pivot-groups.js';
import { itemKey, type PivotItem } from './legacy-excel-pivot-items.js';
import type { XlsPivotTableInput } from './legacy-excel-pivots.js';
import { refuse } from './legacy-excel-stream-model.js';
import type { XlsCellValue, XlsPivotGroupInput } from './legacy-excel-workbook-types.js';

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
/** From the innermost to the outermost period. */
const PERIODS: readonly RangeKind[] = ['seconds', 'minutes', 'hours', 'days', 'months', 'quarters', 'years'];
const LAST_DATE = 2958466;

/** Makes the group of a base field once its items are known. */
type Group = (base: number, items: readonly PivotItem[]) => FieldGroup;

interface Derived {
	name: string;
	/** Name of the field that is grouped. */
	base?: string;
	group?: Group;
	/** Position in the old cache. */
	old?: number;
	calculated?: CalculatedField | string;
}

export interface DerivedPlan {
	/** Fields to add after those of the source. */
	added: readonly Derived[];
	/** Fields of the source that must keep a list of their items. */
	bases: number[];
	/** Old fields that no longer exist, with the old position of the field they grouped. */
	removed: Map<number, number | undefined>;
	isGroup(field: number): boolean;
	isCalculated(field: number): boolean;
	/** Add the fields to a cache built from the source. */
	apply(cache: PivotCacheData): void;
}

export const fieldNames = ({ added }: DerivedPlan, names: readonly string[]): string[] => [
	...names,
	...added.map(({ name }) => name),
];

function limit(value: number | undefined, dates: boolean): number | undefined {
	if (value === undefined) return undefined;
	const valid = typeof value === 'number' && Number.isFinite(value) && (!dates || (value >= 0 && value < LAST_DATE));
	return valid ? value : refuse('invalid-pivot-group');
}

function ranged(kind: RangeKind, step: number, input: { start?: number; end?: number }): Group {
	const dates = kind !== 'numbers';
	const [start, end] = [limit(input.start, dates), limit(input.end, dates)];
	const range: GroupRange = {
		kind,
		start: start ?? 0,
		end: end ?? 0,
		step,
		autoStart: start === undefined,
		autoEnd: end === undefined,
	};
	return (base, items) => {
		const fitted = fitRange(range, items);
		const captions = rangeItems(fitted, items);
		return { base, range: fitted, items: captions, map: items.map((item) => rangeIndex(fitted, captions.length, item)) };
	};
}

const keyOf = (value: XlsCellValue): string => itemKey(value);
const plainKey = (item: PivotItem): string =>
	itemKey(typeof item === 'object' && item && 'date' in item ? item.date : item);

function byHand(groups: Readonly<Record<string, readonly XlsCellValue[]>>): Group {
	if (typeof groups !== 'object' || groups === null) return refuse('invalid-pivot-group');
	const captions = new Map<string, string>();
	for (const [caption, members] of Object.entries(groups)) {
		if (!caption || caption.length > 255 || !Array.isArray(members) || !members.length) refuse('invalid-pivot-group');
		for (const member of members) {
			const key = keyOf(member);
			if (captions.has(key)) refuse('pivot-item-used-twice');
			captions.set(key, caption);
		}
	}
	if (!captions.size) refuse('invalid-pivot-group');
	return (base, items) => {
		const known = new Set(items.map(plainKey));
		if ([...captions.keys()].some((key) => !known.has(key))) refuse('pivot-item-not-found');
		return gather(base, items, (item) => captions.get(plainKey(item)) ?? item);
	};
}

export function planDerived(
	old: PivotCacheData,
	names: readonly string[],
	input: XlsPivotTableInput,
): DerivedPlan {
	const find = (list: readonly { name: string }[], name: string): number =>
		list.findIndex((field) => same(field.name, name));
	const removed = new Map<number, number | undefined>();
	let added: Derived[] = [];
	/** Fields whose numbers are grouped in place. */
	const inside = new Map<string, Group>();
	old.fields.forEach((field, index) => {
		const { group, calculated, name } = field;
		if (group) {
			const base = old.fields[group.base]!;
			const again: Group = (at, items) => ({ ...refreshGroup(group, base.items!, items), base: at });
			if (index < old.own) inside.set(name.toLowerCase(), again);
			else added.push({ name, base: base.name, group: again, old: index });
		} else if (calculated) added.push({ name, calculated, old: index });
	});
	const drop = (test: (field: Derived) => boolean): void => {
		for (const field of added)
			if (field.old !== undefined && test(field))
				removed.set(field.old, field.base === undefined ? undefined : find(old.fields, field.base));
		added = added.filter((field) => !test(field));
	};
	const taken = (name: string): boolean =>
		names.some((item) => same(item, name)) || added.some((field) => same(field.name, name));
	for (const [name, change] of Object.entries(input.fields ?? {})) {
		const group: XlsPivotGroupInput | null | undefined = change?.group;
		if (group === undefined) continue;
		const base = names.find((item) => same(item, name)) ?? refuse('pivot-field-not-found');
		if (group !== null && typeof group !== 'object') refuse('invalid-pivot-group');
		inside.delete(base.toLowerCase());
		drop((field) => field.base !== undefined && same(field.base, base));
		if (group === null) continue;
		if ('periods' in group) {
			const { periods, every = 1 } = group;
			const valid = Array.isArray(periods) && periods.length && periods.every((item) => PERIODS.includes(item));
			if (!valid || new Set(periods).size !== periods.length) refuse('invalid-pivot-group');
			const days = periods.length === 1 && periods[0] === 'days';
			if (!Number.isInteger(every) || every < 1 || every > 32767 || (every > 1 && !days)) refuse('invalid-pivot-group');
			for (const period of PERIODS.filter((item) => periods.includes(item))) {
				const title = `${period[0]!.toUpperCase()}${period.slice(1)} (${base})`;
				if (title.length > 255 || taken(title)) refuse('pivot-field-name-in-use');
				added.push({ name: title, base, group: ranged(period, every, group) });
			}
		} else if ('groups' in group) {
			let title = group.name;
			for (let i = 2; title === undefined; i++) if (!taken(`${base}${i}`)) title = `${base}${i}`;
			if (typeof title !== 'string' || !title || title.length > 255 || taken(title)) refuse('pivot-field-name-in-use');
			added.push({ name: title, base, group: byHand(group.groups) });
		} else {
			const { every } = group;
			if (typeof every !== 'number' || !(every > 0) || !Number.isFinite(every)) refuse('invalid-pivot-group');
			inside.set(base.toLowerCase(), ranged('numbers', every, group));
		}
	}
	for (const [name, formula] of Object.entries(input.calculatedFields ?? {})) {
		const known = added.find((field) => field.calculated !== undefined && same(field.name, name));
		if (formula === null) {
			if (!known) refuse('pivot-field-not-found');
			drop((field) => field === known);
		} else if (known) known.calculated = formula;
		else {
			if (!name || name.length > 255 || taken(name)) refuse('pivot-field-name-in-use');
			added.push({ name, calculated: formula });
		}
	}
	// A group of a column that is gone goes with it.
	drop((field) => field.base !== undefined && !names.some((name) => same(name, field.base!)));
	const all = [...names, ...added.map(({ name }) => name)];
	const position = (name: string): number => all.findIndex((item) => same(item, name));
	for (const field of added) {
		const { calculated } = field;
		if (typeof calculated === 'string') field.calculated = compileCalculated(calculated, all);
		else if (calculated)
			field.calculated = {
				rgce: calculated.rgce,
				fields: calculated.fields.map((index) => {
					const source = old.fields[index];
					const at = source && !removed.has(index) ? position(source.name) : -1;
					return at >= 0 ? at : refuse('pivot-field-not-in-source');
				}),
			};
	}
	const bases = [...added.flatMap(({ base }) => (base === undefined ? [] : [base])), ...inside.keys()]
		.map(position)
		.filter((index) => index >= 0 && index < names.length);
	return {
		added,
		bases,
		removed,
		isGroup: (field) => added[field - names.length]?.group !== undefined,
		isCalculated: (field) => added[field - names.length]?.calculated !== undefined,
		apply(cache) {
			names.forEach((name, index) => {
				const group = inside.get(name.toLowerCase());
				if (group) cache.fields[index]!.group = group(index, cache.fields[index]!.items!);
			});
			added.forEach(({ name, base, group, calculated }) => {
				const field: CacheField = { name };
				if (group && base !== undefined) {
					const at = position(base);
					const source = cache.fields[at]!;
					field.group = group(at, source.items!);
					// The file names the last of several groups.
					source.parent = cache.fields.length;
				}
				if (typeof calculated === 'object') field.calculated = calculated;
				cache.fields.push(field);
			});
		},
	};
}
