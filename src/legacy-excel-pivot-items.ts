/**
 * Values that the cache of a pivot table holds.
 *
 * @module legacy-excel-pivot-items
 */
import { compareText, generalText } from './legacy-excel-calc-values.js';
import type { XlsErrorCode } from './legacy-excel-workbook-types.js';

/** A distinct value of the source. `date` is a serial number of the 1900 system. */
export type PivotItem = null | number | string | boolean | { error: XlsErrorCode } | { date: number };

export const isDate = (item: PivotItem): item is { date: number } =>
	typeof item === 'object' && item !== null && 'date' in item;

/** Items are the same value when their keys are; text ignores case. */
export function itemKey(item: PivotItem): string {
	if (item === null) return 'z';
	if (typeof item === 'number') return `n${item}`;
	if (typeof item === 'string') return `s${item.toLowerCase()}`;
	if (typeof item === 'boolean') return `b${item}`;
	return isDate(item) ? `d${item.date}` : `e${item.error}`;
}

/** Days from 1899-12-31, with Excel's 29 February 1900, to a calendar date and back. */
export function dateParts(serial: number): number[] {
	const seconds = Math.round((serial - Math.floor(serial)) * 86400);
	const day = Math.floor(serial) + (seconds === 86400 ? 1 : 0);
	const time = seconds % 86400;
	const clock = [Math.floor(time / 3600), Math.floor(time / 60) % 60, time % 60];
	if (day <= 0) return [1900, 1, 0, ...clock];
	if (day === 60) return [1900, 2, 29, ...clock];
	const date = new Date(Date.UTC(1899, 11, day < 60 ? 31 : 30) + day * 86400000);
	return [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate(), ...clock];
}

export function dateSerial([year, month, day, hour, minute, second]: number[]): number {
	const time = (hour! * 3600 + minute! * 60 + second!) / 86400;
	if (day === 0) return time;
	if (year === 1900 && month === 2 && day === 29) return 60 + time;
	const days = Math.round((Date.UTC(year!, month! - 1, day) - Date.UTC(1899, 11, 30)) / 86400000);
	return (days < 61 ? days - 1 : days) + time;
}

/** Name of an item in formulas; dates have none that is the same on every computer. */
export function itemName(item: PivotItem): string {
	if (item === null) return '(blank)';
	if (typeof item === 'number') return generalText(item);
	if (typeof item === 'object') return 'date' in item ? '' : item.error;
	return typeof item === 'boolean' ? (item ? 'TRUE' : 'FALSE') : item;
}

/** Lists that sort by position, not by text. */
const LISTS = [
	'sun mon tue wed thu fri sat',
	'sunday monday tuesday wednesday thursday friday saturday',
	'jan feb mar apr may jun jul aug sep oct nov dec',
	'january february march april may june july august september october november december',
].map((list) => list.split(' '));

/** Ascending order of items: numbers and dates, text, logical values, errors, blank. */
export function compareItems(a: PivotItem, b: PivotItem): number {
	const rank = (item: PivotItem): number =>
		item === null ? 4 : typeof item === 'number' || isDate(item) ? 0 : typeof item === 'string' ? 1 : typeof item === 'boolean' ? 2 : 3;
	const [x, y] = [rank(a), rank(b)];
	if (x !== y) return x - y;
	if (typeof a === 'string' && typeof b === 'string') {
		for (const list of LISTS) {
			const [i, k] = [list.indexOf(a.toLowerCase()), list.indexOf(b.toLowerCase())];
			if (i >= 0 && k >= 0) return i - k;
		}
		return compareText(a, b);
	}
	if (x === 0) return amount(a) - amount(b);
	if (x === 2) return Number(a) - Number(b);
	return itemKey(a) < itemKey(b) ? -1 : itemKey(a) > itemKey(b) ? 1 : 0;
}
/** Number that an item stands for. */
export const amount = (item: PivotItem): number => (typeof item === 'number' ? item : isDate(item) ? item.date : 0);
