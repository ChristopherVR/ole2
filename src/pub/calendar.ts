/**
 * Showing another month in a calendar of the Design Gallery: a title with the
 * month and the year, and a table with the days under the names of the weekdays.
 *
 * @module pub/calendar
 */

import { CALENDAR, readDesignObject, setDesignObject, setDesignPart, type PubMonth } from './design-objects.js';
import type { PubShape } from './model.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';

const PART = { title: 1062, days: 1063 } as const;
const DAYS = 7;
export interface PubCalendarOptions {
	/** Title above the days. Without it the month and year in the old title are replaced. */
	readonly title?: string;
	/** Language of the name of the month in the title, such as `de`; English if left out. */
	readonly locale?: string;
}
/** Parts of a calendar count their month in years of 13. */
const instanceOf = ({ year, month }: PubMonth): number => (year - 1900) * 13 + month;
const weekday = ({ year, month }: PubMonth): number => {
	const day = new Date(0);
	day.setUTCFullYear(year, month - 1, 1);
	return day.getUTCDay();
};
const lengthOf = ({ year, month }: PubMonth): number => {
	const day = new Date(0);
	day.setUTCFullYear(year, month, 0);
	return day.getUTCDate();
};
function monthName({ month }: PubMonth, locale: string): string {
	try {
		return new Intl.DateTimeFormat(locale, { month: 'long', timeZone: 'UTC' }).format(new Date(Date.UTC(2001, month - 1, 1)));
	} catch {
		return refusePub(`The language ${locale} is not known`);
	}
}
function titleFor(text: string, old: PubMonth, next: PubMonth, locale: string): string {
	const [name, year] = [monthName(old, locale), String(old.year)];
	const at = text.toLowerCase().indexOf(name.toLowerCase());
	if (at < 0 || !text.includes(year)) refusePub('The title does not show the month and year; give the new title');
	const found = text.slice(at, at + name.length);
	const wanted = monthName(next, locale);
	const shown = found === found.toUpperCase() ? wanted.toUpperCase() : found === found.toLowerCase() ? wanted.toLowerCase() : wanted;
	return `${text.slice(0, at)}${shown}${text.slice(at + name.length)}`.replace(year, String(next.year));
}

export function setCalendarMonth(session: PubSession, shape: PubShape, next: PubMonth, { title, locale = 'en' }: PubCalendarOptions = {}): void {
	const object = readDesignObject(session, shape.id);
	const old = object?.months?.first;
	if (object?.wizardId !== CALENDAR || !old) refusePub('The group is not a calendar');
	if (!Number.isInteger(next?.year) || next.year < 1900 || next.year > 9999 || !Number.isInteger(next.month) || next.month < 1 || next.month > 12) refusePub('A calendar needs a year from 1900 and a month from 1 to 12');
	if (object.months!.last.year !== old.year || object.months!.last.month !== old.month) refusePub('A calendar of several months cannot show another one');
	const partOf = (tag: number): PubShape | undefined => shape.children.find((child) => child.designPart?.tag === tag);
	const table = partOf(PART.days)?.table;
	const heading = partOf(PART.title)?.text;
	if (!table || table.columnCount !== DAYS || table.rowCount < 5) refusePub('The calendar has no table of days');
	const first = Array.from({ length: DAYS }, (_, column) => table.cell(1, column).text.text.trim()).indexOf('1');
	if (first < 0) refusePub('The first day of the calendar is not in its first week');
	// The weekday of the first column stays.
	const start = (((weekday(next) - weekday(old) + first) % DAYS) + DAYS) % DAYS;
	const weeks = Math.ceil((start + lengthOf(next)) / DAYS);
	const height = table.rowHeights.slice(1).reduce((sum, row) => sum + row, 0);
	if (heading) heading.text = title ?? titleFor(heading.text, old, next, locale);
	for (; table.rowCount - 1 < weeks; ) table.insertRow(table.rowCount - 1);
	for (; table.rowCount - 1 > weeks; ) table.deleteRow(table.rowCount - 1);
	for (let row = 1; row <= weeks; row++) {
		for (let column = 0; column < DAYS; column++) {
			const day = (row - 1) * DAYS + column - start + 1;
			const { text } = table.cell(row, column);
			const shown = day > 0 && day <= lengthOf(next) ? String(day) : '';
			if (text.text !== shown) text.text = shown;
		}
		table.setRowHeight(row, height / weeks);
	}
	for (const child of shape.children) {
		const part = child.designPart;
		if (part?.instance === instanceOf(old)) setDesignPart(session, child.id, { tag: part.tag, instance: instanceOf(next) });
	}
	setDesignObject(session, shape.id, { ...object, months: { first: next, last: next } });
}
