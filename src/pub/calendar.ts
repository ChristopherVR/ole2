/**
 * Showing another month in a calendar of the Design Gallery: a title with the
 * month and the year, and a table with the days under the names of the weekdays.
 *
 * @module pub/calendar
 */

import { CALENDARS, readDesignObject, setDesignObject, setDesignPart, type PubMonth } from './design-objects.js';
import type { PubShape } from './model.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';

export const PART = { title: 1062, days: 1063 } as const;
const DAYS = 7;
export interface PubCalendarOptions {
	/** Title above the days. Without it the month and year in the old title are replaced. */
	readonly title?: string;
	/** Language of the name of the month in the title, such as `de`; English if left out. */
	readonly locale?: string;
}
/** Parts of a calendar count their month in years of 13. */
export const instanceOf = ({ year, month }: PubMonth): number => (year - 1900) * 13 + month;
export function checkMonth(month: PubMonth | undefined): asserts month is PubMonth {
	if (!Number.isInteger(month?.year) || month!.year < 1900 || month!.year > 9999 || !Number.isInteger(month!.month) || month!.month < 1 || month!.month > 12) refusePub('A calendar needs a year from 1900 and a month from 1 to 12');
}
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
function named(date: Date, locale: string, options: Intl.DateTimeFormatOptions): string {
	try {
		return new Intl.DateTimeFormat(locale, { ...options, timeZone: 'UTC' }).format(date);
	} catch {
		return refusePub(`The language ${locale} is not known`);
	}
}
const monthName = ({ month }: PubMonth, locale: string): string => named(new Date(Date.UTC(2001, month - 1, 1)), locale, { month: 'long' });
/** Texts of a new calendar: its title, and the days by week under the names of the weekdays. */
export function calendarTexts(month: PubMonth, { title, locale = 'en' }: PubCalendarOptions, firstWeekday: number): { readonly title: string; readonly days: readonly (readonly string[])[] } {
	if (!Number.isInteger(firstWeekday) || firstWeekday < 0 || firstWeekday >= DAYS) refusePub('The first weekday is 0 for Sunday to 6 for Saturday');
	const start = (weekday(month) - firstWeekday + DAYS) % DAYS;
	const count = lengthOf(month);
	// The first of January 2001 was a Monday.
	const names = Array.from({ length: DAYS }, (_, column) => named(new Date(Date.UTC(2001, 0, 7 + firstWeekday + column)), locale, { weekday: 'short' }));
	const weeks = Array.from({ length: Math.ceil((start + count) / DAYS) }, (_, week) =>
		Array.from({ length: DAYS }, (_, column) => {
			const day = week * DAYS + column - start + 1;
			return day > 0 && day <= count ? String(day) : '';
		}),
	);
	return { title: title ?? `${monthName(month, locale)} ${month.year}`, days: [names, ...weeks] };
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
	if (!object || !CALENDARS.includes(object.wizardId) || !old) refusePub('The group is not a calendar');
	checkMonth(next);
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
