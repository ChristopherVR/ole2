/**
 * Financial functions of the formula calculator.
 *
 * @module legacy-excel-calc-finance
 */
import { annuity, type Annuity } from './legacy-excel-calc-annuity.js';
import { days360, dateOf as plainDateOf, LATER, plain, serialOf as plainSerialOf, yearFraction, yearLength } from './legacy-excel-calc-date-functions.js';
import { dateToSerial, daysInMonth, serialToDate } from './legacy-excel-calc-dates.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import { log } from './legacy-excel-calc-rounded.js';
import { irrRoot, rateRoot, xirrRoot, yieldRoot, type Root } from './legacy-excel-calc-iteration.js';
import {
	E,
	finite,
	isError,
	Matrix,
	Reference,
	roundTo,
	XlsUncalculated,
	raise,
	type Operand,
	type Scalar,
} from './legacy-excel-calc-values.js';

export const FINANCE: FunctionTable = new Map();
const def = definer(FINANCE);

const needs = (test: boolean): void => {
	if (!test) throw E.NUM;
};
// Excel moves the dates of securities in a workbook with 1904 dates, but not those of `ACCRINT` and the functions of one period.
function dateOf(c: CalcContext, serial: number): ReturnType<typeof plainDateOf> {
	if (!c.rules.date1904) return plainDateOf(c, serial);
	const date = serialToDate(serial + LATER, false);
	if (!date) throw E.NUM;
	return date;
}
function serialOf(c: CalcContext, year: number, month: number, day: number): number {
	if (!c.rules.date1904) return plainSerialOf(c, year, month, day);
	const serial = dateToSerial(year, month, day, false);
	if (serial === undefined) throw E.NUM;
	return serial - LATER;
}
function addMonths(c: CalcContext, serial: number, months: number): number {
	const { year, month, day } = dateOf(c, serial);
	const at = year * 12 + month - 1 + months;
	const [y, m] = [Math.floor(at / 12), (at % 12) + 1];
	return serialOf(c, y, m, Math.min(day, daysInMonth(y, m)));
}
const div = (a: number, b: number): number => {
	if (b === 0) throw E.DIV;
	return finite(a / b);
};
const stuck = (): never => {
	throw new XlsUncalculated('no-convergence');
};

// Payments at a constant rate.
/** `(1 + rate)^n`. */
const growth = (rate: number, n: number): number => {
	if (rate === -1 && n === 0) throw E.NUM;
	if (rate === -1 && n < 0) throw E.DIV;
	return finite(raise(1 + rate, n));
};
/** What a payment of 1 at the end of each period, or at the start, has grown to. */
const grown = (rate: number, f: number, start: boolean): number => (start ? 1 + rate : 1) * ((f - 1) / rate);
/** The parts of a payment, for a rate other than 0. */
function parts(rate: number, n: number, pv: number, fv: number, start: boolean): Annuity {
	needs(rate > -1);
	const found = annuity(rate, n, pv, fv, start);
	needs(found.bounded);
	return found;
}
function pmt(rate: number, n: number, pv: number, fv: number, start: boolean): number {
	needs(n !== 0);
	return rate === 0 ? -(pv + fv) / n : finite(parts(rate, n, pv, fv, start).payment);
}
function futureValue(rate: number, n: number, payment: number, pv: number, start: boolean): number {
	if (rate === 0) return finite(-(pv + payment * n));
	const f = growth(rate, n);
	return finite(-(pv * f + payment * grown(rate, f, start)));
}
function presentValue(rate: number, n: number, payment: number, fv: number, start: boolean): number {
	if (rate === 0) return finite(-(fv + payment * n));
	const f = growth(rate, n);
	return div(-(fv + payment * grown(rate, f, start)), f);
}
function interest(rate: number, period: number, n: number, pv: number, fv: number, start: boolean): number {
	needs(period >= 1 && period < n + 1 && n > 0);
	if (rate === 0 || (start && period === 1)) return 0;
	return finite(parts(rate, n, pv, fv, start).interest(period));
}
def('PMT', 'nnnn?n?', (_, rate, n, pv, fv = 0, type = 0) => pmt(rate, n, pv, fv, type !== 0));
def('FV', 'nnnn?n?', (_, rate, n, payment, pv = 0, type = 0) => futureValue(rate, n, payment, pv, type !== 0));
def('PV', 'nnnn?n?', (_, rate, n, payment, fv = 0, type = 0) => presentValue(rate, n, payment, fv, type !== 0));
def('NPER', 'nnnn?n?', (_, rate, payment, pv, fv = 0, type = 0) => {
	needs(rate > -1);
	if (rate === 0) {
		needs(payment !== 0);
		return finite(-(pv + fv) / payment);
	}
	const due = payment * (type ? 1 + rate : 1);
	const part = (due - fv * rate) / (due + pv * rate);
	needs(part > 0);
	return finite(log(part) / log(1 + rate));
});
def('IPMT', 'nnnnn?n?', (_, rate, period, n, pv, fv = 0, type = 0) => interest(rate, period, n, pv, fv, type !== 0));
def('PPMT', 'nnnnn?n?', (_, rate, period, n, pv, fv = 0, type = 0) => {
	needs(period >= 1 && period < n + 1 && n > 0);
	return finite(rate === 0 ? pmt(rate, n, pv, fv, type !== 0) : parts(rate, n, pv, fv, type !== 0).principal(period));
});
def('ISPMT', 'nnnn', (_, rate, period, n, pv) => {
	if (n === 0) throw E.DIV;
	return finite(pv * rate * (period / n - 1));
});
const cumulative = (name: string, principal: boolean): void =>
	def(name, 'aaaaaa', (_, rate, periods, pv, from, to, type) => {
		const [n, first, last] = [Math.trunc(periods), Math.ceil(from), Math.trunc(to)];
		needs(rate > 0 && n > 0 && pv > 0 && first >= 1 && last >= first && last <= n && (type === 0 || type === 1));
		if (last - first > 1e6) throw new XlsUncalculated('calculation-too-large');
		const payments = parts(rate, n, pv, 0, type === 1);
		let total = 0;
		for (let period = first; period <= last; period++) total += principal ? payments.principal(period) : payments.interest(period);
		return finite(total);
	});
cumulative('CUMIPMT', false);
cumulative('CUMPRINC', true);

/** Newton's method with the slope measured numerically and a bracketing fallback. */
function root(f: (x: number) => number, guess: number, low: number): number | undefined {
	let x = guess;
	for (let i = 0; i < 100; i++) {
		const y = f(x);
		if (!Number.isFinite(y)) break;
		const h = Math.max(1e-7, Math.abs(x) * 1e-7);
		const slope = (f(x + h) - f(x - h)) / (2 * h);
		if (!Number.isFinite(slope) || slope === 0) break;
		const next = x - y / slope;
		if (!(next > low)) break;
		if (Math.abs(next - x) <= 1e-15 + 1e-14 * Math.abs(next)) return next;
		x = next;
	}
	return undefined;
}
/** Zero closest to a guess, found by widening steps and halving. */
function search(f: (x: number) => number, guess: number, low: number): number | undefined {
	const zero = root(f, guess, low);
	if (zero !== undefined) return zero;
	let [a, b] = [guess, guess];
	let step = 0.01;
	const crossing = (from: number, to: number): number | undefined => {
		let [l, h] = [from, to];
		let [yl, yh] = [f(l), f(h)];
		if (!Number.isFinite(yl) || !Number.isFinite(yh) || yl * yh > 0) return undefined;
		for (let i = 0; i < 200 && h - l > 1e-16 * Math.max(1, Math.abs(l)); i++) {
			const middle = (l + h) / 2;
			const y = f(middle);
			if (y === 0) return middle;
			if (y * yl < 0) [h, yh] = [middle, y];
			else [l, yl] = [middle, y];
		}
		return (l + h) / 2;
	};
	for (let i = 0; i < 60; i++) {
		const [below, above] = [Math.max(low + (a - low) / 2, a - step), b + step];
		const found = crossing(below, a) ?? crossing(b, above);
		if (found !== undefined) return found;
		[a, b] = [below, above];
		step *= 1.6;
	}
	return undefined;
}
/** What the iteration of Excel found; `other` answers where its rule is not known. */
function settled(found: Root, other: () => number | undefined): number {
	if (found === 'none') throw E.NUM;
	const zero = found ?? other();
	return zero === undefined ? stuck() : finite(zero);
}
def('RATE', 'nnnn?n?n?', (_, n, payment, pv, fv = 0, type = 0, guess = 0.1) => {
	needs(n > 0 && guess > -1);
	return settled(rateRoot(n, payment, pv, fv, type !== 0, guess), () => undefined);
});

// Cash flows.
def('NPV', 'nr*', (c, rate, ...flows: Operand[]) => {
	const values = c.numbers(flows);
	if (!values.length) throw E.VALUE;
	if (rate === -1) throw E.DIV;
	let total = 0;
	for (let i = values.length - 1; i >= 0; i--) total = (total + values[i]!) / (1 + rate);
	return finite(total);
});
const mixed = (values: readonly number[]): boolean => values.some((v) => v > 0) && values.some((v) => v < 0);
def('IRR', 'rn?', (c, flows: Operand, guess = 0.1) => {
	const values = c.numbers([flows]);
	needs(mixed(values) && guess > -1);
	return settled(irrRoot(values, guess), () => undefined);
});
def('MIRR', 'rnn', (c, flows: Operand, finance, reinvest) => {
	const values = c.numbers([flows]);
	if (!mixed(values)) throw E.DIV;
	needs(finance >= -1 && reinvest > -1);
	const n = values.length;
	let [up, down] = [0, 0];
	values.forEach((value, i) => {
		if (value > 0) up += value * (1 + reinvest) ** (n - 1 - i);
		else down += value / (1 + finance) ** i;
	});
	return finite((up / -down) ** (1 / (n - 1)) - 1);
});
/** Flows and their distance in years from the first date. */
function dated(c: CalcContext, flows: Operand, dates: Operand): { values: number[]; years: number[] } {
	const list = (operand: Operand): number[] =>
		c.matrix(operand).data.map((value) => {
			if (isError(value)) throw value;
			if (typeof value === 'boolean' || typeof value === 'string') throw E.VALUE;
			return value ?? 0;
		});
	const values = list(flows);
	const days = list(dates).map(Math.floor);
	needs(values.length === days.length);
	for (const day of days) {
		dateOf(c, day);
		needs(day >= days[0]!);
	}
	return { values, years: days.map((day) => (day - days[0]!) / 365) };
}
const present = (values: readonly number[], years: readonly number[], rate: number): number =>
	values.reduce((total, value, i) => total + value / (1 + rate) ** years[i]!, 0);
def('XNPV', 'arr', (c, rate, flows: Operand, dates: Operand) => {
	const { values, years } = dated(c, flows, dates);
	needs(rate > 0);
	return finite(present(values, years, rate));
});
def('XIRR', 'rra?', (c, flows: Operand, dates: Operand, guess = 0.1) => {
	const { values, years } = dated(c, flows, dates);
	needs(mixed(values) && guess > -1);
	return settled(xirrRoot(values, years, guess), () => search((rate) => present(values, years, rate), guess, -1));
});
def('FVSCHEDULE', 'ar', (c, principal, rates: Operand) => {
	let total = principal;
	const add = (value: unknown): void => {
		if (isError(value)) throw value;
		if (value === null) return;
		if (typeof value !== 'number') throw E.VALUE;
		total *= 1 + value;
	};
	if (rates instanceof Matrix || rates instanceof Reference) c.each(rates, add);
	else add(rates);
	return finite(total);
});
def('EFFECT', 'aa', (_, nominal, periods) => {
	const n = Math.trunc(periods);
	needs(nominal > 0 && n >= 1);
	return finite((1 + nominal / n) ** n - 1);
});
def('NOMINAL', 'aa', (_, effective, periods) => {
	const n = Math.trunc(periods);
	needs(effective > 0 && n >= 1);
	return finite(((1 + effective) ** (1 / n) - 1) * n);
});
def('RRI', 'nnn', (_, n, pv, fv) => {
	needs(n > 0 && pv !== 0 && fv / pv >= 0);
	return finite((fv / pv) ** (1 / n) - 1);
});
def('PDURATION', 'nnn', (_, rate, pv, fv) => {
	needs(rate > 0 && pv > 0 && fv > 0);
	return finite(Math.log(fv / pv) / Math.log1p(rate));
});
const dollar = (names: string, back: boolean): void =>
	def(names, 'aa', (_, value, fractionArg) => {
		const fraction = Math.trunc(fractionArg);
		needs(fraction >= 0);
		if (fraction === 0) throw E.DIV;
		const scale = 10 ** Math.ceil(Math.log10(fraction));
		const whole = Math.trunc(value);
		const rest = value - whole;
		return finite(whole + (back ? (rest * fraction) / scale : (rest * scale) / fraction));
	});
dollar('DOLLARDE', false);
dollar('DOLLARFR', true);

// Depreciation.
def('SLN', 'nnn', (_, cost, salvage, life) => div(cost - salvage, life));
def('SYD', 'nnnn', (_, cost, salvage, life, period) => {
	needs(life > 0 && period > 0 && period <= life);
	return finite(((cost - salvage) * (life - period + 1) * 2) / (life * (life + 1)));
});
def('DB', 'nnnnn?', (_, cost, salvage, lifeArg, periodArg, monthArg = 12) => {
	const [life, period, month] = [Math.trunc(lifeArg), Math.trunc(periodArg), Math.trunc(monthArg)];
	needs(cost >= 0 && salvage >= 0 && life > 0 && period > 0 && month >= 1 && month <= 12 && period <= life + (month < 12 ? 1 : 0));
	if (cost === 0) return 0;
	if (period > 1e5) throw new XlsUncalculated('calculation-too-large');
	const rate = roundTo(1 - (salvage / cost) ** (1 / life), 3);
	const first = (cost * rate * month) / 12;
	if (period === 1) return finite(first);
	let left = cost - first;
	for (let i = 2; i < Math.min(period, life + 1); i++) left -= left * rate;
	if (period === life + 1) return finite((left * rate * (12 - month)) / 12);
	return finite(left * rate);
});
/** Declining balance over one period. */
function declining(cost: number, salvage: number, life: number, period: number, factor: number): number {
	const rate = Math.min(1, factor / life);
	const before = rate >= 1 ? (period === 1 ? cost : 0) : cost * raise(1 - rate, period - 1);
	return Math.max(0, Math.min(before * rate, before - salvage));
}
def('DDB', 'nnnnn?', (_, cost, salvage, life, period, factor = 2) => {
	needs(cost >= 0 && salvage >= 0 && life > 0 && period > 0 && period <= life && factor > 0);
	return finite(declining(cost, salvage, life, Math.max(period, 1), factor));
});
/**
 * Depreciation between two moments, switching to the straight line when that is more. A start in the middle
 * of a period moves all periods: its part comes first, and whole ones follow.
 */
function variable(cost: number, salvage: number, life: number, start: number, end: number, factor: number): number {
	const [whole, share, count] = [Math.floor(start), start - Math.floor(start), Math.ceil(end - start)];
	if (end > 1e6) throw new XlsUncalculated('calculation-too-large');
	const before = (share ? 1 : 0) + whole;
	let book = cost;
	let line: number | undefined;
	let time = 0;
	let total = 0;
	for (let i = 0; i < before + count; i++) {
		const size = i < before ? (i === 0 && share ? share : 1) : i === before + count - 1 ? end - start - (count - 1) : 1;
		if (i === before) time = start;
		let part = line;
		if (part === undefined) {
			const [rest, full] = [book - salvage, (book * factor) / life];
			if (full > rest) part = Math.max(0, rest);
			else {
				const straight = rest / (life - time);
				if (straight > full) line = straight;
				part = Math.max(straight, full);
			}
		}
		if (i >= before) total += part * size;
		book -= part * size;
		time += size;
	}
	// Nothing is left, of the value or of its life, and Excel divides the one by the other.
	if (start === life && line === undefined && (book * factor) / life <= book - salvage) throw E.DIV;
	return total;
}
def('VDB', 'nnnnnn?x?', (c, cost, salvage, life, start, end, factor = 2, plain = false) => {
	needs(cost >= 0 && salvage >= 0 && life > 0 && start >= 0 && end >= start && end <= life && factor > 0);
	const [from, to] = [Math.floor(start), Math.ceil(end)];
	if (c.number(plain) !== 0) {
		if (salvage > cost) return 0;
		let total = 0;
		if (to - from > 1e6) throw new XlsUncalculated('calculation-too-large');
		for (let i = from + 1; i <= to; i++) {
			let part = declining(cost, salvage, life, i, factor);
			if (i === from + 1) part *= Math.min(end, from + 1) - start;
			else if (i === to) part *= end + 1 - to;
			total += part;
		}
		return finite(total);
	}
	// Excel then writes the difference up at once in the first period, and nothing later.
	if (salvage > cost) return finite(start < 1 ? (cost - salvage) * Math.min(1, end - start) : 0);
	return finite(variable(cost, salvage, life, start, end, factor));
});
/** Share of the first year of a purchase, a whole one when nothing passed. With the actual days, the year of the purchase gives the length and a leap day is the day before. */
function firstShare(c: CalcContext, bought: number, first: number, basis: number): number {
	const kind = Math.trunc(basis);
	if (kind !== 1 && kind !== 3) return yearFraction(c, bought, first, basis) || 1;
	const [from, to] = [bought, first].map((serial) => {
		const { month, day } = dateOf(c, Math.floor(serial));
		return Math.floor(serial) - (month === 2 && day === 29 ? 1 : 0);
	}) as [number, number];
	return (to - from) / (kind === 1 && daysInMonth(dateOf(c, from).year, 2) === 29 ? 366 : 365) || 1;
}
def('AMORLINC', 'aaaaaaa?', (c, cost, bought, first, salvage, periodArg, rate, basis = 0) => {
	const period = Math.trunc(periodArg);
	needs(cost > 0 && salvage >= 0 && salvage < cost && period >= 0 && rate > 0 && bought <= first);
	needs(Math.trunc(basis) !== 2);
	const whole = cost * rate;
	const start = Math.min(cost - salvage, firstShare(c, bought, first, basis) * rate * cost);
	if (period === 0) return finite(start);
	// Taken off year by year, whose rounding shows where nothing should be left.
	let left = cost - salvage - start;
	let part = 0;
	for (let i = 1; i <= period; i++) {
		if (i > 1e6) throw new XlsUncalculated('calculation-too-large');
		part = Math.min(left, whole);
		if (part === 0) return 0;
		left -= part;
	}
	return finite(part);
});
def('AMORDEGRC', 'aaaaaaa?', (c, cost, bought, first, salvage, periodArg, rate, basis = 0) => {
	const period = Math.trunc(periodArg);
	needs(cost > 0 && salvage >= 0 && salvage < cost && period >= 0 && rate > 0 && bought <= first);
	needs(Math.trunc(basis) !== 2);
	const life = 1 / rate;
	needs(life > 2);
	const speed = rate * (life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5);
	// A whole first year is one of the periods. With only two more, Excel shares nothing and stops after three.
	const whole = Math.floor(bought) === Math.floor(first);
	const periods = !whole ? Math.ceil(life) : life <= 3 ? 4 : Math.ceil(life) - 1;
	let part = Math.min(cost - salvage, roundTo(firstShare(c, bought, first, basis) * speed * cost, 0));
	let left = cost;
	for (let i = 1; i <= period; i++) {
		left -= part;
		if (i >= periods || left < salvage) return 0;
		// The last two periods share what is left.
		part = whole && life <= 3 ? speed * left : i === periods - 2 ? left / 2 : i === periods - 1 ? left : speed * left;
	}
	return roundTo(part, 0);
});

// Securities. Day counts: 0 US 30/360, 1 actual, 2 actual/360, 3 actual/365, 4 European 30/360.
const basisOf = (basis: number): number => {
	const kind = Math.trunc(basis);
	needs(kind >= 0 && kind <= 4);
	return kind;
};
const frequencyOf = (value: number): number => {
	const frequency = Math.trunc(value);
	needs(frequency === 1 || frequency === 2 || frequency === 4);
	return frequency;
};
function daysBetween(c: CalcContext, a: number, b: number, basis: number): number {
	if (basis === 0 || basis === 4) return days360(dateOf(c, a), dateOf(c, b), basis === 4, true);
	return b - a;
}
interface Coupons {
	settle: number;
	maturity: number;
	previous: number;
	next: number;
	/** Coupons still to come. */
	count: number;
	/** Days since the previous coupon, in the period, and to the next. */
	passed: number;
	period: number;
	left: number;
}
function coupons(c: CalcContext, settleArg: number, maturityArg: number, frequency: number, basis: number, ends = true): Coupons {
	const [settle, maturity] = [Math.floor(settleArg), Math.floor(maturityArg)];
	const end = dateOf(c, maturity);
	const start = dateOf(c, settle);
	needs(settle < maturity);
	const step = 12 / frequency;
	const last = ends && end.day === daysInMonth(end.year, end.month);
	const at = (index: number): number => {
		const month = end.year * 12 + end.month - 1 - index * step;
		const [y, m] = [Math.floor(month / 12), (month % 12) + 1];
		return serialOf(c, y, m, last ? daysInMonth(y, m) : Math.min(end.day, daysInMonth(y, m)));
	};
	let count = Math.max(0, Math.floor(((end.year - start.year) * 12 + end.month - start.month) / step) - 1);
	while (at(count) > settle) count++;
	const [previous, next] = [at(count), at(count - 1)];
	const period = basis === 1 ? next - previous : basis === 3 ? 365 / frequency : 360 / frequency;
	const passed = daysBetween(c, previous, settle, basis);
	const left = basis === 0 || basis === 4 ? period - passed : next - settle;
	return { settle, maturity, previous, next, count, passed, period, left };
}
const coupon = (name: string, pick: (found: Coupons) => number): void =>
	def(name, 'aaaa?', (c, settle, maturity, frequency, basis = 0) =>
		finite(pick(coupons(c, settle, maturity, frequencyOf(frequency), basisOf(basis)))),
	);
coupon('COUPPCD', (found) => found.previous);
coupon('COUPNCD', (found) => found.next);
coupon('COUPNUM', (found) => found.count);
coupon('COUPDAYBS', (found) => found.passed);
def('COUPDAYS', 'aaaa?', (c, settle, maturity, frequency, basis = 0) => {
	const found = coupons(c, settle, maturity, frequencyOf(frequency), basisOf(basis));
	if (Math.trunc(basis) !== 1) return found.period;
	// Excel goes back from the maturity date by date, so that a short month shortens all before it.
	const { settle: day, maturity: end } = found;
	const step = 12 / Math.trunc(frequency);
	let next = end;
	for (let previous = addMonths(c, end, -step); previous > day; previous = addMonths(c, next, -step)) next = previous;
	let previous = monthsBefore(c, next, step);
	if (previous > day) [next, previous] = [previous, monthsBefore(c, previous, step)];
	return next - previous;
});
const isMonthEnd = ({ year, month, day }: ReturnType<typeof dateOf>): boolean => day === daysInMonth(year, month);
/** The same day of an earlier month; the last day of a month leads to the last day. */
function monthsBefore(c: CalcContext, date: number, months: number): number {
	const parts = dateOf(c, date);
	const at = parts.year * 12 + parts.month - 1 - months;
	const [year, month] = [Math.floor(at / 12), (at % 12) + 1];
	return serialOf(c, year, month, isMonthEnd(parts) ? daysInMonth(year, month) : Math.min(parts.day, daysInMonth(year, month)));
}
def('COUPDAYSNC', 'aaaa?', (c, settle, maturity, frequency, basis = 0) => {
	const found = coupons(c, settle, maturity, frequencyOf(frequency), basisOf(basis));
	const kind = Math.trunc(basis);
	if (kind === 4) return daysBetween(c, found.settle, found.next, 4);
	if (kind !== 0) return found.left;
	// Counted from the date one period before the next coupon. Around the end of February Excel leaves out some of the usual corrections.
	const step = 12 / Math.trunc(frequency);
	const from = monthsBefore(c, found.next, step);
	const [start, day] = [dateOf(c, from), dateOf(c, found.settle)];
	const [next, end] = [dateOf(c, found.next), dateOf(c, found.maturity)];
	const inFebruary = (date: ReturnType<typeof dateOf>): boolean => date.month === 2 && isMonthEnd(date);
	if (!inFebruary(start) && !inFebruary(next)) return found.period - daysBetween(c, from, found.settle, 0);
	const first = isMonthEnd(next) ? 30 : Math.min(30, next.day);
	const whole = (inFebruary(day) && inFebruary(start) && (!inFebruary(next) || isMonthEnd(end) || day.day === 28)) || (step < 12 && inFebruary(next) && day.day === 31 && (end.day >= 30 || inFebruary(end)));
	return found.period - ((day.year - start.year) * 360 + (day.month - start.month) * 30 + (whole ? 30 : day.day) - first);
});

function price(found: Coupons, rate: number, yld: number, redemption: number, frequency: number): number {
	const { count, passed, period } = found;
	const part = (100 * rate) / frequency;
	const ahead = (period - passed) / period;
	if (count === 1) return (redemption + part) / (1 + (ahead * yld) / frequency) - (part * passed) / period;
	const discount = 1 + yld / frequency;
	let total = redemption / discount ** (count - 1 + ahead);
	for (let k = 0; k < count; k++) total += part / discount ** (k + ahead);
	return total - (part * passed) / period;
}
/** Whole years from settlement and the days left, in years of the basis. */
function yearsAhead(c: CalcContext, settle: number, maturity: number, basis: number): number {
	const end = dateOf(c, maturity);
	let years = end.year - dateOf(c, settle).year;
	if (addMonths(c, settle, years * 12) > maturity) years--;
	const leap = daysInMonth(end.year, 2) === 29;
	const length = basis === 1 ? (leap ? 366 : 365) : basis === 3 ? 365 : 360;
	return years + daysBetween(c, addMonths(c, settle, years * 12), maturity, basis) / length;
}
/** Change of the price with the yield, for more than one coupon. */
function priceSlope(found: Coupons, rate: number, yld: number, redemption: number, frequency: number): number {
	const { count, passed, period } = found;
	const part = (100 * rate) / frequency;
	const ahead = (period - passed) / period;
	const discount = 1 + yld / frequency;
	let total = (redemption * (count - 1 + ahead)) / discount ** (count + ahead);
	for (let k = 0; k < count; k++) total += (part * (k + ahead)) / discount ** (k + ahead + 1);
	return -total / frequency;
}
def('PRICE', 'aaaaaaa?', (c, settle, maturity, rate, yld, redemption, freq, basis = 0) => {
	const frequency = frequencyOf(freq);
	needs(rate >= 0 && yld >= 0 && redemption > 0);
	return finite(price(coupons(c, settle, maturity, frequency, basisOf(basis)), rate, yld, redemption, frequency));
});
def('YIELD', 'aaaaaaa?', (c, settle, maturity, rate, cost, redemption, freq, basis = 0) => {
	const frequency = frequencyOf(freq);
	needs(rate >= 0 && cost > 0 && redemption > 0);
	let found = coupons(c, settle, maturity, frequency, basisOf(basis));
	if (found.count === 1) {
		// Within the last period every actual count works like actual/actual.
		const kind = Math.trunc(basis);
		if (kind === 2 || kind === 3) found = coupons(c, settle, maturity, frequency, 1);
		const left = kind === 0 ? daysBetween(c, found.settle, found.next, 0) : found.period - found.passed;
		const part = (100 * rate) / frequency;
		const paid = cost + (part * found.passed) / found.period;
		return finite((((redemption + part - paid) / paid) * frequency * found.period) / left);
	}
	const f = (yld: number): number => price(found, rate, yld, redemption, frequency) - cost;
	const years = yearsAhead(c, found.settle, found.maturity, basisOf(basis));
	return settled(
		yieldRoot((yld) => [f(yld), priceSlope(found, rate, yld, redemption, frequency)], rate, cost, years),
		() => search(f, Math.max(rate, 0.01), -frequency),
	);
});
function duration(c: CalcContext, args: readonly number[]): { years: number; yld: number; frequency: number } {
	const [settle, maturity, rate, yld, freq, basis = 0] = args as [number, number, number, number, number, number?];
	const frequency = frequencyOf(freq);
	needs(rate >= 0 && yld >= 0);
	const { count, passed, period } = coupons(c, settle, maturity, frequency, basisOf(basis));
	const ahead = (period - passed) / period;
	const part = (100 * rate) / frequency;
	const discount = 1 + yld / frequency;
	let [weighted, total] = [0, 0];
	for (let k = 0; k < count; k++) {
		const value = (part + (k === count - 1 ? 100 : 0)) / discount ** (k + ahead);
		weighted += (k + ahead) * value;
		total += value;
	}
	return { years: finite(weighted / total / frequency), yld, frequency };
}
def('DURATION', 'aaaaaa?', (c, ...args) => duration(c, args).years);
def('MDURATION', 'aaaaaa?', (c, ...args) => {
	const { years, yld, frequency } = duration(c, args);
	return finite(years / (1 + yld / frequency));
});

/** Years from issue to maturity, to settlement, and between those, on the count of the first two. */
function matured(c: CalcContext, issue: number, settle: number, maturity: number, basisArg: number) {
	const basis = basisOf(basisArg);
	needs(Math.floor(settle) < Math.floor(maturity) && Math.floor(issue) < Math.floor(settle));
	if (basis !== 1) {
		const all = yearFraction(c, issue, maturity, basis);
		const held = yearFraction(c, issue, settle, basis);
		return { all, held, left: all - held };
	}
	const [from, middle, to] = [Math.floor(issue), Math.floor(settle), Math.floor(maturity)];
	const year = yearLength(c, from, middle);
	return { all: (to - from) / year, held: (middle - from) / year, left: (to - middle) / year };
}
/** Two dates in order and the fraction of a year between them. */
function span(c: CalcContext, from: number, to: number, basis: number): number {
	needs(Math.floor(from) < Math.floor(to));
	return yearFraction(c, from, to, basisOf(basis));
}
def('DISC', 'aaaaa?', (c, settle, maturity, cost, redemption, basis = 0) => {
	needs(cost > 0 && redemption > 0);
	return finite((redemption - cost) / redemption / span(c, settle, maturity, basis));
});
def('INTRATE', 'aaaaa?', (c, settle, maturity, invested, redemption, basis = 0) => {
	needs(invested > 0 && redemption > 0);
	return finite((redemption - invested) / invested / span(c, settle, maturity, basis));
});
def('RECEIVED', 'aaaaa?', (c, settle, maturity, invested, discount, basis = 0) => {
	needs(invested > 0 && discount > 0);
	const rest = 1 - discount * span(c, settle, maturity, basis);
	needs(rest > 0);
	return finite(invested / rest);
});
def('PRICEDISC', 'aaaaa?', (c, settle, maturity, discount, redemption, basis = 0) => {
	needs(discount > 0 && redemption > 0);
	return finite(redemption - discount * redemption * span(c, settle, maturity, basis));
});
def('YIELDDISC', 'aaaaa?', (c, settle, maturity, cost, redemption, basis = 0) => {
	needs(cost > 0 && redemption > 0);
	return finite((redemption / cost - 1) / span(c, settle, maturity, basis));
});
def('PRICEMAT', 'aaaaaa?', (c, settle, maturity, issue, rate, yld, basis = 0) => {
	needs(rate >= 0 && yld >= 0);
	const { all, held, left } = matured(c, issue, settle, maturity, basis);
	return finite((100 + all * rate * 100) / (1 + left * yld) - held * rate * 100);
});
def('YIELDMAT', 'aaaaaa?', (c, settle, maturity, issue, rate, cost, basis = 0) => {
	needs(rate >= 0 && cost > 0);
	const { all, held, left } = matured(c, issue, settle, maturity, basis);
	return finite(((1 + all * rate) / (cost / 100 + held * rate) - 1) / left);
});
def('ACCRINTM', 'aaaaa?', (c, issue, settle, rate, par = 1000, basis = 0) => {
	needs(rate > 0 && par > 0);
	return finite(par * rate * span(c, issue, settle, basis));
});

// Bonds with a first or last period of another length. Such a period is counted in regular ones.
/**
 * Coupon dates before and after an anchor. Each comes from the one beside it, so a day that a short month
 * cut off stays lost, unless the anchor ends its month and `ends` is set: then all of them do.
 */
function regular(c: CalcContext, anchor: number, step: number, ends: boolean): (index: number) => number {
	const base = dateOf(c, anchor);
	const last = ends && base.day === daysInMonth(base.year, base.month);
	const [after, before] = [[anchor], [anchor]];
	return (index) => {
		const list = index < 0 ? before : after;
		while (list.length <= Math.abs(index)) {
			const { year, month, day } = dateOf(c, list.at(-1)!);
			const next = year * 12 + month - 1 + (index < 0 ? -step : step);
			const [y, m] = [Math.floor(next / 12), (next % 12) + 1];
			list.push(serialOf(c, y, m, last ? daysInMonth(y, m) : Math.min(day, daysInMonth(y, m))));
		}
		return list[Math.abs(index)]!;
	};
}
/** Days of a whole period, from its first and last day. */
function periodLength(c: CalcContext, start: number, end: number, basis: number, frequency: number): number {
	if (basis === 1) return end - start;
	if (basis === 2) return 360 / frequency;
	if (basis === 3) return 365 / frequency;
	const [from, to] = [dateOf(c, start), dateOf(c, end)];
	if (basis === 4) return days360(from, to, true);
	// The last day of February stands for the 30th.
	const day = ({ year, month, day: own }: typeof from): number => (month === 2 && own === daysInMonth(year, 2) ? 30 : Math.min(own, 30));
	return (to.year - from.year) * 360 + (to.month - from.month) * 30 + day(to) - day(from);
}
/** Regular periods between two dates; `length` gives the days of the one that starts at an index. */
function periods(
	c: CalcContext,
	at: (index: number) => number,
	from: number,
	to: number,
	basis: number,
	length: (index: number) => number,
	inDays = false,
): number {
	let index = 0;
	while (at(index) > from) index--;
	while (at(index + 1) <= from) index++;
	let total = 0;
	for (; at(index) < to; index++) {
		const [start, end] = [at(index), at(index + 1)];
		if (!inDays && start >= from && end <= to) total++;
		else total += daysBetween(c, Math.max(start, from), Math.min(end, to), basis) / length(index);
	}
	return total;
}
def('ACCRINT', 'aaaaxaa?x?', (context, issueIn, firstIn, settleIn, rate, parArg: Scalar, freq, basisArg = 0, method: Scalar = true) => {
	// Its dates are the right ones, with 1904 dates too.
	const moved = context.rules.date1904 ? 1462 : 0;
	const c = moved ? plain(context) : context;
	const [issueArg, firstArg, settleArg] = [issueIn + moved, firstIn + moved, settleIn + moved];
	const par = parArg === null ? 1000 : c.number(parArg);
	const [frequency, basis] = [frequencyOf(freq), basisOf(basisArg)];
	const [issue, first, settle] = [Math.floor(issueArg), Math.floor(firstArg), Math.floor(settleArg)];
	needs(rate > 0 && par > 0 && issue < settle);
	const step = 12 / frequency;
	const forward = regular(c, first, step, true);
	// A coupon period is measured like the one that ends at `first`.
	const before = forward(-1);
	const normal = basis === 1 ? first - before : basis === 3 ? 365 / frequency : 360 / frequency;
	const all = c.number(method) !== 0;
	// Excel goes from the first coupon on to the last one before the settlement, and from there back to the issue.
	let steps = 0;
	if (all) while (forward(steps + 1) < settle) steps++;
	const { year, month, day } = dateOf(c, first);
	const top = forward(steps);
	const at = steps && day < daysInMonth(year, month) ? regular(c, top, step, false) : (index: number) => forward(steps + index);
	let index = 0;
	while (at(index) > issue) index--;
	while (at(index) < issue) index++;
	const start = at(index);
	if (index === 0 && steps === 0 && (settle <= first || !all))
		return finite((((par * rate) / frequency) * daysBetween(c, issue, settle, basis)) / normal);
	const length = (from: number, to: number): number => (basis === 1 || basis > 2 ? periodLength(c, from, to, basis, frequency) : daysBetween(c, from, to, 0));
	const head = start === issue ? 0 : daysBetween(c, issue, start, basis) / length(at(index - 1), start);
	const late = all && first < settle;
	const whole = !all ? 0 : late ? -index : -1 - index;
	const base = late ? top : before;
	const tail = base <= settle ? daysBetween(c, base, settle, basis) : -daysBetween(c, settle, base, basis);
	return finite(((par * rate) / frequency) * (head + whole + tail / normal));
});
/** Counts the periods of a bond after its last regular coupon. */
function oddLast(c: CalcContext, last: number, frequency: number, basisArg: number): (from: number, to: number) => number {
	const at = regular(c, last, 12 / frequency, false);
	const basis = basisArg === 2 || basisArg === 3 ? 1 : basisArg;
	return (from, to) => periods(c, at, from, to, basis, (index) => periodLength(c, at(index), at(index + 1), basis, frequency));
}
def('ODDLPRICE', 'aaaaaaaa?', (c, settleArg, maturityArg, lastArg, rate, yld, redemption, freq, basisArg = 0) => {
	const [frequency, basis] = [frequencyOf(freq), basisOf(basisArg)];
	const [settle, maturity, last] = [Math.floor(settleArg), Math.floor(maturityArg), Math.floor(lastArg)];
	needs(rate >= 0 && yld >= 0 && redemption > 0 && last < settle && settle < maturity);
	const part = oddLast(c, last, frequency, basis);
	const coupon = (100 * rate) / frequency;
	const paid = redemption + part(last, maturity) * coupon;
	return finite(paid / (1 + (part(settle, maturity) * yld) / frequency) - part(last, settle) * coupon);
});
def('ODDLYIELD', 'aaaaaaaa?', (c, settleArg, maturityArg, lastArg, rate, cost, redemption, freq, basisArg = 0) => {
	const [frequency, basis] = [frequencyOf(freq), basisOf(basisArg)];
	const [settle, maturity, last] = [Math.floor(settleArg), Math.floor(maturityArg), Math.floor(lastArg)];
	needs(rate >= 0 && cost > 0 && redemption > 0 && last < settle && settle < maturity);
	const part = oddLast(c, last, frequency, basis);
	const coupon = (100 * rate) / frequency;
	const paid = cost + part(last, settle) * coupon;
	return finite((((redemption + part(last, maturity) * coupon - paid) / paid) * frequency) / part(settle, maturity));
});
interface OddFirst {
	/** Coupons after the first one. */
	count: number;
	/** Regular periods from issue and settlement to the first coupon, and between them. */
	first: number;
	ahead: number;
	held: number;
}
function oddFirst(c: CalcContext, dates: readonly number[], frequency: number, basis: number): OddFirst {
	const [settle, maturity, issue, first] = dates.map(Math.floor) as [number, number, number, number];
	needs(issue < settle && settle < first && first < maturity);
	const step = 12 / frequency;
	const coupons = regular(c, maturity, step, true);
	let count = 0;
	while (coupons(-count) > first) count++;
	// A day that February cut off counts from the maturity too.
	needs(coupons(-count) === first || addMonths(c, maturity, -count * step) === first);
	const at = regular(c, first, step, false);
	// Only the length of a period in days follows the ends of months.
	const ends = regular(c, first, step, true);
	const length = (index: number): number => (basis === 1 ? ends(index + 1) - ends(index) : (basis === 3 ? 365 : 360) / frequency);
	const part = (to: number, inDays: boolean): number => periods(c, at, issue, to, basis, length, inDays);
	let index = -1;
	while (at(index) > settle) index--;
	let start = index;
	while (at(start) > issue) start--;
	const long = start < -1;
	const rest =
		basis === 0 || (basis === 4 && long)
			? length(index) - daysBetween(c, at(index), settle, basis)
			: daysBetween(c, settle, at(index + 1), basis);
	let ahead = rest / length(index) - index - 1;
	if (long) {
		// Counted forward from before the issue, a date after a short month falls ahead of the first coupon and adds a period.
		const forward = regular(c, at(start), step, false);
		let steps = 0;
		while (forward(steps) < first) steps++;
		ahead += steps + start;
	}
	// Whole periods before the settlement count with their own days when years have 360 or 365.
	return { count, first: part(first, false), ahead, held: part(settle, basis === 2 || basis === 3) };
}
function oddFirstPrice({ count, first, ahead, held }: OddFirst, rate: number, yld: number, redemption: number, frequency: number): number {
	const discount = 1 + yld / frequency;
	const coupon = (100 * rate) / frequency;
	let total = redemption / discount ** (count + ahead) + (coupon * first) / discount ** ahead;
	for (let k = 1; k <= count; k++) total += coupon / discount ** (k + ahead);
	return total - coupon * held;
}
def('ODDFPRICE', 'aaaaaaaaa?', (c, settle, maturity, issue, first, rate, yld, redemption, freq, basisArg = 0) => {
	const [frequency, basis] = [frequencyOf(freq), basisOf(basisArg)];
	needs(rate >= 0 && yld >= 0 && redemption > 0);
	return finite(oddFirstPrice(oddFirst(c, [settle, maturity, issue, first], frequency, basis), rate, yld, redemption, frequency));
});
def('ODDFYIELD', 'aaaaaaaaa?', (c, settle, maturity, issue, first, rate, cost, redemption, freq, basisArg = 0) => {
	const [frequency, basis] = [frequencyOf(freq), basisOf(basisArg)];
	needs(rate >= 0 && cost > 0 && redemption > 0);
	const found = oddFirst(c, [settle, maturity, issue, first], frequency, basis);
	const zero = search((yld) => oddFirstPrice(found, rate, yld, redemption, frequency) - cost, Math.max(rate, 0.01), -frequency);
	return zero === undefined ? stuck() : finite(zero);
});

/** Days of a bill, at most a year. */
function bill(c: CalcContext, settle: number, maturity: number): number {
	const [from, to] = [Math.floor(settle), Math.floor(maturity)];
	dateOf(c, from);
	dateOf(c, to);
	needs(from < to && to <= addMonths(c, from, 12));
	return to - from;
}
def('TBILLPRICE', 'aaa', (c, settle, maturity, discount) => {
	const days = bill(c, settle, maturity);
	needs(discount > 0);
	const value = 100 * (1 - (discount * days) / 360);
	needs(value >= 0);
	return finite(value);
});
def('TBILLYIELD', 'aaa', (c, settle, maturity, cost) => {
	const days = bill(c, settle, maturity);
	needs(cost > 0);
	return finite(((100 - cost) / cost) * (360 / days));
});
def('TBILLEQ', 'aaa', (c, settle, maturity, discount) => {
	const days = bill(c, settle, maturity);
	needs(discount > 0);
	if (days <= 182) return finite((365 * discount) / (360 - discount * days));
	const cost = (100 - (discount * 100 * days) / 360) / 100;
	needs(cost > 0);
	const year = days === 366 ? 366 : 365;
	const part = days / year;
	return finite((-2 * part + 2 * Math.sqrt(part ** 2 - (2 * part - 1) * (1 - 1 / cost))) / (2 * part - 1));
});
