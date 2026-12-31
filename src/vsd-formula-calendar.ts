/** Fields of date pictures in the calendars and languages of East Asia, such as `ggg_j`. Visio writes them the same
 * way in every language of the system. */
import type { VsdDateParts } from './vsd-formula-date.js';

/** First day of each era of Japan, from the latest to the first. */
const ERAS = [
	[20190501, 'R', '令和'],
	[19890108, 'H', '平成'],
	[19261225, 'S', '昭和'],
	[19120730, 'T', '大正'],
	[0, 'M', '明治'],
] as const;
/** Year before the first one of an era. */
const BEFORE: Readonly<Record<string, number>> = { R: 2018, H: 1988, S: 1925, T: 1911, M: 1867 };
const DIGITS = '零一二三四五六七八九';
const DAYS = {
	j: ['日', '月', '火', '水', '木', '金', '土'],
	c: ['日', '一', '二', '三', '四', '五', '六'],
	k: ['일', '월', '화', '수', '목', '금', '토'],
} as const;
const HALVES: Readonly<Record<string, readonly [string, string]>> = {
	j: ['午前', '午後'],
	c: ['上午', '下午'],
	s: ['上午', '下午'],
	k: ['오전', '오후'],
	e: ['AM', 'PM'],
};
/** Years that Visio writes with Chinese digits. */
const isWritten = (year: number): boolean => year >= 1988 && year <= 2015;
/** Years before the first one count down from the end of 16 bits. */
const word = (value: number): number => value & 0xffff;

/** A number up to 199 in Chinese: `二十一`, `一百零三`. */
function chinese(value: number): string {
	const digit = (at: number): string => DIGITS[at]!;
	if (value >= 100) {
		const rest = value - 100;
		return `一百${rest ? `${rest < 10 ? '零' : ''}${chinese(rest)}` : ''}`;
	}
	const [tens, ones] = [Math.floor(value / 10), value % 10];
	return (tens ? `${tens > 1 ? digit(tens) : ''}十` : '') + (ones ? digit(ones) : '');
}

/** The text of a field with one of the endings `_j`, `_c`, `_k`, `_s` or `_e`; `rest` begins with the ending.
 * `plain` gives it without an ending. Undefined where the ending does not belong to the field, which Visio
 * then writes as it is. */
export function asianDateField(
	field: string,
	rest: string,
	parts: VsdDateParts,
	plain: () => string | undefined,
): { readonly text: string } | undefined {
	const language = /^_([cejks])/.exec(rest)?.[1];
	if (!language) return undefined;
	const letter = field[0]!;
	const text = (value: string): { readonly text: string } => ({ text: value });
	const weekday = parts.weekday % 7;
	if (letter === 't') {
		const half = HALVES[language]![parts.hour < 12 ? 0 : 1]!;
		return text(language === 'e' ? half.slice(0, field.length) : half);
	}
	if (language === 'e' && (letter === 'w' || field === 'MMMM')) return text(plain()!);
	if (letter === 'w') {
		if (language === 'j') return text(DAYS.j[weekday]! + (field.length > 1 ? '曜日' : ''));
		// The longer form is the day of the month.
		if (field.length > 1) return text(`${parts.day}`);
		return text(language === 'k' ? `${DAYS.k[weekday]!}요일` : `星期${DAYS.c[weekday]!}`);
	}
	if (field === 'MMMM' && language === 'c') return text(`${chinese(parts.month)}月`);
	if (letter === 'D' && language === 'c') return text(chinese(parts.day));
	if (!/[gGeEnN]/.test(letter) || language === 's') return undefined;
	const isEra = letter === 'g';
	if (language === 'e') return text('');
	if (language === 'k') return text(isEra ? '단기 ' : `${parts.year + 2333}`);
	if (language === 'c') {
		if (isEra) return text(['', '民國', '中華民國'][field.length - 1]!);
		const own = word(parts.year - 1911);
		if (letter === 'n' || letter === 'N') return text(`${own}`);
		if (letter === 'E') return text(isWritten(parts.year) ? chinese(own) : `${own + 1911}`);
		return text(isWritten(parts.year) ? [...`${parts.year}`].map((item) => DIGITS[Number(item)]!).join('') : `${own}`);
	}
	const date = parts.year * 10_000 + parts.month * 100 + parts.day;
	const [, short, name] = ERAS.find(([first]) => date >= first)!;
	if (isEra) return text([short, name[0]!, name][field.length - 1]!);
	const year = parts.year - BEFORE[short]!;
	// The first year of an era has a name of its own before the sign for a year.
	if (year === 1 && /^_j ?'?年/.test(rest)) return text('元');
	return text(`${year}`.padStart(field.length, '0'));
}
