import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { XlsUncalculated, isError } from '../src/legacy-excel-calc-values.js';
import { formatValue } from '../src/legacy-excel-calc-format.js';
import { createXls, XLS_LOCALES, xlsLocale, type XlsCalculationOptions, type XlsCellValue } from '../src/index.js';

const recorded = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-locales.json', import.meta.url), 'utf8')) as {
	formats: string[];
	moments: number[];
	names: string[];
	texts: Record<string, string[]>;
	at: number;
	rules: Record<string, string>;
};
const text = (value: number, format: string): string => {
	try {
		return formatValue(value, format, false);
	} catch (error) {
		if (isError(error)) return error.code;
		if (error instanceof XlsUncalculated) return `uncalculated: ${error.reason}`;
		throw error;
	}
};

/** Results of formulas with some options, or the reason why there is none. */
function calculate(options: XlsCalculationOptions, ...formulas: string[]): XlsCellValue[] {
	const document = createXls();
	const sheet = document.sheets[0]!;
	formulas.forEach((formula, row) => sheet.setFormula(row, 0, formula));
	const { uncalculated } = document.recalculate({ now: new Date(2020, 5, 1), ...options });
	return formulas.map((_, row) => uncalculated.find((item) => item.row === row)?.reason ?? sheet.cell(row, 0).value);
}

describe('regional settings', () => {
	it('writes names with a language code as Excel does', () => {
		expect(XLS_LOCALES).toEqual(recorded.names);
		recorded.names.forEach((name, index) => {
			const { shortDate: _, ...locale } = xlsLocale(name);
			expect(locale.name).toBe(name);
			recorded.formats.forEach((format, i) =>
				expect(text(recorded.moments[(index + i * 5) % 12]!, `[$-${name}]${format}`), `${name} ${format}`).toBe(recorded.texts[name]![i]),
			);
		});
	});

	it('reads the codes themselves as Excel does', () => {
		// Only the settings of the computer say what the long date and the time look like.
		const open = Object.keys(recorded.rules).filter((rule) => /F[48]00/.test(rule));
		for (const [rule, shown] of Object.entries(recorded.rules)) expect(text(recorded.at, rule), rule).toBe(open.includes(rule) ? 'uncalculated: number-format' : shown);
		const formulas = open.map((rule) => `TEXT(${recorded.at},"${rule}")`);
		expect(calculate({ locale: 'en-US' }, ...formulas)).toEqual(open.map((rule) => recorded.rules[rule]));
		for (const code of ['[$-2000401]d', '[$-107041E]yyyy', '[$-1234]mmmm', '[$-xx]mmmm', '[$-411]ggge']) expect(text(43862, code)).toBe('uncalculated: number-format');
	});

	it('writes and reads numbers', () => {
		const german = calculate(
			{ locale: 'de-DE' },
			'1.5&"x"', '"1.234,5"*2', '"1,5"+0', 'TEXT(1234.567,"#.##0,00 €")', 'TEXT(0.285,"0,0 %")', 'TEXT(12200000,"0,00E+00")', 'TEXT(1234.5,"Standard")',
			'DOLLAR(-1234.5)', 'DOLLAR(1234.5)', 'FIXED(1234.5,1)', '"5 €"+1', 'VALUE("1.5.7,2")', 'SUM("2,5","1")', 'NUMBERVALUE("1.234,5")', 'NUMBERVALUE("1,234.5",".",",")', 'TEXT(2,"0.0")',
			'TEXTJOIN(";",TRUE,1.5,2)', 'IMREAL("1,5+2i")', 'IMABS("3+4i")',
		);
		expect(german).toEqual([
			'1,5x', 2469, 1.5, '1.234,57 €', '28,5 %', '1,22E+07', 'number-format',
			'-1.234,50 €', '1.234,50 €', '1.234,5', 6, { error: '#VALUE!' }, 3.5, 1234.5, 1234.5, '02',
			'1,5;2', 1.5, 5,
		]);
		expect(calculate({ locale: 'en-IN' }, 'TEXT(1234567.5,"#,##0.00")', 'DOLLAR(1234567)')).toEqual(['12,34,567.50', '\u20b9 12,34,567.00']);
		expect(calculate({ locale: 'fr-FR' }, 'FIXED(1234567,0)', 'TEXT(1234567,"# ##0")', 'TEXT(1234567,"#\u00a0##0")', '"1 234"+0', '"1\u00a0234,5"+0')).toEqual([
			'1\u202f234\u202f567', 'number-format', '1\u202f234\u202f567', 'number-text-depends-on-region', 1234.5,
		]);
	});

	it('gives the results of Excel under other separators', () => {
		const measured = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-separators.json', import.meta.url), 'utf8')) as { separators: Record<string, [string, XlsCellValue][]>; dates: [string, number | null][] };
		// The settings of the computer that the results come from.
		const windows = { dateOrder: 'ymd', dateSeparator: '-', shortDate: 'yyyy-MM-dd' } as const;
		const now = new Date(2026, 11, 27);
		let refused = 0;
		let all = 0;
		for (const [signs, pairs] of Object.entries(measured.separators)) {
			const document = createXls();
			const sheet = document.sheets[0]!;
			sheet.setCells([1.5, 1234.5, 0, -2.5, 15, 1.23, 100, 43831].map((value, row) => ({ row, col: 0, value })));
			sheet.setCells(['1.5', '1,5', '1.234'].map((text, row) => ({ row, col: 1, formula: `"${text}"` })));
			sheet.setCells(pairs.map(([formula], row) => ({ row, col: 3, formula })));
			const [decimalSeparator, thousandsSeparator] = [...signs] as [string, string];
			const { uncalculated } = document.recalculate({ now, locale: { ...windows, decimalSeparator, thousandsSeparator, listSeparator: decimalSeparator === ',' ? ';' : ',' } });
			const open = new Set(uncalculated.map(({ row }) => row));
			pairs.forEach(([formula, expected], row) => {
				all++;
				if (open.has(row)) return refused++;
				const { value } = sheet.cell(row, 3);
				if (typeof expected === 'number' && typeof value === 'number') expect(Math.abs(value - expected), `${signs} ${formula}`).toBeLessThanOrEqual(1e-12 * Math.abs(expected));
				// Written with a semicolon as the decimal sign, which no region has.
				else if (!(decimalSeparator === ';' && /ARRAYTOTEXT|\[</.test(formula))) expect(value, `${signs} ${formula}`).toEqual(expected);
			});
		}
		expect(all).toBeGreaterThan(1000);
		expect(refused).toBeLessThan(10);
		const dates = calculate({ now, locale: windows }, ...measured.dates.map(([text]) => `DATEVALUE("${text}")`));
		measured.dates.forEach(([text, expected], i) => expect(dates[i], text).toEqual(expected ?? { error: '#VALUE!' }));
	});

	it('writes and reads dates', () => {
		const formulas = ['TEXT(43862,"TT.MM.JJJJ")', 'TEXT(43862,"TTTT, T. MMMM JJ")', 'TEXT(43862.7,"h:mm AM/PM")', 'TEXT(43862,"dd")', '"1.2.2020"+0', '"1. Februar 2020"+0', '"1.2."+0', '"3 Mai"+0', '"1.2.2020 12:30"+0', '"1.234"+0', '"May 1, 2020"+0'];
		expect(calculate({ locale: 'de-DE' }, ...formulas)).toEqual(['01.02.2020', 'Samstag, 1. Februar 20', '4:48 PM', 'number-format', 43862, 43862, 43862, 43954, 43862 + 12.5 / 24, 1234, 'date-text-depends-on-region']);
		expect(calculate({ locale: 'en-GB' }, '"1/2/2020"+0', 'TEXT("1/2/2020","d mmm yyyy")')).toEqual([43862, '1 Feb 2020']);
		expect(calculate({ locale: 'en-GB', dateOrder: 'mdy' }, '"1/2/2020"+0')).toEqual([43832]);
		// Letters that Microsoft's descriptions of TEXT show.
		for (const [locale, format] of Object.entries({ 'fr-FR': 'jj/mm/aaaa', 'es-ES': 'dd/mm/aaaa', 'it-IT': 'gg/mm/aaaa', 'pt-BR': 'dd/mm/aaaa', 'nl-BE': 'dd/mm/jjjj' }))
			expect(calculate({ locale }, `TEXT(43862,"${format}")`)).toEqual(['01/02/2020']);
		expect(calculate({ locale: 'sv-SE' }, 'TEXT(43862,"ÅÅÅÅ-MM-DD")')).toEqual(['2020-02-01']);
		expect(calculate({ locale: 'fi-FI' }, 'TEXT(43862,"p.k.vvvv")')).toEqual(['1.2.2020']);
		expect(calculate({ locale: 'ru-RU' }, 'TEXT(43862,"ДД.ММ.ГГГГ")', 'TEXT(43862,"dd.mm.yyyy")')).toEqual(['01.02.2020', 'number-format']);
		for (const [locale, format] of Object.entries({ 'nb-NO': 'dd.mm.åååå tt:mm', 'cs-CZ': 'dd.mm.rrrr hh:mm', 'hu-HU': 'nn.hh.éééé óó:pp', 'el-GR': 'ηη.μμ.εεεε ωω:λλ' }))
			expect(calculate({ locale }, `TEXT(43862.5,"${format}")`), locale).toEqual(['01.02.2020 12:00']);
		// Not known for Turkish, so the caller can give them.
		const formatLetters = { year: 'y', month: 'a', day: 'g', hour: 's', minute: 'd', second: 'n' };
		expect(calculate({ locale: 'tr-TR' }, 'TEXT(43862,"gg.aa.yyyy")')).toEqual(['number-format']);
		expect(calculate({ locale: { name: 'tr-TR', formatLetters } }, 'TEXT(43862,"gg.aa.yyyy")')).toEqual(['01.02.2020']);
	});

	it('uses the code page', () => {
		expect(calculate({ locale: 'ru-RU' }, 'CHAR(223)', 'CODE("Я")', 'CODE("é")')).toEqual(['Я', 223, 'character-outside-code-page']);
		expect(calculate({ locale: 'ja-JP' }, 'CHAR(65)', 'CHAR(200)')).toEqual(['A', 'character-outside-code-page']);
		expect(calculate({}, 'CHAR(128)', 'CODE("é")')).toEqual(['€', 233]);
	});

	it('refuses settings that cannot be right', () => {
		expect(() => xlsLocale('xx-XX')).toThrow();
		expect(() => xlsLocale({ decimalSeparator: ',' })).toThrow();
		expect(() => xlsLocale({ months: ['one'] })).toThrow();
		expect(xlsLocale({ name: 'de-DE', currency: 'DM' })).toMatchObject({ currency: 'DM', decimalSeparator: ',' });
		const document = createXls();
		expect(() => document.recalculate({ locale: 'xx-XX' })).toThrow('locale-not-supported');
	});
});
