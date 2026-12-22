/**
 * Functions of the formula calculator that depend on the computer or on other
 * sources, and those for one language. What only the outside world knows is
 * asked from the caller's `resolver`; nothing here reads files or networks.
 *
 * @module legacy-excel-calc-outside
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import { E, finite, isError, Matrix, parseNumber, Reference, round15, roundTo, XlsUncalculated, type Scalar } from './legacy-excel-calc-values.js';
import { filterXml } from './legacy-excel-calc-xml.js';

export const OUTSIDE: FunctionTable = new Map();
const def = definer(OUTSIDE);

/** Only Excel for Chinese, Japanese and Korean systems changes the width of characters. */
def('ASC DBCS', 't', (_, text: string) => text);

/** `#N/A` unless the cell has a phonetic guide, which only East Asian versions of Excel create. */
def('PHONETIC', 'R', () => {
	throw E.NA;
});

const INFORMATION: Record<string, Scalar> = { release: '16.0', system: 'pcdos', memavail: E.NA, memused: E.NA, totmem: E.NA };
def('INFO', 't', (c, text: string) => {
	const kind = text.toLowerCase();
	if (kind === 'recalc') return c.calculator.workbook.manual ? 'Manual' : 'Automatic';
	if (Object.hasOwn(INFORMATION, kind)) {
		const value = INFORMATION[kind]!;
		if (isError(value)) throw value;
		return value;
	}
	if (/^(directory|numfile|origin|osversion)$/.test(kind)) return c.outside('INFO', [text], 'computer-information');
	throw E.VALUE;
});

/** How Excel chooses the smoothing parameters and the season is not documented. */
for (const name of ['', '.CONFINT', '.SEASONALITY', '.STAT'].map((end) => `FORECAST.ETS${end}`))
	def(name, 'mm*', (c, ...args: Matrix[]) => {
		const own = args.map((arg) => (arg.rows * arg.cols === 1 ? arg.at(0, 0) : arg));
		return c.outside(name, own, 'undocumented-algorithm');
	});

const DIGITS = ['', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const PLACES = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
/** A whole number in Thai words. Every six digits are followed by the word for a million. */
function thai(digits: string): string {
	const text = digits.replace(/^0+/, '');
	if (!text) return '';
	const low = text.slice(-6);
	const high = text.slice(0, -6);
	let out = high ? `${thai(high)}ล้าน` : '';
	[...low].forEach((char, i) => {
		const digit = Number(char);
		const place = low.length - 1 - i;
		if (digit === 0) return;
		if (place === 1 && digit <= 2) out += digit === 1 ? 'สิบ' : 'ยี่สิบ';
		else if (place === 0 && digit === 1 && text.length > 1) out += 'เอ็ด';
		else out += DIGITS[digit]! + PLACES[place]!;
	});
	return out;
}
def('BAHTTEXT', 'n', (_, value: number) => {
	const rounded = round15(roundTo(finite(Math.abs(value)), 2));
	if (rounded >= 1e21) throw new XlsUncalculated('number-too-large-for-words');
	const [baht = '', satang = ''] = rounded.toFixed(2).split('.');
	const [whole, part] = [thai(baht), thai(satang)];
	const sign = value < 0 ? 'ลบ' : '';
	if (!whole && !part) return `${sign}ศูนย์บาทถ้วน`;
	return `${sign}${whole ? `${whole}บาท` : ''}${part ? `${part}สตางค์` : 'ถ้วน'}`;
});

def('FILTERXML', 'tt', (c, xml: string, path: string) => {
	const texts = filterXml(xml, path);
	if (!texts) throw E.VALUE;
	const { rules } = c;
	const values = texts.map((text): Scalar => {
		const value = text?.trim();
		if (!value) return E.VALUE;
		if (/^(true|false)$/i.test(value)) return value.toLowerCase() === 'true';
		return parseNumber(value, rules) ?? value;
	});
	if (values.length === 1 && values[0] === E.VALUE) throw E.VALUE;
	return new Matrix(values.length, 1, values);
});

const asked = (names: string): void => {
	for (const name of names.split(' '))
		def(name, 'r*', (c, ...args) =>
			c.outside(
				name,
				args.map((arg) => (arg instanceof Reference ? (c.matrix(arg).data.length === 1 ? c.matrix(arg).at(0, 0) : c.matrix(arg)) : arg)),
				`function-not-supported: ${name}`,
			),
		);
};
asked('CUBEVALUE CUBEMEMBER CUBERANKEDMEMBER CUBEMEMBERPROPERTY CUBESET CUBESETCOUNT CUBEKPIMEMBER RTD WEBSERVICE STOCKHISTORY');
