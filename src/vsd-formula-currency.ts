/** Amounts of money in ShapeSheet formulas, written the way Visio 16 does. */
import type { VsdFormulaLocale } from './vsd-formula-settings.js';

/** Currencies that Visio knows, with the numbers that it stores for them. */
const KNOWN =
	'ADP97 AED195 AFA94 ALL95 AMD100 ANG170 AOA98 ARS56 ATS12 AUD13 AWG101 AZM102 BAM110 BBD105 BDT104 ' +
	'BEF14 BGL113 BGN114 BHD103 BIF115 BMD57 BND112 BOB58 BRL88 BRR59 BSD60 BTN109 BWP111 BYB92 BYR106 ' +
	'BZD107 CAD15 CDF121 CHF16 CLP61 CNY17 COP62 CRC63 CSD204 CUP123 CVE118 CYP124 CZK64 DEM18 DJF125 ' +
	'DKK19 DOP65 DZD96 ECS66 EEK128 EGP67 ERN127 ESP20 ETB129 EUR10 FIM21 FJD131 FKP130 FRF22 GBP23 ' +
	'GEL134 GHC135 GIP136 GMD133 GNF138 GRD24 GTQ137 GWP139 GYD140 HKD25 HNL68 HRK122 HTG141 HUF26 IDR27 ' +
	'IEP28 ILS29 INR69 IQD144 IRR143 ISK142 ITL30 JMD70 JOD71 JPY31 KES146 KGS148 KHR116 KMF120 KPW147 ' +
	'KRW32 KWD72 KYD119 KZT145 LAK149 LBP151 LKR183 LRD153 LSL152 LTL155 LUF33 LVL150 LYD154 MAD165 ' +
	'MDL163 MGA202 MGF157 MKD156 MMK167 MNT164 MOP73 MRO161 MTL160 MUR162 MVR159 MWK158 MXN34 MYR35 ' +
	'MZM166 NAD168 NGN171 NIO74 NLG36 NOK37 NPR169 NZD38 OMR172 PAB75 PEN76 PGK173 PHP39 PKR77 PLN89 ' +
	'PLZ40 PTE41 PYG78 QAR174 ROL42 RSD203 RUB90 RUR43 RWF175 SAR79 SBD181 SCR179 SDD184 SEK44 SGD45 ' +
	'SHP176 SIT80 SKK81 SLL180 SOS182 SRG185 STD178 SVC82 SYP187 SZL186 THB46 TJR188 TJS189 TMM193 ' +
	'TND192 TOP191 TPE126 TRY83 TTD84 TWD47 TZS190 UAH93 UGX194 USD11 UYU85 UZS196 VEB86 VEF201 VES205 ' +
	'VND87 VUV197 WST177 XAF117 XCD99 XEU48 XOF108 XPF132 XXX1 YER198 YUM91 YUN49 ZAR50 ZMK199 ZWD200';
const NUMBERS = new Map([...KNOWN.matchAll(/([A-Z]{3})(\d+)/g)].map(([, code, number]) => [code!, Number(number)] as const));
const CODES = new Map([...NUMBERS].map(([code, number]) => [number, code] as const));
/** Decimal places where there are not two. */
const DIGITS = new Map([
	...['CLP', 'EUR', 'JPY', 'KRW', 'PYG'].map((code) => [code, 0] as const),
	...['BHD', 'JOD', 'KWD', 'LYD', 'OMR', 'TND'].map((code) => [code, 3] as const),
]);
/** The code of an amount without a currency. */
export const NO_CURRENCY = 'XXX';
const SCALE = 10_000;
/** Visio loses larger amounts when it saves them, and shows some of them wrong. */
const LIMIT = 2n ** 54n;

/** What a product of doubles leaves out. */
function lost(a: number, b: number, product: number): number {
	const split = (value: number): [number, number] => {
		const high = value * 134_217_729 - (value * 134_217_729 - value);
		return [high, value - high];
	};
	const [[a1, a2], [b1, b2]] = [split(a), split(b)];
	return a1 * b1 - product + a1 * b2 + a2 * b1 + a2 * b2;
}

/** Amounts have four decimal places; an exact half goes to the even one. Undefined when it is too large. */
export function vsdCurrencyAmount(value: number): number | undefined {
	const size = Math.abs(value);
	const count = size * SCALE;
	if (!(count < Number(LIMIT))) return undefined;
	const low = Math.floor(count);
	const half = count - low - 0.5 || lost(size, SCALE, count);
	const next = low + (half > 0 || (half === 0 && low % 2) ? 1 : 0);
	return next ? (Math.sign(value) * next) / SCALE : 0;
}

/** The nine bytes of an amount in a cell. */
export function encodeVsdCurrency(value: number, code: string): Uint8Array | undefined {
	const number = NUMBERS.get(code);
	if (number === undefined) return undefined;
	const bytes = new Uint8Array(9);
	let rest = BigInt.asUintN(55, BigInt(Math.round(value * SCALE)));
	bytes[0] = VSD_CURRENCY;
	for (let at = 1; at < 8; at++, rest >>= 8n) bytes[at] = Number(rest & 0xffn);
	bytes[8] = number;
	return bytes;
}

export function decodeVsdCurrency(bytes: Uint8Array): { readonly value: number; readonly code: string } | undefined {
	const code = CODES.get(bytes[8]!);
	let value = 0n;
	for (let at = 7; at > 0; at--) value = (value << 8n) | BigInt(bytes[at]!);
	return code === undefined ? undefined : { value: Number(BigInt.asIntN(55, value)) / SCALE, code };
}

/** Unit of an amount of money. */
export const VSD_CURRENCY = 0x6e;

/** Whether Visio answers a currency code with an error. It knows 192 of all codes of three letters
 * and `SYS`. */
export const isUnknownVsdCurrency = (code: string): boolean => !NUMBERS.has(code);

/** Undefined for an amount whose text is not known. */
export function vsdCurrencyText(
	value: number,
	code: string,
	locale: VsdFormulaLocale | undefined,
): string | undefined {
	const own = locale?.currency;
	if (!own || !NUMBERS.has(code)) return undefined;
	const mine = code === own.code;
	const places = mine ? 2 : (DIGITS.get(code) ?? 2);
	const scale = 10 ** places;
	const amount = Math.floor(Math.abs(value) * scale + 0.5 + 1e-9) / scale;
	if (amount >= 1e15) return undefined;
	const [whole = '', part] = amount.toFixed(places).split('.');
	const number = whole.replace(/\B(?=(\d{3})+$)/g, ',') + (part ? `.${part}` : '');
	const negative = value < 0 && amount > 0;
	if (code === NO_CURRENCY && !mine) return `${negative ? '-' : ''}${number}`;
	const text = mine ? `${own.symbol}${number}` : `${number} ${code}`;
	return negative ? `(${text})` : text;
}
