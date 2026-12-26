/** Amounts of money in ShapeSheet formulas, written the way Visio 16 does. */
import type { VsdFormulaLocale } from './vsd-formula-settings.js';

/** Currencies that Visio knows, by the number of decimal places that it writes. */
const KNOWN: readonly (readonly [number, string])[] = [
	[0, 'CLP EUR JPY KRW PYG'],
	[3, 'BHD JOD KWD LYD OMR TND'],
	[
		2,
		'AED ALL AMD ANG AOA ARS ATS AUD AWG BAM BBD BDT BEF BGN BIF BMD BND BOB BRL BSD BTN BWP BYR BZD CAD CDF ' +
			'CHF CNY COP CRC CUP CVE CYP CZK DEM DJF DKK DOP DZD ECS EEK EGP ERN ESP ETB FIM FJD FKP FRF GBP GEL ' +
			'GHC GIP GMD GNF GRD GTQ GYD HKD HNL HRK HTG HUF IDR IEP ILS INR IQD IRR ISK ITL JMD KES KGS KHR KMF ' +
			'KPW KYD KZT LAK LBP LKR LRD LSL LTL LUF LVL MAD MDL MGA MKD MMK MNT MOP MRO MTL MUR MVR MWK MXN MYR ' +
			'NAD NGN NIO NLG NOK NPR NZD PAB PEN PGK PHP PKR PLN PTE QAR RSD RUB RWF SAR SBD SCR SEK SGD SHP SIT ' +
			'SKK SLL SOS STD SVC SYP SZL THB TJS TOP TRY TTD TWD TZS UAH UGX USD UYU UZS VEF VND VUV WST XAF XCD ' +
			'XOF XPF YER ZAR ZMK ZWD',
	],
];
const DIGITS = new Map(KNOWN.flatMap(([digits, codes]) => codes.split(' ').map((code) => [code, digits] as const)));
/** Codes that came after Visio's list. */
const REFUSED = new Set('AFN AZN GHS MZN RON SDG SRD TMT ZMW'.split(' '));

/** Whether Visio answers a currency code with an error. */
export const isUnknownVsdCurrency = (code: string): boolean => REFUSED.has(code) || !/^[A-Z]{3}$/.test(code);

/** Undefined for an amount whose text is not known. */
export function vsdCurrencyText(
	value: number,
	code: string,
	locale: VsdFormulaLocale | undefined,
): string | undefined {
	const own = locale?.currency;
	const digits = DIGITS.get(code);
	if (!own || digits === undefined) return undefined;
	const mine = code === own.code;
	const places = mine ? 2 : digits;
	const scale = 10 ** places;
	const amount = Math.floor(Math.abs(value) * scale + 0.5 + 1e-9) / scale;
	if (amount >= 1e15) return undefined;
	const [whole = '', part] = amount.toFixed(places).split('.');
	const number = whole.replace(/\B(?=(\d{3})+$)/g, ',') + (part ? `.${part}` : '');
	const text = mine ? `${own.symbol}${number}` : `${number} ${code}`;
	return value < 0 && amount ? `(${text})` : text;
}
