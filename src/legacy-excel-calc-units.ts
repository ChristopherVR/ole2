/**
 * Units of `CONVERT`: their size in the base unit of their kind.
 *
 * @module legacy-excel-calc-units
 */
export interface Unit {
	kind: string;
	factor: number;
	/** Takes metric prefixes; the power they are raised to. */
	metric?: number;
	/** Added after the factor, for temperatures. */
	offset?: number;
}
export const UNITS = new Map<string, Unit>();

const INCH = 0.0254;
const FOOT = 0.3048;
const YARD = 0.9144;
const MILE = 1609.344;
const NAUTICAL = 1852;
const LIGHT_YEAR = 9.46073047258e15;
const ANGSTROM = 1e-10;
const POINT = INCH / 72;
const GALLON = 231 * INCH ** 3;
const POUND = 453.59237;

/** Entries of names separated by commas; a trailing `*`, `*2` or `*3` allows prefixes. */
function add(kind: string, entries: Record<string, number>): void {
	for (const [names, factor] of Object.entries(entries)) {
		const [list = '', metric] = names.split('*');
		for (const name of list.split(','))
			UNITS.set(name, { kind, factor, ...(metric === undefined ? {} : { metric: Number(metric || 1) }) });
	}
}
add('mass', {
	'g*': 1,
	sg: 14593.9029372064,
	lbm: POUND,
	'u*': 1 / 6.02214179421676e23,
	ozm: POUND / 16,
	grain: POUND / 7000,
	'cwt,shweight': POUND * 100,
	'lcwt,uk_cwt,hweight': POUND * 112,
	stone: POUND * 14,
	ton: POUND * 2000,
	'uk_ton,LTON,brton': POUND * 2240,
});
add('distance', {
	'm*': 1,
	mi: MILE,
	Nmi: NAUTICAL,
	in: INCH,
	ft: FOOT,
	yd: YARD,
	'ang*': ANGSTROM,
	ell: 45 * INCH,
	'ly*': LIGHT_YEAR,
	'parsec,pc*': 3.08567758128155e16,
	'Pica,Picapt': POINT,
	pica: INCH / 6,
	survey_mi: (5280 * 1200) / 3937,
});
add('time', { yr: 31557600, 'day,d': 86400, hr: 3600, 'mn,min': 60, 'sec,s*': 1 });
add('pressure', { 'Pa,p*': 1, 'atm,at*': 101325, 'mmHg*': 133.322, psi: 6894.75729316836, Torr: 101325 / 760 });
add('force', { 'N*': 1, 'dyn,dy*': 1e-5, lbf: 4.4482216152605, 'pond*': 0.00980665 });
add('energy', {
	'J*': 1,
	'e*': 1e-7,
	'c*': 4.184,
	'cal*': 4.1868,
	'eV,ev*': 1 / 6.24150964712042e18,
	'HPh,hh': 2684519.53769617,
	'Wh,wh*': 3600,
	flb: 1.3558179483314,
	'BTU,btu': 1055.05585262,
});
add('power', { 'HP,h': 745.69987158227, 'W,w*': 1, PS: 735.49875 });
add('magnetism', { 'T*': 1, 'ga*': 1e-4 });
add('volume', {
	tsp: GALLON / 768,
	tspm: 5e-6,
	tbs: GALLON / 256,
	oz: GALLON / 128,
	cup: GALLON / 16,
	'pt,us_pt': GALLON / 8,
	'uk_pt*': 0.00056826125,
	qt: GALLON / 4,
	uk_qt: 0.0011365225,
	gal: GALLON,
	uk_gal: 0.00454609,
	'l,L,lt*': 1e-3,
	'ang3,ang^3*3': ANGSTROM ** 3,
	barrel: GALLON * 42,
	bushel: 0.03523907016688,
	'ft3,ft^3': FOOT ** 3,
	'in3,in^3': INCH ** 3,
	'ly3,ly^3': LIGHT_YEAR ** 3,
	'm3,m^3*3': 1,
	'mi3,mi^3': MILE ** 3,
	'yd3,yd^3': YARD ** 3,
	'Nmi3,Nmi^3': NAUTICAL ** 3,
	'Picapt3,Picapt^3,Pica3,Pica^3': POINT ** 3,
	'GRT,regton': FOOT ** 3 * 100,
	MTON: FOOT ** 3 * 40,
});
add('area', {
	uk_acre: 4046.8564224,
	us_acre: 4046.87260987425,
	'ang2,ang^2*2': ANGSTROM ** 2,
	'ar*': 100,
	'ft2,ft^2': FOOT ** 2,
	ha: 10000,
	'in2,in^2': INCH ** 2,
	'ly2,ly^2': LIGHT_YEAR ** 2,
	'm2,m^2*2': 1,
	Morgen: 2500,
	'mi2,mi^2': MILE ** 2,
	'Nmi2,Nmi^2': NAUTICAL ** 2,
	'Picapt2,Picapt^2,Pica2,Pica^2': POINT ** 2,
	'yd2,yd^2': YARD ** 2,
});
add('information', { 'bit*': 1, 'byte*': 8 });
add('speed', { admkn: 1853.184 / 3600, kn: NAUTICAL / 3600, 'm/h,m/hr*': 1 / 3600, 'm/s,m/sec*': 1, 'mph*': MILE / 3600 });
const ZERO = 273.15;
for (const [names, factor, offset] of [
	['C,cel', 1, 0],
	['K,kel', 1, -ZERO],
	['F,fah', 5 / 9, -160 / 9],
	['Rank', 5 / 9, -ZERO],
	['Reau', 1.25, 0],
] as const)
	for (const name of names.split(','))
		UNITS.set(name, { kind: 'temperature', factor, offset, ...(names.startsWith('K') ? { metric: 1 } : {}) });
