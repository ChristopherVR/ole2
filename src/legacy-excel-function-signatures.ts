/**
 * Argument counts and operand types of the BIFF8 built-in functions, used when
 * writing formulas. The function ids are in `legacy-excel-workbook-functions.ts`.
 *
 * Each entry is `NAME min max types`; the last type repeats. A type says which
 * token class an argument gets for a reference and for a computed value. The
 * table was measured from the tokens Excel 16 writes when it saves `.xls`
 * files (every function and argument, in plain, array and nested formulas), not
 * taken from another implementation:
 *
 * - `V` value, follows the class of the surrounding expression
 * - `P` always a single value
 * - `L` value, evaluated on its own (`IF` condition)
 * - `K` as `L`, but as an array when the surrounding expression is one
 * - `A` array
 * - `R` reference; computed values as `K`
 * - `T` reference; computed values as `L`
 * - `S` reference; computed values as `V`
 * - `U` reference; computed values as `P`
 * - `Q` reference; computed values as `A`
 * - `F` reference only
 *
 * @module legacy-excel-function-signatures
 */
import { XLS_FUNCTIONS } from './legacy-excel-workbook-functions.js';

export type XlsArgumentType = 'V' | 'P' | 'L' | 'K' | 'A' | 'R' | 'T' | 'S' | 'U' | 'Q' | 'F';

export interface XlsFunctionSignature {
	id: number;
	/** Uses `PtgFunc` (fixed argument count) instead of `PtgFuncVar`. */
	fixed: boolean;
	min: number;
	max: number;
	types: string;
	/** What the function returns: a reference, an array or a single value. */
	returns: 'reference' | 'array' | 'value';
	volatile: boolean;
}

const TABLE =
	'COUNT 1 30 R|IF 2 3 LT|ISNA 1 1 V|ISERROR 1 1 V|SUM 1 30 R|AVERAGE 1 30 R|MIN 1 30 R|MAX 1 30 R|' +
	'ROW 0 1 F|COLUMN 0 1 F|NA 0 0|NPV 2 30 VR|STDEV 1 30 R|DOLLAR 1 2 V|FIXED 1 3 V|SIN 1 1 V|' +
	'COS 1 1 V|TAN 1 1 V|ATAN 1 1 V|PI 0 0|SQRT 1 1 V|EXP 1 1 V|LN 1 1 V|LOG10 1 1 V|ABS 1 1 V|' +
	'INT 1 1 V|SIGN 1 1 V|ROUND 2 2 V|LOOKUP 2 3 VQ|INDEX 2 4 QP|REPT 2 2 V|MID 3 3 V|LEN 1 1 V|' +
	'VALUE 1 1 V|TRUE 0 0|FALSE 0 0|AND 1 30 R|OR 1 30 R|NOT 1 1 V|MOD 2 2 V|DCOUNT 3 3 FS|' +
	'DSUM 3 3 FS|DAVERAGE 3 3 FS|DMIN 3 3 FS|DMAX 3 3 FS|DSTDEV 3 3 FS|VAR 1 30 R|DVAR 3 3 FS|' +
	'TEXT 2 2 V|LINEST 1 4 QQU|TREND 1 4 QQQU|LOGEST 1 4 QQU|GROWTH 1 4 QQQU|PV 3 5 V|FV 3 5 V|' +
	'NPER 3 5 V|PMT 3 5 V|RATE 3 6 V|MIRR 3 3 QV|IRR 1 2 QV|RAND 0 0|MATCH 2 3 VRS|DATE 3 3 V|' +
	'TIME 3 3 V|DAY 1 1 V|MONTH 1 1 V|YEAR 1 1 V|WEEKDAY 1 2 V|HOUR 1 1 V|MINUTE 1 1 V|SECOND 1 1 V|' +
	'NOW 0 0|AREAS 1 1 F|ROWS 1 1 Q|COLUMNS 1 1 Q|OFFSET 3 5 FV|SEARCH 2 3 V|TRANSPOSE 1 1 L|' +
	'TYPE 1 1 K|ATAN2 2 2 V|ASIN 1 1 V|ACOS 1 1 V|CHOOSE 2 30 LT|HLOOKUP 3 4 PTTP|VLOOKUP 3 4 PTTP|' +
	'ISREF 1 1 R|LOG 1 2 V|CHAR 1 1 V|LOWER 1 1 V|UPPER 1 1 V|PROPER 1 1 V|LEFT 1 2 V|RIGHT 1 2 V|' +
	'EXACT 2 2 V|TRIM 1 1 V|REPLACE 4 4 V|SUBSTITUTE 3 4 V|CODE 1 1 V|FIND 2 3 V|CELL 1 2 PF|' +
	'ISERR 1 1 V|ISTEXT 1 1 V|ISNUMBER 1 1 V|ISBLANK 1 1 V|T 1 1 S|N 1 1 S|DATEVALUE 1 1 V|' +
	'TIMEVALUE 1 1 V|SLN 3 3 V|SYD 4 4 V|DDB 4 5 V|INDIRECT 1 2 V|CLEAN 1 1 V|MDETERM 1 1 A|' +
	'MINVERSE 1 1 A|MMULT 2 2 A|IPMT 4 6 V|PPMT 4 6 V|COUNTA 1 30 R|PRODUCT 1 30 R|FACT 1 1 V|' +
	'DPRODUCT 3 3 FS|ISNONTEXT 1 1 V|STDEVP 1 30 R|VARP 1 30 R|DSTDEVP 3 3 FS|DVARP 3 3 FS|' +
	'TRUNC 1 2 V|ISLOGICAL 1 1 V|DCOUNTA 3 3 FS|USDOLLAR 1 2 V|FINDB 2 3 V|SEARCHB 2 3 V|' +
	'REPLACEB 4 4 V|LEFTB 1 2 V|RIGHTB 1 2 V|MIDB 3 3 V|LENB 1 1 V|ROUNDUP 2 2 V|ROUNDDOWN 2 2 V|' +
	'ASC 1 1 V|DBCS 1 1 V|RANK 2 3 VFV|ADDRESS 2 5 V|DAYS360 2 3 V|TODAY 0 0|VDB 5 7 V|MEDIAN 1 30 R|' +
	'SUMPRODUCT 1 30 A|SINH 1 1 V|COSH 1 1 V|TANH 1 1 V|ASINH 1 1 V|ACOSH 1 1 V|ATANH 1 1 V|' +
	'DGET 3 3 FS|INFO 1 1 V|DB 4 5 V|FREQUENCY 2 2 Q|ERROR.TYPE 1 1 V|AVEDEV 1 30 R|BETADIST 3 5 V|' +
	'GAMMALN 1 1 V|BETAINV 3 5 V|BINOMDIST 4 4 V|CHIDIST 2 2 V|CHIINV 2 2 V|COMBIN 2 2 V|' +
	'CONFIDENCE 3 3 V|CRITBINOM 3 3 V|EVEN 1 1 V|EXPONDIST 3 3 V|FDIST 3 3 V|FINV 3 3 V|FISHER 1 1 V|' +
	'FISHERINV 1 1 V|FLOOR 2 2 V|GAMMADIST 4 4 V|GAMMAINV 3 3 V|CEILING 2 2 V|HYPGEOMDIST 4 4 V|' +
	'LOGNORMDIST 3 3 V|LOGINV 3 3 V|NEGBINOMDIST 3 3 V|NORMDIST 4 4 V|NORMSDIST 1 1 V|NORMINV 3 3 V|' +
	'NORMSINV 1 1 V|STANDARDIZE 3 3 V|ODD 1 1 V|PERMUT 2 2 V|POISSON 3 3 V|TDIST 3 3 V|WEIBULL 4 4 V|' +
	'SUMXMY2 2 2 A|SUMX2MY2 2 2 A|SUMX2PY2 2 2 A|CHITEST 2 2 A|CORREL 2 2 A|COVAR 2 2 A|' +
	'FORECAST 3 3 VA|FTEST 2 2 A|INTERCEPT 2 2 A|PEARSON 2 2 A|RSQ 2 2 A|STEYX 2 2 A|SLOPE 2 2 A|' +
	'TTEST 4 4 AAV|PROB 3 4 AAV|DEVSQ 1 30 R|GEOMEAN 1 30 R|HARMEAN 1 30 R|SUMSQ 1 30 R|KURT 1 30 R|' +
	'SKEW 1 30 R|ZTEST 2 3 RV|LARGE 2 2 RV|SMALL 2 2 RV|QUARTILE 2 2 RV|PERCENTILE 2 2 RV|' +
	'PERCENTRANK 2 3 RV|MODE 1 30 A|TRIMMEAN 2 2 RV|TINV 2 2 V|CONCATENATE 1 30 V|POWER 2 2 V|' +
	'RADIANS 1 1 V|DEGREES 1 1 V|SUBTOTAL 2 30 VF|SUMIF 2 3 FVF|COUNTIF 2 2 FV|COUNTBLANK 1 1 F|' +
	'ISPMT 4 4 V|DATEDIF 3 3 V|DATESTRING 1 1 V|NUMBERSTRING 2 2 V|ROMAN 1 2 V|GETPIVOTDATA 2 30 SSV|' +
	'HYPERLINK 1 2 PL|PHONETIC 1 1 F|AVERAGEA 1 30 R|MAXA 1 30 R|MINA 1 30 R|STDEVPA 1 30 R|' +
	'VARPA 1 30 R|STDEVA 1 30 R|VARA 1 30 R';

const REFERENCE = new Set(['IF', 'CHOOSE', 'INDEX', 'OFFSET', 'INDIRECT']);
const ARRAY = new Set(
	'TRANSPOSE MMULT MINVERSE LINEST LOGEST TREND GROWTH FREQUENCY'.split(' '),
);
const VOLATILE = new Set('RAND NOW TODAY OFFSET INDIRECT CELL INFO'.split(' '));
const IDS = new Map([...XLS_FUNCTIONS].map(([id, info]) => [info.name, { id, argc: info.argc }]));

export const XLS_FUNCTION_SIGNATURES: ReadonlyMap<string, XlsFunctionSignature> = new Map(
	TABLE.split('|').map((entry) => {
		const [name = '', min, max, types = ''] = entry.split(' ');
		const info = IDS.get(name)!;
		const signature: XlsFunctionSignature = {
			id: info.id,
			fixed: info.argc >= 0,
			min: Number(min),
			max: Number(max),
			types,
			returns: REFERENCE.has(name) ? 'reference' : ARRAY.has(name) ? 'array' : 'value',
			volatile: VOLATILE.has(name),
		};
		return [name, signature] as const;
	}),
);

/** Argument type at a position. */
export function argumentType(signature: XlsFunctionSignature, index: number): XlsArgumentType {
	const { types } = signature;
	return (types[Math.min(index, types.length - 1)] ?? 'V') as XlsArgumentType;
}

/** Argument counts and operand types of a function stored by name. */
export interface XlsNamedSignature {
	min: number;
	max: number;
	types: string;
}

/**
 * Functions newer than Excel 2003. A `.xls` file stores them as user-defined
 * calls to a hidden name with an `_xlfn.` prefix. Measured like the table
 * above; where a function takes more arguments than types, the last two types
 * alternate.
 */
export const XLS_FUTURE_FUNCTIONS: ReadonlyMap<string, XlsNamedSignature> = new Map(
	(
		'IFERROR 2 2 VR|SUMIFS 3 29 RRP|COUNTIFS 2 29 RP|AVERAGEIF 2 3 RP|AVERAGEIFS 3 29 RRP|' +
		'CUBEVALUE 1 29 PRR|CUBEMEMBER 2 3 PR|CUBERANKEDMEMBER 3 4 P|CUBEMEMBERPROPERTY 3 3 P|' +
		'CUBESET 2 5 PRPP|CUBESETCOUNT 1 1 P|CUBEKPIMEMBER 3 4 P|AGGREGATE 3 29 PPRR|' +
		'STDEV.S 1 29 R|STDEV.P 1 29 R|VAR.S 1 29 R|VAR.P 1 29 R|NORM.DIST 4 4 P|NORM.INV 3 3 P|' +
		'NORM.S.DIST 2 2 P|NORM.S.INV 1 1 P|T.DIST 3 3 P|T.DIST.2T 2 2 P|T.DIST.RT 2 2 P|' +
		'T.INV 2 2 P|T.INV.2T 2 2 P|T.TEST 4 4 AAPP|F.DIST 4 4 P|F.DIST.RT 3 3 P|F.INV 3 3 P|' +
		'F.INV.RT 3 3 P|F.TEST 2 2 A|CHISQ.DIST 3 3 P|CHISQ.DIST.RT 2 2 P|CHISQ.INV 2 2 P|' +
		'CHISQ.INV.RT 2 2 P|CHISQ.TEST 2 2 A|BINOM.DIST 4 4 P|BINOM.INV 3 3 P|BETA.DIST 4 6 P|' +
		'BETA.INV 3 5 P|GAMMA.DIST 4 4 P|GAMMA.INV 3 3 P|GAMMALN.PRECISE 1 1 P|' +
		'LOGNORM.DIST 4 4 P|LOGNORM.INV 3 3 P|NEGBINOM.DIST 4 4 P|HYPGEOM.DIST 5 5 P|' +
		'POISSON.DIST 3 3 P|EXPON.DIST 3 3 P|WEIBULL.DIST 4 4 P|CONFIDENCE.NORM 3 3 P|' +
		'CONFIDENCE.T 3 3 P|COVARIANCE.P 2 2 A|COVARIANCE.S 2 2 A|MODE.SNGL 1 29 A|' +
		'MODE.MULT 1 29 A|PERCENTILE.INC 2 2 RP|PERCENTILE.EXC 2 2 RP|PERCENTRANK.INC 2 3 RPP|' +
		'PERCENTRANK.EXC 2 3 RPP|QUARTILE.INC 2 2 RP|QUARTILE.EXC 2 2 RP|RANK.EQ 2 3 PR|' +
		'RANK.AVG 2 3 PR|CEILING.PRECISE 1 2 P|FLOOR.PRECISE 1 2 P|ISO.CEILING 1 2 P|' +
		'ERF.PRECISE 1 1 R|ERFC.PRECISE 1 1 R|NETWORKDAYS.INTL 2 4 RRP|WORKDAY.INTL 2 4 RRP|' +
		'Z.TEST 2 3 RPP|ACOT 1 1 P|ACOTH 1 1 P|ARABIC 1 1 P|BASE 2 3 P|BINOM.DIST.RANGE 3 4 P|' +
		'BITAND 2 2 P|BITLSHIFT 2 2 P|BITOR 2 2 P|BITRSHIFT 2 2 P|BITXOR 2 2 P|' +
		'CEILING.MATH 1 3 P|COMBINA 2 2 P|COT 1 1 P|COTH 1 1 P|CSC 1 1 P|CSCH 1 1 P|DAYS 2 2 P|' +
		'DECIMAL 2 2 P|ENCODEURL 1 1 P|FILTERXML 2 2 P|FLOOR.MATH 1 3 P|FORMULATEXT 1 1 R|' +
		'GAMMA 1 1 P|GAUSS 1 1 P|IFNA 2 2 VR|IMCOSH 1 1 R|IMCOT 1 1 R|IMCSC 1 1 R|IMCSCH 1 1 R|' +
		'IMSEC 1 1 R|IMSECH 1 1 R|IMSINH 1 1 R|IMTAN 1 1 R|ISFORMULA 1 1 R|ISOWEEKNUM 1 1 P|' +
		'MUNIT 1 1 P|NUMBERVALUE 1 3 P|PDURATION 3 3 P|PERMUTATIONA 2 2 P|PHI 1 1 P|RRI 3 3 P|' +
		'SEC 1 1 P|SECH 1 1 P|SHEET 0 1 R|SHEETS 0 1 R|SKEW.P 1 29 R|UNICHAR 1 1 P|UNICODE 1 1 P|' +
		'WEBSERVICE 1 1 P|XOR 1 29 R|CONCAT 1 29 R|TEXTJOIN 3 29 RPRR|IFS 2 29 VR|' +
		'SWITCH 3 29 VVRVRVRR|MAXIFS 3 29 RRP|MINIFS 3 29 RRP|FORECAST.LINEAR 3 3 PAA|' +
		'FORECAST.ETS 3 6 PRRPP|FORECAST.ETS.STAT 3 6 RRPP|FORECAST.ETS.CONFINT 3 7 PRRPP|' +
		'FORECAST.ETS.SEASONALITY 2 4 RRPP|XLOOKUP 3 6 PRRRPP|XMATCH 2 4 PRPP|SORTBY 2 29 AAP|' +
		'UNIQUE 1 3 APP|SEQUENCE 1 4 P|RANDARRAY 0 5 P|TEXTBEFORE 2 6 P|TEXTAFTER 2 6 P|' +
		'TEXTSPLIT 2 6 P|VSTACK 1 29 R|HSTACK 1 29 R|TOCOL 1 3 RPP|TOROW 1 3 RPP|TAKE 2 3 RPP|' +
		'DROP 2 3 RPP|WRAPROWS 2 3 APP|WRAPCOLS 2 3 APP|EXPAND 2 4 APP|CHOOSECOLS 2 29 RPP|' +
		'CHOOSEROWS 2 29 RPP|VALUETOTEXT 1 2 P|ARRAYTOTEXT 1 2 AP|STOCKHISTORY 2 29 P|' +
		'BAHTTEXT 1 1 P|FILTER 2 3 RRP|SORT 1 4 AP|ANCHORARRAY 1 1 F|RTD 3 29 P'
	)
		.split('|')
		.map((entry) => {
			const [name, min, max, types] = entry.split(' ') as [string, string, string, string?];
			return [name, { min: Number(min), max: Number(max), types: types ?? '' }] as const;
		}),
);

/** Argument type of a function stored by name. */
export function namedArgumentType({ types }: XlsNamedSignature, index: number): XlsArgumentType {
	const at = index < types.length ? index : Math.max(0, types.length - 2) + ((index - types.length) % 2);
	return (types[Math.min(at, types.length - 1)] ?? 'R') as XlsArgumentType;
}

/** Analysis ToolPak functions, stored as names of the add-in supporting book. */
export const XLS_ADDIN_FUNCTIONS: ReadonlySet<string> = new Set(
	(
		'ACCRINT ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY BIN2DEC BIN2HEX BIN2OCT ' +
		'COMPLEX CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CUMIPMT CUMPRINC ' +
		'DEC2BIN DEC2HEX DEC2OCT DELTA DISC DOLLARDE DOLLARFR DURATION EDATE EFFECT EOMONTH ERF ERFC ' +
		'FACTDOUBLE FVSCHEDULE GCD GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS IMAGINARY IMARGUMENT ' +
		'IMCONJUGATE IMCOS IMDIV IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSIN IMSQRT IMSUB ' +
		'IMSUM INTRATE ISEVEN ISODD LCM MDURATION MROUND MULTINOMIAL NETWORKDAYS NOMINAL OCT2BIN ' +
		'OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT QUOTIENT ' +
		'RANDBETWEEN RECEIVED SERIESSUM SQRTPI TBILLEQ TBILLPRICE TBILLYIELD WEEKNUM WORKDAY XIRR XNPV ' +
		'YEARFRAC YIELD YIELDDISC YIELDMAT'
	).split(' '),
);
