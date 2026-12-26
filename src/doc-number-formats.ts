/**
 * Numbers in the formats a list level can have ([MS-OSHARED] 2.2.1.3 MSONFC).
 * The specification only names them; the texts, and where the lettered ones
 * start again, are those Word 16 shows. Word has nine more, such as Greek
 * letters, but writes them to a DOC as Arabic numbers.
 *
 * @module doc-number-formats
 */
import { numberWords, ordinal } from './doc-number-words.js';

export function roman(n: number): string {
	let out = '', left = n;
	for (const [value, text] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
		while (left >= value) { out += text; left -= value; }
	}
	return out;
}

/** Characters from `first` on, without those at the offsets in `skip`. */
const range = (first: number, count: number, ...skip: number[]) => Array.from({ length: count }, (_, i) => i).filter((i) => !skip.includes(i)).map((i) => String.fromCodePoint(first + i));

/** Letters that are doubled, tripled and so on after the last one, and the number after which they start again. */
interface Letters { readonly letters: readonly string[]; readonly period: number }
const LATIN: Letters = { letters: range(0x41, 26), period: 780 };
const RUSSIAN: Letters = { letters: range(0x410, 32, 9, 26, 28), period: 870 };
const DAGGERS: Letters = { letters: [...'*†‡§'], period: 120 };
/** Zero width non-joiners keep the repeated letters from joining. */
const ARABIC_LETTERS: Letters = { letters: [...'أبتثجحخدذرزسشصضطظعغفقكلمنهوي'].map((c) => `${c}\u200c`), period: 392 };
const ARABIC_ABJAD: Letters = { letters: [...'أبجدهوزحطيكلمنسعفصقرشتثخذضظغ'].map((c) => `\u200c${c}`), period: 392 };
const HINDI_CONSONANTS: Letters = { letters: range(0x915, 37), period: 304 };
const HINDI_VOWELS: Letters = { letters: [...range(0x905, 16), 'अं', 'अः'], period: 304 };
const THAI_LETTERS: Letters = { letters: range(0xe01, 46, 2, 4, 5, 0x23, 0x25), period: 1230 };

/** Characters that start again after the last one. */
const AIUEO = [...'アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン'];
const IROHA = [...'イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン'];
const HALF_WIDTH: Readonly<Record<string, string>> = Object.fromEntries([
	...[...'ヲアイウエオ'].map((c, i) => [c, String.fromCharCode([0xff66, 0xff71, 0xff72, 0xff73, 0xff74, 0xff75][i]!)]),
	...AIUEO.slice(5, 44).map((c, i) => [c, String.fromCharCode(0xff76 + i)]), ['ン', '\uff9d'],
]) as Record<string, string>;
const halfWidth = (letters: readonly string[]) => letters.map((c) => HALF_WIDTH[c] ?? c);
const STEMS = [...'甲乙丙丁戊己庚辛壬癸'];
const BRANCHES = [...'子丑寅卯辰巳午未申酉戍亥'];
const CYCLES: Readonly<Record<number, readonly string[]>> = {
	12: halfWidth(AIUEO), 13: halfWidth(IROHA), 20: AIUEO, 21: IROHA,
	24: [...'가나다라마바사아자차카타파하'], 25: [...'ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ'],
	32: Array.from({ length: 60 }, (_, i) => STEMS[i % 10]! + BRANCHES[i % 12]!),
};
/** Characters for the first numbers; those after the last one are Arabic. */
const FIRST: Readonly<Record<number, readonly string[]>> = {
	18: range(0x2460, 20), 26: range(0x2488, 20), 27: range(0x2474, 20), 28: range(0x2460, 10), 29: range(0x3220, 10), 30: STEMS, 31: BRANCHES,
};

const JAPANESE = '〇一二三四五六七八九', TAIWANESE = '○一二三四五六七八九', KOREAN = '영일이삼사오육칠팔구';
const digits = (n: number, set: string | number) => String(n).replaceAll(/\d/gu, (d) => (typeof set === 'number' ? String.fromCharCode(set + Number(d)) : set[Number(d)]!));

/** How a language counts with words for ten, a hundred, a thousand and ten thousand. */
interface Counting {
	readonly digits: string;
	readonly units: string;
	/** Units that a one stands before, as a bit each from ten on. */
	readonly ones: number;
	/** A gap between digits is filled with the zero. */
	readonly gaps: boolean;
	/** 10 to 19 begin with the word for ten. */
	readonly teens: boolean;
}
const COUNTING: Readonly<Record<number, Counting>> = {
	11: { digits: JAPANESE, units: '十百千万', ones: 8, gaps: false, teens: true },
	16: { digits: '〇壱弐参四伍六七八九', units: '拾百阡萬', ones: 15, gaps: false, teens: false },
	34: { digits: '零壹貳參肆伍陸柒捌玖', units: '拾佰仟萬', ones: 15, gaps: true, teens: false },
	35: { digits: '零一二三四五六七八九', units: '十百千萬', ones: 15, gaps: true, teens: true },
	38: { digits: '零壹贰叁肆伍陆柒捌玖', units: '拾佰仟萬', ones: 15, gaps: true, teens: false },
	39: { digits: JAPANESE, units: '十百千万', ones: 15, gaps: true, teens: true },
	42: { digits: KOREAN, units: '십백천만', ones: 0, gaps: false, teens: true },
};
function counted(n: number, c: Counting): string {
	if (n === 0) return c.digits[0]!;
	if (n < 20 && n > 9 && c.teens) return c.units[0]! + (n % 10 ? c.digits[n % 10]! : '');
	let out = '', gap = false;
	for (let at = 4; at >= 0; at--) {
		const digit = Math.floor(n / 10 ** at) % 10;
		if (digit === 0) { gap = out !== ''; continue; }
		if (gap && c.gaps) out += c.digits[0]!;
		gap = false;
		if (at === 0 || digit !== 1 || c.ones & (1 << (at - 1)) || (at === 3 && n > 9999)) out += c.digits[digit]!;
		if (at > 0) out += c.units[at - 1]!;
	}
	return out;
}

const NATIVE_KOREAN = ['', '하나', '둘', '셋', '넷', '다섯', '여섯', '일곱', '여덟', '아홉'];
const NATIVE_TENS = ['', '열', '스물', '서른', '마흔', '쉰', '예순', '일흔', '여든', '아흔'];

/** Hebrew letters as numbers, with 15 and 16 written as 9 + 6 and 9 + 7. */
function hebrewNumber(n: number): string {
	const tail = n % 100 === 15 ? 'טו' : n % 100 === 16 ? 'טז' : ['', ...'יכלמנסעפצ'][Math.floor(n / 10) % 10]! + ['', ...'אבגדהוזחט'][n % 10]!;
	return ['', 'ק', 'ר', 'ש'][Math.floor(n / 100)]! + tail;
}
const HEBREW = [...'אבגדהוזחטיכלמנסעפצקרשת'];

const HINDI = ('शून्य|एक|दो|तीन|चार|पाँच|छः|सात|आठ|नौ|दस|ग्यारह|बारह|तेरह|चौदह|पंद्रह|सोलह|सत्रह|अठ्ठारह|उन्नीस|बीस|इक्कीस|बाईस|तेईस|चौबीस|पच्चीस|छब्बीस|सत्ताईस|अठ्ठाईस|उन्तीस|तीस|इक्तीस|बत्तीस|'
	+ 'तैंतीस|चौंतीस|पैंतीस|छतीस|सैंतीस|अड़तीस|उन्तालीस|चालीस|इक्तालीस|बयालीस|तैतालीस|चवालीस|पैंतालीस|छियालीस|सत्तालीस|अ\u095cतालीस|उन्चास|पचास|इकावन|बावन|तिरपन|चौवन|पचपन|छप्पन|सत्तावन|अठ्ठावन|उनसठ|साठ|इकसठ|बासठ|'
	+ 'तिरसठ|चौंसठ|पैंसठ|छियासठ|स\u095cसठ|अ\u095cसठ|उनहत्तर|सत्तर|एकहत्तर|बहत्तर|तिहत्तर|चौहत्तर|पछत्तर|छिहत्तर|सतहत्तर|अठहत्तर|उन्नासी|अस्सी|इक्यासी|बयासी|तिरासी|चौरासी|पचासी|छियासी|सत्तासी|अठ्ठासी|नवासी|नब्बे|'
	+ 'इक्यानवे|बानवे|तिरानवे|चौरानवे|पछानवे|छ्यानवे|सत्तानवे|अठ्ठानवे|निन्यानवे').split('|');
function hindiWords(n: number): string {
	if (n < 100) return HINDI[n]!;
	const [unit, word] = n < 1000 ? [100, 'सौ'] : [1000, 'हजार'];
	return `${HINDI[Math.floor(n / unit!)]} ${word}${n % unit! ? ` ${hindiWords(n % unit!)}` : ''}`;
}

const THAI = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
const THAI_UNITS = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น'];
function thaiWords(n: number): string {
	if (n < 10) return THAI[n]!;
	let out = '';
	for (let at = 4; at > 0; at--) {
		const digit = Math.floor(n / 10 ** at) % 10;
		if (digit) out += (at > 1 ? THAI[digit]! : ['', '', 'ยี่'][digit] ?? THAI[digit]!) + THAI_UNITS[at]!;
	}
	return out + (n % 10 === 1 ? 'เอ็ด' : n % 10 ? THAI[n % 10]! : '');
}

/** With the tone marks as characters of their own, as Word has them. */
const VIETNAMESE = ['không', 'mô\u0323t', 'hai', 'ba', 'bô\u0301n', 'năm', 'sa\u0301u', 'ba\u0309y', 'ta\u0301m', 'chi\u0301n'];
function vietnameseWords(n: number): string {
	if (n < 10) return VIETNAMESE[n]!;
	if (n === 1000) return `${VIETNAMESE[1]!} nga\u0300n`;
	const tens = Math.floor(n / 10) % 10, one = n % 10;
	const words = n > 99 ? [VIETNAMESE[Math.floor(n / 100)]!, 'trăm'] : [];
	if (tens) words.push(...(tens > 1 ? [VIETNAMESE[tens]!, 'mươi'] : ['mươ\u0300i']));
	else if (one) words.push('le\u0309');
	if (one) words.push(one === 1 && tens > 1 ? 'mô\u0301t' : one === 5 && tens ? 'lăm' : VIETNAMESE[one]!);
	return words.join(' ');
}

/** Letters repeated once more each time round. */
function repeated(n: number, { letters, period }: Letters): string {
	const at = (n - 1) % period;
	return letters[at % letters.length]!.repeat(Math.floor(at / letters.length) + 1);
}
/** What a format shows after the largest number it can write: it starts again at one. */
const wrap = (n: number, period: number) => (n > 0 ? ((n - 1) % period) + 1 : n);

const TURKISH = 0x1f;
/** Formats without a zero show a space for it, the Hebrew and Arabic ones and the marks nothing. */
const SPACE_FOR_ZERO = new Set([1, 2, 3, 4, 49, 50, 53, 58, 59]);
const NOTHING_FOR_ZERO = new Set([9, 45, 46, 47, 48]);
/**
 * A list number in one of the formats of MSONFC, or undefined for a value that is not one of them.
 * `language` is that of the paragraph mark, for ordinals and numbers in words.
 */
export function levelNumber(n: number, format: number, language = 0x409): string | undefined {
	if (n < 0 || n > 0xffff) return n < 0 ? '' : undefined;
	if (n === 0 && SPACE_FOR_ZERO.has(format)) return ' ';
	if (n === 0 && NOTHING_FOR_ZERO.has(format)) return '';
	const cycle = CYCLES[format], first = FIRST[format], counting = COUNTING[format];
	if (cycle) return n ? cycle[(n - 1) % cycle.length] : '0';
	if (first) return first[n - 1] ?? String(n);
	if (counting) return counted(n, counting);
	switch (format) {
		case 0: case 15: case 40: return String(n);
		case 1: return roman(n);
		case 2: return roman(n).toLowerCase();
		case 3: return repeated(n, LATIN);
		case 4: return repeated(n, LATIN).toLowerCase();
		case 5: return ordinal(n, language);
		case 6: case 7: {
			const words = numberWords(n, format === 7, language);
			return ((language & 0x3ff) === TURKISH ? words[0]!.toLocaleUpperCase('tr') : words[0]!.toUpperCase()) + words.slice(1);
		}
		case 8: return n.toString(16).toUpperCase();
		case 9: return repeated(n, DAGGERS);
		case 10: return digits(n, JAPANESE);
		case 14: case 19: return digits(n, 0xff10);
		case 17: return n > 9999 ? '' : digits(n, JAPANESE);
		case 22: return String(n).padStart(2, '0');
		case 33: case 37: return n < 100 && n > 9 ? counted(n, COUNTING[35]!) : digits(n, TAIWANESE);
		case 36: return digits(n, TAIWANESE);
		case 41: return digits(n, KOREAN);
		case 43: return n === 0 ? '0' : n > 99 ? counted(n, COUNTING[42]!) : NATIVE_TENS[Math.floor(n / 10)]! + NATIVE_KOREAN[n % 10]!;
		case 44: return n ? digits(n, '零一二三四五六七八九') : '\uf9b2';
		case 45: return hebrewNumber(wrap(n, 392));
		case 46: return repeated(n, ARABIC_LETTERS);
		case 47: { const at = wrap(n, 392) - 1; return `\u200f${HEBREW.at(-1)!.repeat(Math.floor(at / 22))}${HEBREW[at % 22]!}`; }
		case 48: return repeated(n, ARABIC_ABJAD);
		case 49: return repeated(n, HINDI_CONSONANTS);
		case 50: return repeated(n, HINDI_VOWELS);
		case 51: return digits(n, 0x966);
		case 52: return hindiWords(wrap(n, 9999));
		case 53: return repeated(n, THAI_LETTERS);
		case 54: return digits(n, 0xe50);
		case 55: return thaiWords(n);
		case 56: return vietnameseWords(wrap(n, 1000));
		case 57: return `- ${n} -`;
		case 58: return repeated(n, RUSSIAN).toLowerCase();
		case 59: return repeated(n, RUSSIAN);
		default: return undefined;
	}
}
