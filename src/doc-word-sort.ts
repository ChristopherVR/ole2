/**
 * The order in which Word keeps the names and values of smart tags. Word looks
 * them up in that order, without regard to case, and drops all smart tags of a
 * document when a string is out of place. It is the "word sort" of Windows:
 * letters first by themselves, then by their accents, and last by hyphens and
 * apostrophes. Compared with Windows for the characters below only. Windows
 * set to Chinese, Japanese or Korean has another order for Chinese characters.
 *
 * @module doc-word-sort
 */

/** Characters in their order; those in one group differ like accents. */
const BASE = [
	...' !"#$%&()*,、.。/:;?@[\\]^_`{|}~¡¦¿‘’‚“”„′‹›〈〉《£》¥「」『』【₩】〔€〕〖〗₪₹+<=>±«»×÷∂∆∏∑√∫≈≤≥→←§©¬®°µ¶・…〒☆★♠♣♥♦✓†‡•', '0', '1', '2', '3', '4', '5', '6', '7', '8', '9', ...'abcdefghijklmn№opqrst™uvwxyz',
	...'αβγδεζηθικλμνξοπρστυφχψω', ...'абвгґҕдђеәєжҗзѕиіјкқлљмнңҥһњоөпрстћуүұфхҳцчџшщъыьэюя',
	...'աբգդեևզէըթժիլխծկհձղճմյնշոչպջռսվտրցւփքօֆ', ...'აბგდევზჱთიკლმნჲოპჟრსტუჳფქღყშჩცძწჭხჴჯჰჵ',
];
const RANK = new Map(BASE.map((c, i) => [c, i + 1]));
/** Weights of combining marks; those of several marks on one letter add up. */
const MARKS: ReadonlyMap<string, number> = new Map([
	[0x301, 12], [0x300, 13], [0x307, 14], [0x302, 16], [0x308, 17], [0x30c, 18], [0x306, 19], [0x304, 21], [0x303, 23], [0x30a, 24], [0x328, 25], [0x327, 26], [0x30b, 27],
	[0x309, 63], [0x30f, 66], [0x311, 68], [0x31b, 78], [0x323, 86], [0x324, 87], [0x325, 88], [0x326, 89], [0x32d, 94], [0x32e, 95], [0x330, 97], [0x331, 98],
	[0xe48, 3], [0xe49, 4], [0xe4a, 5], [0xe4b, 6], [0xe4d, 7], [0xe47, 8], [0xe4c, 9],
	[0x655, 212], [0x654, 213], [0x653, 215],
].map(([mark, weight]) => [String.fromCharCode(mark!), weight!]));
/** Letters that sort as others, or as others with a mark of a weight. */
const LIKE: Readonly<Record<string, string>> = { ß: 'ss', æ: 'ae', œ: 'oe', ς: 'σ', ך: 'כ', ם: 'מ', ן: 'נ', ף: 'פ', ץ: 'צ' };
const MARKED: Readonly<Record<string, readonly [base: string, weight: number]>> = { ø: ['o', 31], đ: ['d', 28], ł: ['l', 29], ħ: ['h', 28], ғ: ['г', 24], ҙ: ['з', 24], ҫ: ['с', 24], ə: ['e', 124] };
const LIGHT = "'-–—";

/** Signs as wide as a Chinese character; they sort as the narrow ones, but after them. */
const WIDE = new Map([['　', ' '], ...[...'、。「」・'].map((c) => [c, c] as const)]);
/** Places after all letters above, in the order of Windows. */
const [KANA, AFTER_KANA, HANGUL, HAN, HAN_A] = [1000, 1200, 2000, 20_000, 60_000];
/** Hebrew, Arabic, the scripts of India, a line each, and Thai. */
const SCRIPTS =
	'אבגדהוזחטיכלמנסעפצקרשתءابةتثجحخدذرزسشصضطظعغفقكلمنهوىي' +
	'ँंःॽऽअॲऄआइईउऊऋॠऌॡऍऎएऐऑऒओऔकखगघॻङचछजॹॼझञटठडढणतथदधॾनपफबभॿमयॺरलळवशषसहािीुूृॄॢॣॅॕॆेॎैॉॊोौ्' +
	'ঁংঃঽঅআইঈউঊঋৠঌৡএঐওঔকখগঘঙচছজঝঞটঠডঢণতথদধনপফবভমযৰলৱশষসহািীেৈোৌ্ৗ' +
	'ਃੴੳਉਊਓਅਆਐਔੲਇਈਏਸਹੑਕਖਗਘਙਚਛਜਝਞਟਠਡਢਣਤਥਦਧਨਪਫਬਭਮਯੵਰਲਵੜਾਿੀੁੂੇੈੋੌ੍' +
	'ૐઁંઃઽઅઆઇઈઉઊઋઌઍએઐઑઓઔકખગઘઙચછજઝઞટઠડઢણતથદધનપફબભમયરલવશષસહળાિીુૂૃૢૅેૈૉોૌ્' +
	'ௐௗஂஃஅஆஇஈஉஊஎஏஐஒஓஔகஙசஞடணதநபமயரலவழளறனஜஸஶஷஹாிீுூெேைொோௌ்' +
	'ఁంఃఽఅఆఇఈఉఊఋౠఌౡఎఏఐఒఓఔకఖగఘఙచౘఛజౙఝఞటఠడఢణతథదధనపఫబభమయరఱలళవశషసహాిీుూృౄౢౣెేైొోౌ్' +
	'ಂಃಽಅಆಇಈಉಊಋೠಌೡಎಏಐಒಓಔಕಖಗಘಙಚಛಜಝಞಟಠಡಢಣತಥದಧನಪಫಬಭಮಯರಲವಶಷಸಱಹಳೞಾಿೀುೂೃೄೢೣೆೇೈೊೋೌ್' +
	'เแโใไกขฃคฅฆงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรฤลฦวศษสหฬอฮฯะัาำิีึืฺุูๅๆ๎๏๚๛';
for (const [i, c] of [...SCRIPTS].entries()) RANK.set(c, AFTER_KANA + i);
/** Accents of voiced kana, before those of Latin letters. */
const VOICED = 0.5, HALF_VOICED = 0.6;
/** Rows of eight, so that the remainder is the vowel. */
const PLAIN = new Map<string, number>([
	...['あいうえお', 'かきくけこ', 'さしすせそ', 'たちつてと', 'なにぬねの', 'はひふへほ', 'まみむめも', 'や ゆ よ', 'らりるれろ', 'わゐ ゑを']
		.flatMap((row, r) => [...row].map((c, i) => [c, r * 8 + i] as const)).filter(([c]) => c !== ' '),
	['ん', 126],
]);
const SMALL: Readonly<Record<string, string>> = { ぁ: 'あ', ぃ: 'い', ぅ: 'う', ぇ: 'え', ぉ: 'お', っ: 'つ', ゃ: 'や', ゅ: 'ゆ', ょ: 'よ', ゎ: 'わ', ゕ: 'か', ゖ: 'け' };

/** How a kana is written: small, a sign for a long vowel, hiragana or katakana, narrow or wide. */
type Kana = [size: number, long: number, script: number, width: number];

interface Key { base: number[]; accents: number[]; width: number[]; kana: Kana[]; light: number[] }

/** Place and look of a kana, or undefined for another character. */
function kana(c: string): { base: number; accent: number; kana: Kana } | undefined {
	const narrow = c >= '\uff66' && c <= '\uff9d', full = narrow ? c.normalize('NFKC') : c;
	const katakana = full >= '\u30a1' && full <= '\u30f6';
	const [letter, mark] = (katakana ? String.fromCharCode(full.charCodeAt(0) - 0x60) : full).normalize('NFD');
	const large = SMALL[letter!], base = PLAIN.get(large ?? letter!);
	if (base === undefined) return undefined;
	return { base, accent: mark === '\u3099' ? VOICED : mark === '\u309a' ? HALF_VOICED : 0, kana: [large ? 0 : 1, 0, katakana ? 0 : 1, narrow ? 0 : 1] };
}

/** Place of a syllable of Hangul or a Chinese character. */
function other(c: string): number | undefined {
	const code = c.codePointAt(0)!;
	if (code >= 0xac00 && code <= 0xd7a3) return HANGUL + code - 0xac00;
	if (code >= 0x4e00 && code <= 0x9fa5) return HAN + code - 0x4e00;
	return code >= 0x3400 && code <= 0x4db5 ? HAN_A + code - 0x3400 : undefined;
}

/** The parts of a string to compare, or undefined with a character whose place is not known. */
function key(text: string): Key | undefined {
	// Composing would hide characters that Windows gives places of their own.
	if (/[\u1100-\u11ff\uf900-\ufaff]/u.test(text)) return undefined;
	const out: Key = { base: [], accents: [], width: [], kana: [], light: [] };
	let after = false as boolean;
	const add = (base: number, accent = 0, width = 0) => {
		out.base.push(base);
		out.accents.push(accent);
		out.width.push(width);
	};
	for (const sign of text.normalize('NFC').toLowerCase()) {
		const wide = sign >= '\uff01' && sign <= '\uff5e' && sign !== '＇' && sign !== '－' && !'￣＾｀'.includes(sign);
		const c = wide ? String.fromCharCode(sign.charCodeAt(0) - 0xfee0) : sign;
		const syllable = kana(c), previous = out.kana.at(-1), afterKana: boolean = after;
		after = !!syllable || (afterKana && 'ーｰﾞﾟ'.includes(c));
		if (syllable) {
			add(KANA + syllable.base, syllable.accent);
			out.kana.push(syllable.kana);
			continue;
		}
		if (c === 'ー' || c === 'ｰ') {
			// The sign for a long vowel sorts as the vowel before it, in the same script.
			if (!afterKana || !previous) return undefined;
			const base = out.base.at(-1)! - KANA;
			add(KANA + (base === 126 ? base : base % 8));
			out.kana.push([previous[0], 1, previous[2], c === 'ｰ' ? 0 : 1]);
			continue;
		}
		if (c === 'ﾞ' || c === 'ﾟ') {
			if (!afterKana || previous![1] || out.accents.at(-1) !== 0) return undefined;
			out.accents[out.accents.length - 1] = c === 'ﾞ' ? VOICED : HALF_VOICED;
			continue;
		}
		const place = other(c);
		if (place !== undefined) {
			add(place);
			continue;
		}
		const light = LIGHT.indexOf(c);
		if (light >= 0) {
			// The later a hyphen, the earlier the string.
			out.light.push(-out.base.length, light);
			continue;
		}
		const marked = MARKED[c];
		if (marked) {
			add(RANK.get(marked[0])!, marked[1]);
			continue;
		}
		for (const x of LIKE[c] ?? (RANK.has(c) ? c : c.normalize('NFD'))) {
			const weight = MARKS.get(x);
			if (weight !== undefined) {
				if (!out.accents.length) return undefined;
				out.accents[out.accents.length - 1]! += weight;
				continue;
			}
			const rank = RANK.get(WIDE.get(x) ?? x);
			if (rank === undefined) return undefined;
			add(rank, 0, wide || WIDE.has(x) ? 1 : 0);
		}
	}
	return out;
}

function lists(a: readonly number[], b: readonly number[]): number {
	for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== b[i]) return a[i]! - b[i]!;
	return a.length - b.length;
}

/** Negative, zero or positive as `a` sorts before, with or after `b`; undefined when that is not known. */
export function compareWords(a: string, b: string): number | undefined {
	const x = key(a), y = key(b);
	if (!x || !y) return undefined;
	const signs = (i: number) => lists(x.kana.map((k) => k[i]!), y.kana.map((k) => k[i]!));
	return lists(x.base, y.base) || lists(x.accents, y.accents) || lists(x.width, y.width) || signs(0) || signs(1) || signs(2) || signs(3) || lists(x.light, y.light);
}
