/**
 * Chinese characters in an index: how many strokes one has, and how Koreans
 * read it. Both come from the collations of Unicode's CLDR in `Intl.Collator`,
 * which agree with Word 16 except for the characters listed here.
 *
 * @module doc-index-han
 */

/** Characters that Word puts elsewhere than CLDR in the traditional order, found by sorting all 20,902 with both. */
const ELSEWHERE = new Set(
	'亟佤倏倕初勗勸卄厜唷唾啟啷噓噙垂埏埵堉墨妍娷嬴導尕尹岍巡彪徹慈捶揅搜撝撤斲旒曚最朡极梳棄棰橀泵淯漓澀澈牬犧獒珫瓩疏疺睡硫碡窱竊竟章笄箠篠統綞肅育腄舉萬蒸蘤虒虪蝆蠁視諈豷趼轍邃醯釉鉼銃錘錥鎀鎏鎥響飀骴鬮鷺麍黐鼇龐' +
	'丬丽乡乢亐倻僲僷凾剰労勆勶匓匔匶厩唛啫営噕嚺囘圏埪壡壳夓夣夨娄娽宐将尩屡崜嶾巎巗巸幐弬徤总怼悫愼憈憻执扸掲搱撁擧斱旊晩曺曻朑朥棛榊榘様槣樃橴欌欤氲氽沗涙涶溁滚潆濖濵焔煕煺熦犟猪獁獣瑬畠畨畳疡眞睁瞮秃穐穳簕籖糀糡緐繦繱纶耉肃腘膤膥臖艹艺节芈芗苆苇苈苋苌苍苎苏茏茐茑茓茔茕荙荚荛荜荝荞荟荠荡荢荣荤荥荦荧荨荩荪荫荬荭荮药莭莱莲莳莴莵莶莸莺莼萙萚萜萝萞萠萡萢萤营萦萧萨蒅蒇蒉蒋蒌蓙蓜蓝蓟蓠蓡蓢蓣蓥蓦蔶蔷蔹蔺蔼蕲蕳蕴薭薮藓藵蘒蘔蘷虅蚈蜟蜫蠴袯裢视觹觽贁赜赝踺蹮辉迬逳邉邎郒鋶鍈镸镹镾陚霡鞰韼顼飖飤餎餏饂饆駵鬇鬝鬭鮣鮺鯍鯎鯻鰠鱪鱰鲾鵤鶍鷠麞黄黙鼡齢龞' +
	// Word counts other strokes.
	'丗攷笻嗧銬薦齾刉莚兡糎銹鐼兛耄徻螤舋兙兝兞筇兣磿嚨瀪');

export const HAN = /\p{Script=Han}/u;

/** Characters of a code page with two bytes each; empty where the runtime does not have it. */
function charactersOf(label: string, first: number, last: number, gap?: readonly [from: number, to: number]): ReadonlySet<string> {
	const out = new Set<string>();
	try {
		const decoder = new TextDecoder(label), pair = new Uint8Array(2);
		for (let lead = first; lead <= last; lead++) for (let trail = 0x40; trail < 0xff; trail++) {
			const code = lead * 256 + trail;
			if (gap && code >= gap[0] && code <= gap[1]) continue;
			pair[0] = lead;
			pair[1] = trail;
			const text = decoder.decode(pair);
			if (text.length === 1 && HAN.test(text)) out.add(text);
		}
	} catch { /* Then no character counts as known. */ }
	return out;
}

const once = <T>(make: () => T): (() => T) => { let made: { value: T } | undefined; return () => (made ??= { value: make() }).value; };
// Windows leaves a gap that decoders fill with characters of Hong Kong.
const big5 = once(() => charactersOf('big5', 0xa4, 0xf9, [0xc6a1, 0xc8fe]));
const wansung = once(() => charactersOf('euc-kr', 0xca, 0xfd));
const strokeOrder = once(() => new Intl.Collator('zh-TW-u-co-stroke'));
const koreanOrder = once(() => new Intl.Collator('ko-KR'));

/** How many of `count` steps lie before a character. */
function before(count: number, step: (n: number) => string, c: string, order: Intl.Collator): number {
	let from = 0, to = count;
	while (from < to) {
		const middle = (from + to) >> 1;
		if (order.compare(step(middle), c) <= 0) from = middle + 1;
		else to = middle;
	}
	return from;
}

/** CLDR marks where the characters of each number of strokes begin. */
const strokeLabel = (n: number) => `\ufdd0${String.fromCharCode(0x2801 + n)}`;
const DIGITS = '\u3007一二三四五六七八九';

/** Whether Word's place of all characters of an entry in the traditional order is known. */
export const knowsStrokes = (entry: string): boolean => ![...entry].some((c) => ELSEWHERE.has(c));

/** Traditional heading: the number of strokes, or "symbols" for a character that Big5 does not have. */
export function strokeHeading(c: string): string | undefined {
	if (!big5().has(c)) return big5().size ? '符號' : undefined;
	const n = before(63, strokeLabel, c, strokeOrder());
	// Without the collation of CLDR a character stands before all labels or behind them.
	if (n < 1 || n > 62) return undefined;
	return `${n < 20 ? '' : DIGITS[Math.floor(n / 10)]!}${n < 10 ? '' : '十'}${n % 10 ? DIGITS[n % 10]! : ''}劃`;
}

/** Whether Korean has a reading for all Chinese characters of an entry in its own code page. Word knows more, and has another reading for 坍. */
export const knowsReadings = (entry: string): boolean => ![...entry].some((c) => HAN.test(c) && (c === '坍' || !wansung().has(c)));

/** The syllable in Hangul as which a Chinese character is read. */
export function koreanReading(c: string): string | undefined {
	const n = wansung().has(c) ? before(11172, (i) => String.fromCharCode(0xac00 + i), c, koreanOrder()) : 0;
	return n ? String.fromCharCode(0xabff + n) : undefined;
}
