/**
 * Widths of texts in Aptos, the font of new presentations: the advances of its
 * letters, and how much closer pairs of them stand. PowerPoint moves the pairs
 * in texts of more than 12 points.
 *
 * @module ppt/diagram/word-width
 */

import { textWidth } from '../../chart-picture/emf-canvas.js';

/** Parts of the font size that the numbers below count. */
const UNITS = 2048;
/** Advances of the signs from the blank to the tilde, three digits to the base of 36 each. */
const ADVANCES = '0bk0go0l10uk0ue1b010l0bz0go0go0q00ue0g90jd0g90jb0ue0ue0ue0ue0ue0ue0ue0ue0ue0ue0g90g90ue0ue0ue0sj1ew0xj0yd13e1310vn0tu14b1480et0iu0wc0sf18y14615o0wu15o0yh0w70r812r0xb1er0vg0up0tc0gr0jb0gr0ue0q60ve0u80vx0tv0vw0tz0h50rk0vd0dl0dl0rp0et1cj0vd0ve0vx0vw0j10rn0ie0vs0pq1500p60pq0ox0gr0fd0gr0ue';
/** First signs, then second signs, each with their distance. */
const PAIRS = `
" ,. -246 A -123 g -87 J -61 s -46 cdeoq -25
& Y -128 T -97 V -82 W -77
' ,. -246 A -123 g -87 J -61 s -46 cdeo -25
( a -5 g 20
* ,. -246 AJ -123 g -97 s -56 a -41 u -36 deo -25 T 25 t 35 VW 41 fvw 46
, "'* -246 Y -236 V -195 T -169 vy -149 w -118 W -107 t -87 d -62 S -31 s -28 A -2
- 1 -154 T -113 VY -102 7 -77 X -41 W -27 S 5 Z 20
. "'* -246 Y -236 V -195 T -169 vy -149 w -118 W -107 t -87 CGOQ -77 cdeo -62 u -56 U -51 f -49 S -31 s -28 A -2
/ a -135 g -125 cdeoq -123 A -95 J -92 su -87 S -61 x -43 t -36 f -25 mnprvwy -20 CGO -15
A "'* -123 Y -109 ? -107 T -94 V -77 CGOQ\\ -41 U -33 W -30 vwy -20 St -2 X 12 x 20 s 28 z 36 ,.g 39 J 41
B Y -87 T -80 X -61 V -53 ,. -46 "' -39 W -36 A -23 y -20 J -15 Z 15
C ,. -62 Y -46 T -39 J -31 V -20 "' -15 AZ -12 CGOQ -10 - 10 W 15
DO ,. -77 T -56 J -51 Y -46 X -43 A -41 VZ -25 / -15 x -5 a -2 W 8
E CGOQ -20 JV -15 Y -5 auvwy 5
F ,. -231 /J -92 A -67 ij -31 s -28 eo -26 a -25 r -18 CGOQu -10 V 2 T 12
G T -56 Y -46 X -43 V -36 A -31 W -7
J ,. -56 A -33 J -31 / -5 a 8
K -CGOQ -77 u -59 U -53 ? -41 deo -38 s -31 T -28 Y -26 vwy -25 S -23 VW -18 a -12 f -10 mnr -8 J 28
L * -195 Y -154 ? -144 V -126 T -125 \\ -102 W -89 "' -82 U -62 vwy -58 CGOQ -56 u 2 eo 5 - 10 J 20 Aa 25
M vy 5
P ,. -282 / -157 J -110 g -108 A -102 X -99 eo -77 - -72 a -69 u -62 s -59 Y -43 T -34 Z -31 j -28 Vr -20 t -3 W -2 vy 2
Q ,. -77 T -56 J -51 Y -46 A -41 V -25 a -2
R Y -43 T -39 CGOQ -25 A -8 JVt -2 u 2 W 8 a 12 Z 46
S T -39 Y -38 ,. -31 / -25 X -23 V -12 W -5 A -2 vwy 5 f 8
T ,. -169 cdeoq -164 a -154 g -121 - -113 s -102 A -94 mnpr -92 / -87 :; -82 & -77 uvwy -72 z -61 CGOQ -56 J -46 f -44 S -34 ? 5 W 31
U ,. -51 A -33 J -28 / -25 X -20 as -2
V ,. -226 a -105 J -103 - -102 / -97 cdeoq -87 :;A -77 s -74 & -72 u -63 f -49 CGO -41 z -38 npr -36 y -33 S -31 Xt -8 ) 36
W ,. -123 a -85 ceo -51 J -46 :; -41 / -36 s -35 A -30 - -27 u -25 npr -12 CGO -7 S -5 y -2 z 8 T 31
X COQ -43 - -41 u -31 Seo -23 U -20 a -10 V -8 Y 8 A 12 J 20
Y ,. -236 :;g -154 a -148 cdeoq -143 u -133 s -123 A -109 &J -107 - -102 / -97 x -87 v -77 npr -56 CGOQbijk -46 S -38 l -28 t -17 Z -5 X 8 Y 10 ) 36
Z - -26 CGOQ -25 u -15 s -10 Y -5 a -3 vwy -2 p 5
[ g 20
\\ T -82 V -8
a T -159 V -97 \\ -82 ? -41 t -18 vwy -2
bp T -164 V -84 \\ -82 ,. -62 z -31 "' -25 vwy -20
c \\ -82 ,. -62 "' -25 z -20 a -12 vy -5
e T -162 V\\ -82 ? -66 ,. -62 x -31 z -28 "' -25 vwy -2
f ,. -82 a -39 g -31 cdeoqs -26 - -15 z -10 t 12 vwy 31 ) 41 "' 64 * 82
g acdeo -15 )y} 20 j 51
h T -103 \\ -82
k cdeoq -49 su -28 g -26 a -23 t -13 vwy -3 z 2
mn T -103 ? -41 vwy -10
o T -164 V -84 \\ -82 ? -66 ,. -62 x -33 z -31 "' -25 vwy -20
r ,. -164 - -86 a -61 g -36 cdeoq -28 z -23 s -20 f 2 vwy 31 ? 36
s \\ -82 "' -46 ? -41 ,. -28 vwy -25 z -23 t -12
t - -15 cdeoq -10 as -8 g 5
v ,. -149 cdeo -20 g -15 sz -12 a -7 t 10 v 41
w ,. -118 cdeo -20 g -15 sz -12 a -7 t 10 v 41
x - -36 cdeoqs -33 au -12 y 20
y ,. -149 cdeoq -20 g -15 s -12 a -7
z cdeoq -31 s -23 vwy -12 a -10 g -5
{ a -5
`;
/** Size in points above which pairs are moved. */
const LEAST = 12;
let table: Map<string, number> | undefined;
function pairs(): Map<string, number> {
	if (table) return table;
	table = new Map();
	for (const line of PAIRS.trim().split('\n')) {
		const [first = '', ...rest] = line.split(' ');
		for (let i = 0; i + 1 < rest.length; i += 2) for (const a of first) for (const b of rest[i]!) table.set(a + b, Number(rest[i + 1]));
	}
	return table;
}
/** Width of a text on one line, in points. */
export function wordWidth(text: string, size: number, bold: boolean, face: string): number {
	if (bold || face.toLowerCase() !== 'aptos' || /[^ -~]/.test(text)) return textWidth(text, size, bold, face);
	const known = pairs();
	let sum = 0;
	for (let i = 0; i < text.length; i++) {
		const at = (text.charCodeAt(i) - 32) * 3;
		sum += Number.parseInt(ADVANCES.slice(at, at + 3), 36);
		if (i && size > LEAST) sum += known.get(text[i - 1]! + text[i]!) ?? 0;
	}
	return (sum * size) / UNITS;
}
