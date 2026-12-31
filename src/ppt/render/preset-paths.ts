/**
 * Outlines of further preset shapes of DrawingML (ECMA-376 part 1, 20.1.9.18) in a
 * short form of the guides and paths that a shape can also state itself.
 *
 * `guides | path | path ...`. A guide is `name=value`, which an adjustment of that
 * name replaces, or `name=formula x y z`. A path starts with its grid, if it has one
 * of its own (`21600x21600`), and with flags: `-` has no area, `!` no border, `+` and
 * `++` are lighter, `~` and `~~` darker. Steps are M, L, C, Q, A and Z.
 *
 * @module ppt/render/preset-paths
 */

import { element, type XmlElement } from '../ooxml/xml.js';
import { customOutline } from './custom-outline.js';
import type { Outline } from './outlines.js';

const RECT = 'M l t L r t L r b L l b Z';
const ELLIPSE = 'M l vc A wd2 hd2 cd2 21600000 Z';
/** A line that leads away from a rectangle in one to three parts. */
function callout(standard: readonly number[], accent: boolean, border: boolean): string {
	const guides = standard.map((value, i) => `adj${i + 1}=${value};p${i + 1}=*/ ${i % 2 ? 'w' : 'h'} adj${i + 1} 100000`).join(';');
	const line = Array.from({ length: standard.length / 2 }, (_, i) => `${i ? 'L' : 'M'} p${i * 2 + 2} p${i * 2 + 1}`).join(' ');
	return `${guides}|${border ? '' : '! '}${RECT}${accent ? '|- M p2 t L p2 b' : ''}|- ${line}`;
}
const CALLOUTS = [
	[18750, -8333, 112500, -38333],
	[18750, -8333, 18750, -16667, 112500, -46667],
	[18750, -8333, 18750, -16667, 100000, -16667, 112963, -8333],
] as const;
const callouts = Object.fromEntries(
	CALLOUTS.flatMap((standard, i) =>
		([['callout', false, false], ['accentCallout', true, false], ['borderCallout', false, true], ['accentBorderCallout', true, true]] as const).map(([name, accent, border]) => [`${name}${i + 1}`, callout(standard, accent, border)]),
	),
);
const AXES: Readonly<Record<string, string>> = { w: 'h', h: 'w', l: 't', t: 'l', r: 'b', b: 'r', hc: 'vc', vc: 'hc', wd2: 'hd2', hd2: 'wd2' };
const ANGLES: Readonly<Record<string, string>> = { '0': 'cd4', cd4: '0', cd2: '3cd4', '3cd4': 'cd2' };
const SWEEPS: Readonly<Record<string, string>> = { cd4: '-5400000', cd2: '-10800000', '3cd4': '-16200000', '-5400000': 'cd4', '-10800000': 'cd2' };
/** The same shape with its axes changed over. */
function turn(text: string): string {
	const [guides = '', ...paths] = text.split('|');
	const word = (item: string): string => AXES[item] ?? item;
	const path = (source: string): string => {
		const words = source.split(' ');
		for (let i = 0; i < words.length; i++) {
			if (words[i] === 'A') words.splice(i + 1, 4, word(words[i + 2]!), word(words[i + 1]!), ANGLES[words[i + 3]!]!, SWEEPS[words[i + 4]!]!);
			else if (words[i] === 'M' || words[i] === 'L') words.splice(i + 1, 2, word(words[i + 2]!), word(words[i + 1]!));
		}
		return words.join(' ');
	};
	return [guides.replace(/[^\s;=]+/g, word), ...paths.map(path)].join('|');
}

const SCROLL =
	'adj=12500;a=pin 0 adj 25000;c=*/ ss a 100000;c2=*/ c 1 2;c4=*/ c 1 4;x3=+- c c2 0;x4=+- c c 0;x6=+- r 0 c;x7=+- r 0 c2;y3=+- b 0 c;y4=+- b 0 c2' +
	'|! M c2 b A c2 c2 cd4 -5400000 L c2 y4 A c4 c4 cd4 -10800000 L c y3 L c c2 A c2 c2 cd2 cd4 L x7 t A c2 c2 3cd4 cd2 L x6 c L x6 y4 A c2 c2 0 cd4 Z M x4 c2 A c2 c2 0 cd4 A c4 c4 cd4 cd2 Z' +
	'|~ ! M x4 c2 A c2 c2 0 cd4 A c4 c4 cd4 cd2 Z M c y4 A c2 c2 0 3cd4 A c4 c4 3cd4 cd2 Z' +
	'|- M c y3 L c c2 A c2 c2 cd2 cd4 L x7 t A c2 c2 3cd4 cd2 L x6 c L x6 y4 A c2 c2 0 cd4 L c2 b A c2 c2 cd4 cd2 Z M x3 t A c2 c2 3cd4 cd2 A c4 c4 cd4 cd2 L x4 c2 M x6 c L x3 c M c2 y3 A c4 c4 3cd4 cd2 L c y4 M c2 b A c2 c2 cd4 -5400000 L c y3';
const RIBBON =
	'adj1=16667;adj2=50000;a1=pin 0 adj1 33333;a2=pin 25000 adj2 75000;o=*/ w 1 8;q=*/ w 1 32;x10=+- r 0 o;dx=*/ w a2 200000;x2=+- hc 0 dx;x9=+- hc dx 0;x3=+- x2 q 0;x8=+- x9 0 q;x5=+- x2 o 0;x6=+- x9 0 o;x4=+- x5 0 q;x7=+- x6 q 0;hR=*/ h a1 400000;dy=*/ h a1 200000;dz=*/ h a1 100000';
const RIBBON_UP = `${RIBBON};y1=+- b 0 dy;y2=+- b 0 dz;y4=+- t dz 0;y3=+/ y4 b 2;y6=+- b 0 hR;y7=+- y1 0 hR`;
const RIBBON_DOWN = `${RIBBON};y1=+- t dy 0;y2=+- t dz 0;y4=+- b 0 dz;y3=*/ y4 1 2;y6=+- t hR 0;y7=+- y1 hR 0;y5=+- b 0 hR`;
const EDGE_UP = 'M l b L x4 b A q hR cd4 -10800000 L x3 y1 A q hR cd4 cd2 L x8 y2 A q hR 3cd4 cd2 L x7 y1 A q hR 3cd4 -10800000 L r b L x10 y3 L r y4 L x9 y4 L x9 hR A q hR 0 -5400000 L x3 t A q hR 3cd4 -5400000 L x2 y4 L l y4 L o y3 Z';
const EDGE_DOWN = 'M l t L x4 t A q hR 3cd4 cd2 L x3 y1 A q hR 3cd4 -10800000 L x8 y2 A q hR cd4 -10800000 L x7 y1 A q hR cd4 cd2 L r t L x10 y3 L r y4 L x9 y4 L x9 y5 A q hR 0 cd4 L x3 b A q hR cd4 cd4 L x2 y4 L l y4 L o y3 Z';
const FOLDS = 'M x5 y2 L x5 y6 M x6 y6 L x6 y2 M x2 y7 L x2 y4 M x9 y4 L x9 y7';
const ARROW = 'adj1=25000;adj2=25000;adj3=25000;a2=pin 0 adj2 50000;m=*/ a2 2 1;a1=pin 0 adj1 m';
const LEFT_BRACKET = 'M r b A w y1 cd4 cd4 L l y1 A w y1 cd2 cd4';
const RIGHT_BRACKET = 'M l t A w y1 3cd4 cd4 L r y2 A w y1 0 cd4';
const LEFT_BRACE = 'M r b A wd2 y1 cd4 cd4 L hc y4 A wd2 y1 0 -5400000 A wd2 y1 cd4 -5400000 L hc y1 A wd2 y1 cd2 cd4';
const RIGHT_BRACE = 'M l t A wd2 y1 3cd4 cd4 L hc y2 A wd2 y1 cd2 -5400000 A wd2 y1 3cd4 -5400000 L hc y4 A wd2 y1 0 cd4';
const BRACE = 'adj1=8333;adj2=50000;a2=pin 0 adj2 100000;q1=+- 100000 0 a2;q2=min q1 a2;q3=*/ q2 1 2;m=*/ q3 h ss;a1=pin 0 adj1 m;y1=*/ ss a1 100000;y3=*/ h a2 100000';
const BRACES = ['M x2 b A x1 x1 cd4 cd4 L x1 y3 A x1 x1 0 -5400000 A x1 x1 cd4 -5400000 L x1 x1 A x1 x1 cd2 cd4', 'x3 t A x1 x1 3cd4 cd4 L x4 y2 A x1 x1 cd2 -5400000 A x1 x1 3cd4 -5400000 L x4 y4 A x1 x1 0 cd4'] as const;
const LEFT_RIGHT_CALLOUT =
	'adj1=25000;adj2=25000;adj3=25000;adj4=48123;m=*/ 50000 h ss;a2=pin 0 adj2 m;n=*/ a2 2 1;a1=pin 0 adj1 n;o=*/ 50000 w ss;a3=pin 0 adj3 o;q=*/ a3 ss wd2;p=+- 100000 0 q;a4=pin 0 adj4 p;d1=*/ ss a2 100000;d2=*/ ss a1 200000;y1=+- vc 0 d1;y2=+- vc 0 d2;y3=+- vc d2 0;y4=+- vc d1 0;x1=*/ ss a3 100000;x4=+- r 0 x1;dx=*/ w a4 200000;x2=+- hc 0 dx;x3=+- hc dx 0' +
	'|M l vc L x1 y1 L x1 y2 L x2 y2 L x2 t L x3 t L x3 y2 L x4 y2 L x4 y1 L r vc L x4 y4 L x4 y3 L x3 y3 L x3 b L x2 b L x2 y3 L x1 y3 L x1 y4 Z';
const CLOUD = '43200x43200 M 3900 14370 A 6753 9190 -11429249 7426832 A 5333 7267 -8646143 5396714 A 4365 5945 -8748475 5983381 A 4857 6595 -7859164 7034504 A 5333 7273 -4722533 6541615 A 6775 9220 -2776035 7816140 A 5785 7867 37501 6842000 A 6752 9215 1347096 6910353 A 7720 10543 3974558 4542661 A 4360 5918 -16496525 8804134 A 4345 5945 -14809710 9151131 Z';
const CLOUD_FOLDS =
	'- 43200x43200 M 4693 26177 A 4345 5945 5204520 1585770 M 6928 34899 A 4360 5918 4416628 686848 M 16478 39090 A 6752 9215 8257449 844866 M 28827 34751 A 6752 9215 387196 959901 M 34129 22954 A 5785 7867 -4217541 4255042 M 41798 15354 A 5333 7273 1819082 1665090 M 38324 5426 A 4857 6595 -824660 891534 M 29078 3952 A 4857 6595 -8950887 1091722 M 22141 4720 A 4365 5945 -9809656 1061181 M 14000 5192 A 6753 9190 -4002417 739161 M 4127 15789 A 6753 9190 9459261 711490';

const PATHS: Readonly<Record<string, string>> = {
	...callouts,
	lineInv: '|- M l b L r t',
	bentConnector2: '|- M l t L r t L r b',
	bentConnector3: 'adj1=50000;x=*/ w adj1 100000|- M l t L x t L x b L r b',
	bentConnector4: 'adj1=50000;adj2=50000;x=*/ w adj1 100000;y=*/ h adj2 100000|- M l t L x t L x y L r y L r b',
	bentConnector5: 'adj1=50000;adj2=50000;adj3=50000;x=*/ w adj1 100000;y=*/ h adj2 100000;z=*/ w adj3 100000|- M l t L x t L x y L z y L z b L r b',
	curvedConnector2: '|- M l t C wd2 t r hd2 r b',
	curvedConnector3: 'adj1=50000;x2=*/ w adj1 100000;x1=+/ l x2 2;x3=+/ r x2 2;y3=*/ h 3 4|- M l t C x1 t x2 hd4 x2 vc C x2 y3 x3 b r b',
	curvedConnector4: 'adj1=50000;adj2=50000;x2=*/ w adj1 100000;x1=+/ l x2 2;x3=+/ r x2 2;x4=+/ x2 x3 2;x5=+/ x3 r 2;y4=*/ h adj2 100000;y1=+/ t y4 2;y2=+/ t y1 2;y3=+/ y1 y4 2;y5=+/ b y4 2|- M l t C x1 t x2 y2 x2 y1 C x2 y3 x4 y4 x3 y4 C x5 y4 r y5 r b',
	curvedConnector5: 'adj1=50000;adj2=50000;adj3=50000;x3=*/ w adj1 100000;x6=*/ w adj3 100000;x1=+/ l x3 2;x4=+/ x3 x6 2;x2=+/ x3 x4 2;x5=+/ x4 x6 2;x7=+/ x6 r 2;y4=*/ h adj2 100000;y1=+/ t y4 2;y2=+/ t y1 2;y3=+/ y1 y4 2;y5=+/ b y4 2;y6=+/ y4 y5 2;y7=+/ y5 b 2|- M l t C x1 t x3 y2 x3 y1 C x3 y3 x2 y4 x4 y4 C x5 y4 x6 y6 x6 y5 C x6 y7 x7 b r b',
	dodecagon: '|21600x21600 M 0 7906 L 2894 2894 L 7906 0 L 13694 0 L 18706 2894 L 21600 7906 L 21600 13694 L 18706 18706 L 13694 21600 L 7906 21600 L 2894 18706 L 0 13694 Z',
	plaque: 'adj=16667;a=pin 0 adj 50000;x1=*/ ss a 100000;x2=+- r 0 x1;y2=+- b 0 x1|M l x1 A x1 x1 cd4 -5400000 L x2 t A x1 x1 cd2 -5400000 L r y2 A x1 x1 3cd4 -5400000 L x1 b A x1 x1 0 -5400000 Z',
	foldedCorner: 'adj=16667;a=pin 0 adj 50000;d=*/ ss a 100000;e=*/ d 1 5;x1=+- r 0 d;x2=+- x1 e 0;y2=+- b 0 d;y1=+- y2 e 0|! M l t L r t L r y2 L x1 b L l b Z|~ ! M x1 b L x2 y1 L r y2 Z|- M x1 b L x2 y1 L r y2 L x1 b L l b L l t L r t L r y2',
	halfFrame: 'adj1=33333;adj2=33333;m=*/ 100000 w ss;a2=pin 0 adj2 m;x1=*/ ss a2 100000;g=*/ h x1 w;g2=+- h 0 g;n=*/ 100000 g2 ss;a1=pin 0 adj1 n;y1=*/ ss a1 100000;dx=*/ y1 w h;x2=+- r 0 dx;dy=*/ x1 h w;y2=+- b 0 dy|M l t L r t L x2 y1 L x1 y1 L x1 y2 L l b Z',
	diagStripe: 'adj=50000;a=pin 0 adj 100000;x=*/ w a 100000;y=*/ h a 100000|M l y L x t L r t L l b Z',
	cube: 'adj=25000;a=pin 0 adj 100000;y1=*/ ss a 100000;y4=+- b 0 y1;x4=+- r 0 y1|! M l y1 L x4 y1 L x4 b L l b Z|+ ! M l y1 L y1 t L r t L x4 y1 Z|~ ! M x4 y1 L r t L r y4 L x4 b Z|- M l y1 L y1 t L r t L r y4 L x4 b L l b Z M l y1 L x4 y1 L r t M x4 y1 L x4 b',
	bevel: 'adj=12500;a=pin 0 adj 50000;x1=*/ ss a 100000;x2=+- r 0 x1;y2=+- b 0 x1|! M x1 x1 L x2 x1 L x2 y2 L x1 y2 Z|+ ! M l t L r t L x2 x1 L x1 x1 Z|~ ! M l b L x1 y2 L x2 y2 L r b Z|++ ! M l t L x1 x1 L x1 y2 L l b Z|~~ ! M r t L r b L x2 y2 L x2 x1 Z|- M l t L r t L r b L l b Z M x1 x1 L x2 x1 L x2 y2 L x1 y2 Z M l t L x1 x1 M l b L x1 y2 M r t L x2 x1 M r b L x2 y2',
	noSmoking: `adj=18750;a=pin 0 adj 50000;d=*/ ss a 100000;u=+- wd2 0 d;v=+- hd2 0 d;g=at2 w h;ct=cos v g;st=sin u g;m=mod ct st 0;n=*/ u v m;e=*/ d 1 2;f=at2 n e;f2=*/ f 2 1;s=+- -10800000 f2 0;s1=+- g 0 f;s2=+- s1 0 cd2;c1=cos v s1;t1=sin u s1;m1=mod c1 t1 0;n1=*/ u v m1;dx=cos n1 s1;dy=sin n1 s1;x1=+- hc dx 0;y1=+- vc dy 0;x2=+- hc 0 dx;y2=+- vc 0 dy|${ELLIPSE} M x1 y1 A u v s1 s Z M x2 y2 A u v s2 s Z`,
	stripedRightArrow: 'adj1=50000;adj2=50000;m=*/ 84375 w ss;a1=pin 0 adj1 100000;a2=pin 0 adj2 m;x4=*/ ss 5 32;dx=*/ ss a2 100000;x5=+- r 0 dx;dy=*/ h a1 200000;y1=+- vc 0 dy;y2=+- vc dy 0|M l y1 L ssd32 y1 L ssd32 y2 L l y2 Z M ssd16 y1 L ssd8 y1 L ssd8 y2 L ssd16 y2 Z M x4 y1 L x5 y1 L x5 t L r vc L x5 b L x5 y2 L x4 y2 Z',
	bentUpArrow: 'adj1=25000;adj2=25000;adj3=25000;a1=pin 0 adj1 50000;a2=pin 0 adj2 50000;a3=pin 0 adj3 50000;y1=*/ ss a3 100000;d1=*/ ss a2 50000;x1=+- r 0 d1;d3=*/ ss a2 100000;x3=+- r 0 d3;d2=*/ ss a1 200000;x2=+- x3 0 d2;x4=+- x3 d2 0;dy=*/ ss a1 100000;y2=+- b 0 dy|M l y2 L x2 y2 L x2 y1 L x1 y1 L x3 t L r y1 L x4 y1 L x4 b L l b Z',
	leftUpArrow: `${ARROW};n=+- 100000 0 m;a3=pin 0 adj3 n;x1=*/ ss a3 100000;d2=*/ ss a2 50000;x2=+- r 0 d2;y2=+- b 0 d2;d4=*/ ss a2 100000;x4=+- r 0 d4;y4=+- b 0 d4;d3=*/ ss a1 200000;x3=+- x4 0 d3;x5=+- x4 d3 0;y3=+- y4 0 d3;y5=+- y4 d3 0|M l y4 L x1 y2 L x1 y3 L x3 y3 L x3 x1 L x2 x1 L x4 t L r x1 L x5 x1 L x5 y5 L x1 y5 L x1 b Z`,
	leftRightUpArrow: `${ARROW};q=+- 100000 0 m;n=*/ q 1 2;a3=pin 0 adj3 n;x1=*/ ss a3 100000;d2=*/ ss a2 100000;x2=+- hc 0 d2;x5=+- hc d2 0;d3=*/ ss a1 200000;x3=+- hc 0 d3;x4=+- hc d3 0;x6=+- r 0 x1;e=*/ ss a2 50000;y2=+- b 0 e;y4=+- b 0 d2;y3=+- y4 0 d3;y5=+- y4 d3 0|M l y4 L x1 y2 L x1 y3 L x3 y3 L x3 x1 L x2 x1 L hc t L x5 x1 L x4 x1 L x4 y3 L x6 y3 L x6 y2 L r y4 L x6 b L x6 y5 L x1 y5 L x1 b Z`,
	quadArrow: `${ARROW.replace(/25000/g, '22500')};q=+- 100000 0 m;n=*/ q 1 2;a3=pin 0 adj3 n;x1=*/ ss a3 100000;d2=*/ ss a2 100000;x2=+- hc 0 d2;x5=+- hc d2 0;d3=*/ ss a1 200000;x3=+- hc 0 d3;x4=+- hc d3 0;x6=+- r 0 x1;y2=+- vc 0 d2;y5=+- vc d2 0;y3=+- vc 0 d3;y4=+- vc d3 0;y6=+- b 0 x1|M l vc L x1 y2 L x1 y3 L x3 y3 L x3 x1 L x2 x1 L hc t L x5 x1 L x4 x1 L x4 y3 L x6 y3 L x6 y2 L r vc L x6 y5 L x6 y4 L x4 y4 L x4 y6 L x5 y6 L hc b L x2 y6 L x3 y6 L x3 y4 L x1 y4 L x1 y5 Z`,
	leftRightArrowCallout: LEFT_RIGHT_CALLOUT,
	upDownArrowCallout: turn(LEFT_RIGHT_CALLOUT),
	quadArrowCallout: `${ARROW.replace(/25000/g, '18515')};adj4=48123;o=+- 50000 0 a2;a3=pin 0 adj3 o;q=*/ a3 2 1;p=+- 100000 0 q;a4=pin a1 adj4 p;d2=*/ ss a2 100000;d3=*/ ss a1 200000;k=*/ ss a3 100000;d1=*/ w a4 200000;e1=*/ h a4 200000;x8=+- r 0 k;x2=+- hc 0 d1;x7=+- hc d1 0;x3=+- hc 0 d2;x6=+- hc d2 0;x4=+- hc 0 d3;x5=+- hc d3 0;y8=+- b 0 k;y2=+- vc 0 e1;y7=+- vc e1 0;y3=+- vc 0 d2;y6=+- vc d2 0;y4=+- vc 0 d3;y5=+- vc d3 0|M l vc L k y3 L k y4 L x2 y4 L x2 y2 L x4 y2 L x4 k L x3 k L hc t L x6 k L x5 k L x5 y2 L x7 y2 L x7 y4 L x8 y4 L x8 y3 L r vc L x8 y6 L x8 y5 L x7 y5 L x7 y7 L x5 y7 L x5 y8 L x6 y8 L hc b L x3 y8 L x4 y8 L x4 y7 L x2 y7 L x2 y5 L k y5 L k y6 Z`,
	bentArrow: `${ARROW};adj4=43750;a3=pin 0 adj3 50000;th=*/ ss a1 100000;k=*/ ss a2 100000;t2=*/ th 1 2;d=+- k 0 t2;g=*/ ss a3 100000;bw=+- r 0 g;bh=+- b 0 d;bs=min bw bh;n=*/ 100000 bs ss;a4=pin 0 adj4 n;bd=*/ ss a4 100000;be=+- bd 0 th;bi=max be 0;x3=+- th bi 0;x4=+- r 0 g;y3=+- d th 0;y4=+- y3 d 0;y5=+- d bd 0|M l b L l y5 A bd bd cd2 cd4 L x4 d L x4 t L r k L x4 y4 L x4 y3 L x3 y3 A bi bi 3cd4 -5400000 L th b Z`,
	swooshArrow: 'adj1=25000;adj2=16667;a1=pin 1 adj1 75000;m=*/ 70000 w ss;a2=pin 0 adj2 m;p=*/ h a1 100000;q=*/ ss a2 100000;xB=+- r 0 q;yB=+- t ssd8 0;al=*/ cd4 1 14;d0=tan ssd8 al;xC=+- xB 0 d0;d1=tan p al;yF=+- yB p 0;xF=+- xB d1 0;xE=+- xF d0 0;yE=+- yF ssd8 0;y2=*/ yE 1 2;y3=*/ h 1 20;yD=+- y2 0 y3;k1=*/ h 1 3;k5=*/ h 1 12;k2=+- yF k5 0;w6=*/ w 1 6;w4=*/ w 1 4|M l b Q w6 k1 xB yB L xC t L r yD L xE yE L xF yF Q w4 k2 l b Z',
	funnel: 'd=*/ ss 1 20;q=*/ h 1 4;rx=+- wd2 0 d;ry=+- q 0 d;t1=cos wd2 480000;t2=sin q 480000;da=at2 t1 t2;db=*/ da 2 1;s1=+- cd2 0 da;w1=+- cd2 db 0;w3=+- cd2 0 db;r3=*/ wd2 1 4;h3=*/ q 1 4;c1=cos q s1;e1=sin wd2 s1;m1=mod c1 e1 0;n1=*/ wd2 q m1;dx=cos n1 s1;dy=sin n1 s1;x1=+- hc dx 0;y1=+- q dy 0;c3=cos h3 da;e3=sin r3 da;m3=mod c3 e3 0;n3=*/ r3 h3 m3;fx=cos n3 da;fy=sin n3 da;x3=+- hc fx 0;v3=+- b 0 h3;y3=+- v3 fy 0;x2=+- wd2 0 rx|M x1 y1 A wd2 q s1 w1 L x3 y3 A r3 h3 da w3 Z M x2 q A rx ry cd2 -21600000 Z',
	uturnArrow: 'adj1=25000;adj2=25000;adj3=25000;adj4=43750;adj5=75000;a2=pin 0 adj2 25000;m=*/ a2 2 1;a1=pin 0 adj1 m;q2=*/ a1 ss h;q3=+- 100000 0 q2;n=*/ q3 h ss;a3=pin 0 adj3 n;q1=+- a3 a1 0;o=*/ q1 ss h;a5=pin o adj5 100000;th=*/ ss a1 100000;k=*/ ss a2 100000;t2=*/ th 1 2;d=+- k 0 t2;y5=*/ h a5 100000;g=*/ ss a3 100000;y4=+- y5 0 g;x9=+- r 0 d;bw=*/ x9 1 2;bs=min bw y4;p=*/ 100000 bs ss;a4=pin 0 adj4 p;bd=*/ ss a4 100000;be=+- bd 0 th;bi=max be 0;x3=+- th bi 0;x8=+- r 0 k;x6=+- x8 0 k;x7=+- x6 d 0;x4=+- x9 0 bd;x5=+- x7 0 bi|M l b L l bd A bd bd cd2 cd4 L x4 t A bd bd 3cd4 cd4 L x9 y4 L r y4 L x8 y5 L x6 y4 L x7 y4 L x7 x3 A bi bi 0 -5400000 L x3 th A bi bi 3cd4 -5400000 L th b Z',
	heart: 'a=*/ w 49 48;c=*/ w 10 48;x1=+- hc 0 a;x2=+- hc 0 c;x3=+- hc c 0;x4=+- hc a 0;y=*/ h -1 3|M hc hd4 C x3 y x4 hd4 hc b C x1 hd4 x2 y hc hd4 Z',
	lightningBolt: '|21600x21600 M 8472 0 L 12860 6080 L 11050 6797 L 16577 12007 L 14767 12877 L 21600 21600 L 10012 14915 L 12222 13987 L 5022 9705 L 7602 8382 L 0 3890 Z',
	irregularSeal1: '|21600x21600 M 10800 5800 L 14522 0 L 14155 5325 L 18380 4457 L 16702 7315 L 21097 8137 L 17607 10475 L 21600 13290 L 16837 12942 L 18145 18095 L 14020 14457 L 13247 19737 L 10532 14935 L 8485 21600 L 7715 15627 L 4762 17617 L 5667 13937 L 135 14587 L 3722 11775 L 0 8615 L 4627 7617 L 370 2295 L 7312 6320 L 8352 2295 Z',
	irregularSeal2: '|21600x21600 M 11462 4342 L 14790 0 L 14525 5777 L 18007 3172 L 16380 6532 L 21600 6645 L 16985 9402 L 18270 11290 L 16380 12310 L 18877 15632 L 14640 14350 L 14942 17370 L 12180 15935 L 11612 18842 L 9872 17370 L 8700 19712 L 7527 18125 L 4917 21600 L 4805 18240 L 1285 17825 L 3330 15370 L 0 12877 L 3935 11592 L 1172 8270 L 5372 7817 L 4502 3625 L 8550 6382 L 9722 1887 Z',
	smileyFace: `adj=4653;a=pin -4653 adj 4653;x1=*/ w 4969 21699;x2=*/ w 6215 21600;x3=*/ w 13135 21600;x4=*/ w 16640 21600;y1=*/ h 7570 21600;y3=*/ h 16515 21600;dy=*/ h a 100000;y2=+- y3 0 dy;y4=+- y3 dy 0;dz=*/ h a 50000;y5=+- y4 dz 0;p=*/ w 1125 21600;q=*/ h 1125 21600|! ${ELLIPSE}|~ M x2 y1 A p q cd2 21600000 Z M x3 y1 A p q cd2 21600000 Z|- M x1 y2 Q hc y5 x4 y2|- ${ELLIPSE}`,
	sun: 'adj=25000;a=pin 12500 adj 46875;g0=+- 50000 0 a;g1=*/ g0 30274 32768;g2=*/ g0 12540 32768;g5=+- 50000 0 g1;g6=+- 50000 0 g2;g10=*/ g5 3 4;g11=*/ g6 3 4;g12=+- g10 3662 0;g13=+- g11 3662 0;g14=+- g11 12500 0;g15=+- 100000 0 g10;g16=+- 100000 0 g12;g17=+- 100000 0 g13;g18=+- 100000 0 g14;u=*/ 100000 18436 21600;v=*/ 100000 3163 21600|100000x100000 M 100000 50000 L g15 g18 L g15 g14 Z M u v L g16 g13 L g17 g12 Z M 50000 0 L g18 g10 L g14 g10 Z M v v L g13 g12 L g12 g13 Z M 0 50000 L g10 g14 L g10 g18 Z M v u L g12 g17 L g13 g16 Z M 50000 100000 L g14 g15 L g18 g15 Z M u u L g17 g16 L g16 g17 Z M a 50000 A g0 g0 cd2 21600000 Z',
	moon: 'adj=50000;a=pin 0 adj 87500;g=*/ ss a 100000;k=+- ss 0 g;kk=*/ k k ss;s=+- kk ss 0;R2=*/ s ss k;R=*/ R2 1 2;d=+- k 0 R;p=*/ d w ss;z=+- 0 0 hd2;s1=at2 p z;f=*/ s1 2 1;sw=+- -21600000 0 f;rx=*/ R w ss;ry=*/ R hd2 ss|M r b A w hd2 cd4 cd2 A rx ry s1 sw Z',
	wave: 'adj1=12500;adj2=0;a1=pin 0 adj1 20000;a2=pin -10000 adj2 10000;y1=*/ h a1 100000;dy=*/ y1 10 3;y2=+- y1 0 dy;y3=+- y1 dy 0;y4=+- b 0 y1;y5=+- y4 0 dy;y6=+- y4 dy 0;o=*/ w a2 50000;d2=?: o 0 o;x2=+- l 0 d2;d5=?: o o 0;x5=+- r 0 d5;d3=+/ d2 x5 3;x3=+- x2 d3 0;x4=+/ x3 x5 2;x6=+- l d5 0;x10=+- r d2 0;x7=+- x6 d3 0;x8=+/ x7 x10 2|M x2 y1 C x3 y2 x4 y3 x5 y1 L x10 y4 C x8 y6 x7 y5 x6 y4 Z',
	doubleWave: 'adj1=6250;adj2=0;a1=pin 0 adj1 12500;a2=pin -10000 adj2 10000;y1=*/ h a1 100000;dy=*/ y1 10 3;y2=+- y1 0 dy;y3=+- y1 dy 0;y4=+- b 0 y1;y5=+- y4 0 dy;y6=+- y4 dy 0;o=*/ w a2 50000;d2=?: o 0 o;x2=+- l 0 d2;d8=?: o o 0;x8=+- r 0 d8;d3=+/ d2 x8 6;x3=+- x2 d3 0;d4=+/ d2 x8 3;x4=+- x2 d4 0;x5=+/ x2 x8 2;x6=+- x5 d3 0;x7=+/ x6 x8 2;x9=+- l d8 0;x15=+- r d2 0;x10=+- x9 d3 0;x11=+- x9 d4 0;x12=+/ x9 x15 2;x13=+- x12 d3 0;x14=+/ x13 x15 2|M x2 y1 C x3 y2 x4 y3 x5 y1 C x6 y2 x7 y3 x8 y1 L x15 y4 C x14 y6 x13 y5 x12 y4 C x11 y6 x10 y5 x9 y4 Z',
	ribbon2: `${RIBBON_UP}|! ${EDGE_UP}|~ ! M x5 y6 A q hR 0 -5400000 L x3 y1 A q hR cd4 cd2 L x5 y2 Z M x6 y6 A q hR cd2 cd4 L x8 y1 A q hR cd4 -10800000 L x6 y2 Z|- ${EDGE_UP} ${FOLDS}`,
	ribbon: `${RIBBON_DOWN}|! ${EDGE_DOWN}|~ ! M x5 y6 A q hR 0 cd4 L x3 y1 A q hR 3cd4 -10800000 L x5 y2 Z M x6 y6 A q hR cd2 -5400000 L x8 y1 A q hR 3cd4 cd2 L x6 y2 Z|- ${EDGE_DOWN} ${FOLDS}`,
	verticalScroll: SCROLL,
	horizontalScroll: turn(SCROLL),
	cloud: `|${CLOUD}|${CLOUD_FOLDS}`,
	cloudCallout: `adj1=-20833;adj2=62500;dx=*/ w adj1 100000;dy=*/ h adj2 100000;X=+- hc dx 0;Y=+- vc dy 0;ht=cat2 hd2 dx dy;wt=sat2 wd2 dx dy;g2=cat2 wd2 ht wt;g3=sat2 hd2 ht wt;g4=+- hc g2 0;g5=+- vc g3 0;g6=+- g4 0 X;g7=+- g5 0 Y;g8=mod g6 g7 0;g9=*/ ss 6600 21600;g10=+- g8 0 g9;g11=*/ g10 1 3;g12=*/ ss 1800 21600;g13=+- g11 g12 0;g14=*/ g13 g6 g8;g15=*/ g13 g7 g8;g16=+- g14 X 0;g17=+- g15 Y 0;g18=*/ ss 4800 21600;g19=*/ g11 2 1;g20=+- g18 g19 0;g21=*/ g20 g6 g8;g22=*/ g20 g7 g8;g23=+- g21 X 0;g24=+- g22 Y 0;g25=*/ ss 1200 21600;g26=*/ ss 600 21600;x1=+- X g26 0;x2=+- g16 g25 0;x3=+- g23 g12 0|${CLOUD}|M x1 Y A g26 g26 0 21600000 Z|M x2 g17 A g25 g25 0 21600000 Z|M x3 g24 A g12 g12 0 21600000 Z|${CLOUD_FOLDS}`,
	leftBracket: `adj=8333;m=*/ 50000 h ss;a=pin 0 adj m;y1=*/ ss a 100000;y2=+- b 0 y1|! ${LEFT_BRACKET} Z|- ${LEFT_BRACKET}`,
	rightBracket: `adj=8333;m=*/ 50000 h ss;a=pin 0 adj m;y1=*/ ss a 100000;y2=+- b 0 y1|! ${RIGHT_BRACKET} Z|- ${RIGHT_BRACKET}`,
	bracketPair: 'adj=16667;a=pin 0 adj 50000;x1=*/ ss a 100000;x2=+- r 0 x1;y2=+- b 0 x1|! M l x1 A x1 x1 cd2 cd4 L x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4 L x1 b A x1 x1 cd4 cd4 Z|- M x1 b A x1 x1 cd4 cd4 L l x1 A x1 x1 cd2 cd4 M x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4',
	leftBrace: `${BRACE};y4=+- y3 y1 0|! ${LEFT_BRACE} Z|- ${LEFT_BRACE}`,
	rightBrace: `${BRACE};y2=+- y3 0 y1;y4=+- b 0 y1|! ${RIGHT_BRACE} Z|- ${RIGHT_BRACE}`,
	bracePair: `adj=8333;a=pin 0 adj 25000;x1=*/ ss a 100000;x2=*/ ss a 50000;x3=+- r 0 x2;x4=+- r 0 x1;y2=+- vc 0 x1;y3=+- vc x1 0;y4=+- b 0 x1|! ${BRACES[0]} L ${BRACES[1]} Z|- ${BRACES[0]} M ${BRACES[1]}`,
	flowChartPredefinedProcess: `x=*/ w 7 8|! ${RECT}|- M wd8 t L wd8 b M x t L x b|- ${RECT}`,
	flowChartInternalStorage: `|! ${RECT}|- M wd8 t L wd8 b M l hd8 L r hd8|- ${RECT}`,
	flowChartDocument: '|21600x21600 M 0 0 L 21600 0 L 21600 17322 C 10800 17322 10800 23922 0 20172 Z',
	flowChartMultidocument:
		'|! 21600x21600 M 0 20782 C 9298 23542 9298 18022 18595 18022 L 18595 3675 L 0 3675 Z M 1532 3675 L 1532 1815 L 20000 1815 L 20000 16252 C 19298 16252 18595 16352 18595 16352 L 18595 3675 Z M 2972 1815 L 2972 0 L 21600 0 L 21600 14392 C 20800 14392 20000 14467 20000 14467 L 20000 1815 Z' +
		'|- 21600x21600 M 0 3675 L 18595 3675 L 18595 18022 C 9298 18022 9298 23542 0 20782 Z M 1532 3675 L 1532 1815 L 20000 1815 L 20000 16252 C 19298 16252 18595 16352 18595 16352 M 2972 1815 L 2972 0 L 21600 0 L 21600 14392 C 20800 14392 20000 14467 20000 14467',
	flowChartManualInput: '|5x5 M 0 1 L 5 0 L 5 5 L 0 5 Z',
	flowChartPunchedCard: '|5x5 M 0 1 L 1 0 L 5 0 L 5 5 L 0 5 Z',
	flowChartPunchedTape: '|20x20 M 0 2 A 5 2 cd2 -10800000 A 5 2 cd2 cd2 L 20 18 A 5 2 0 -10800000 A 5 2 0 cd2 Z',
	flowChartSummingJunction: `dx=cos wd2 2700000;dy=sin hd2 2700000;x1=+- hc 0 dx;x2=+- hc dx 0;y1=+- vc 0 dy;y2=+- vc dy 0|! ${ELLIPSE}|- M x1 y1 L x2 y2 M x2 y1 L x1 y2|- ${ELLIPSE}`,
	flowChartOr: `|! ${ELLIPSE}|- M hc t L hc b M l vc L r vc|- ${ELLIPSE}`,
	flowChartCollate: '|2x2 M 0 0 L 2 0 L 1 1 L 2 2 L 0 2 L 1 1 Z',
	flowChartSort: '|! 2x2 M 0 1 L 1 0 L 2 1 L 1 2 Z|- 2x2 M 0 1 L 2 1|- 2x2 M 0 1 L 1 0 L 2 1 L 1 2 Z',
	flowChartOfflineStorage: '|! 2x2 M 0 0 L 2 0 L 1 2 Z|- 5x5 M 2 4 L 3 4|- 2x2 M 0 0 L 2 0 L 1 2 Z',
	flowChartOnlineStorage: '|6x6 M 1 0 L 6 0 A 1 3 3cd4 -10800000 L 1 6 A 1 3 cd4 cd2 Z',
	flowChartMagneticTape: 'dy=sin hd2 2700000;y=+- vc dy 0;e=at2 w h|M hc b A wd2 hd2 cd4 cd4 A wd2 hd2 cd2 cd4 A wd2 hd2 3cd4 cd4 A wd2 hd2 0 e L r y L r b Z',
	flowChartMagneticDisk: '|! 6x6 M 0 1 A 3 1 cd2 cd2 L 6 5 A 3 1 0 cd2 Z|- 6x6 M 6 1 A 3 1 0 cd2|- 6x6 M 0 1 A 3 1 cd2 cd2 L 6 5 A 3 1 0 cd2 Z',
	flowChartMagneticDrum: '|! 6x6 M 1 0 L 5 0 A 1 3 3cd4 cd2 L 1 6 A 1 3 cd4 cd2 Z|- 6x6 M 5 6 A 1 3 cd4 cd2|- 6x6 M 1 0 L 5 0 A 1 3 3cd4 cd2 L 1 6 A 1 3 cd4 cd2 Z',
	flowChartDisplay: '|6x6 M 0 3 L 1 0 L 5 0 A 1 3 3cd4 cd2 L 1 6 Z',
	flowChartAlternateProcess: 'x2=+- r 0 ssd6;y2=+- b 0 ssd6|M l ssd6 A ssd6 ssd6 cd2 cd4 L x2 t A ssd6 ssd6 3cd4 cd4 L r y2 A ssd6 ssd6 0 cd4 L ssd6 b A ssd6 ssd6 cd4 cd4 Z',
	mathPlus: 'adj1=23520;a=pin 0 adj1 73490;dx=*/ w 73490 200000;dy=*/ h 73490 200000;d=*/ ss a 200000;x1=+- hc 0 dx;x2=+- hc 0 d;x3=+- hc d 0;x4=+- hc dx 0;y1=+- vc 0 dy;y2=+- vc 0 d;y3=+- vc d 0;y4=+- vc dy 0|M x1 y2 L x2 y2 L x2 y1 L x3 y1 L x3 y2 L x4 y2 L x4 y3 L x3 y3 L x3 y4 L x2 y4 L x2 y3 L x1 y3 Z',
	mathMinus: 'adj1=23520;a=pin 0 adj1 100000;dy=*/ h a 200000;dx=*/ w 73490 200000;x1=+- hc 0 dx;x2=+- hc dx 0;y1=+- vc 0 dy;y2=+- vc dy 0|M x1 y1 L x2 y1 L x2 y2 L x1 y2 Z',
	mathMultiply: 'adj1=23520;a1=pin 0 adj1 51965;th=*/ ss a1 100000;g=at2 w h;sa=sin 1 g;ca=cos 1 g;ta=tan 1 g;dl=mod w h 0;rw=*/ dl 51965 100000;lm=+- dl 0 rw;xm=*/ ca lm 2;ym=*/ sa lm 2;dx=*/ sa th 2;dy=*/ ca th 2;xA=+- xm 0 dx;yA=+- ym dy 0;xB=+- xm dx 0;yB=+- ym 0 dy;u=+- hc 0 xB;v=*/ u ta 1;yC=+- v yB 0;xD=+- r 0 xB;xE=+- r 0 xA;p=+- vc 0 yA;q=*/ p 1 ta;xF=+- xE 0 q;xL=+- xA q 0;yG=+- b 0 yA;yH=+- b 0 yB;yI=+- b 0 yC|M xA yA L xB yB L hc yC L xD yB L xE yA L xF vc L xE yG L xD yH L hc yI L xB yH L xA yG L xL vc Z',
	mathEqual: 'adj1=23520;adj2=11760;a1=pin 0 adj1 36745;e=*/ a1 2 1;m=+- 100000 0 e;a2=pin 0 adj2 m;dy1=*/ h a1 100000;dy2=*/ h a2 200000;dx=*/ w 73490 200000;y2=+- vc 0 dy2;y3=+- vc dy2 0;y1=+- y2 0 dy1;y4=+- y3 dy1 0;x1=+- hc 0 dx;x2=+- hc dx 0|M x1 y1 L x2 y1 L x2 y2 L x1 y2 Z M x1 y3 L x2 y3 L x2 y4 L x1 y4 Z',
	heptagon: 'hf=102572;vf=105210;swd=*/ wd2 hf 100000;shd=*/ hd2 vf 100000;svc=*/ vc vf 100000;dx1=*/ swd 97493 100000;dx2=*/ swd 78183 100000;dx3=*/ swd 43388 100000;dy1=*/ shd 62349 100000;dy2=*/ shd 22252 100000;dy3=*/ shd 90097 100000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc 0 dx3;x4=+- hc dx3 0;x5=+- hc dx2 0;x6=+- hc dx1 0;y1=+- svc 0 dy1;y2=+- svc dy2 0;y3=+- svc dy3 0|M x1 y2 L x2 y1 L hc t L x5 y1 L x6 y2 L x4 y3 L x3 y3 Z',
	star7: 'adj=34601;hf=102572;vf=105210;a=pin 0 adj 50000;swd=*/ wd2 hf 100000;shd=*/ hd2 vf 100000;svc=*/ vc vf 100000;dx1=*/ swd 97493 100000;dx2=*/ swd 78183 100000;dx3=*/ swd 43388 100000;dy1=*/ shd 62349 100000;dy2=*/ shd 22252 100000;dy3=*/ shd 90097 100000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc 0 dx3;x4=+- hc dx3 0;x5=+- hc dx2 0;x6=+- hc dx1 0;y1=+- svc 0 dy1;y2=+- svc dy2 0;y3=+- svc dy3 0;iw=*/ swd a 50000;ih=*/ shd a 50000;ex1=*/ iw 97493 100000;ex2=*/ iw 78183 100000;ex3=*/ iw 43388 100000;ey1=*/ ih 90097 100000;ey2=*/ ih 22252 100000;ey3=*/ ih 62349 100000;s1=+- hc 0 ex1;s2=+- hc 0 ex2;s3=+- hc 0 ex3;s4=+- hc ex3 0;s5=+- hc ex2 0;s6=+- hc ex1 0;t1=+- svc 0 ey1;t2=+- svc 0 ey2;t3=+- svc ey3 0;t4=+- svc ih 0|M x1 y2 L s1 t2 L x2 y1 L s3 t1 L hc t L s4 t1 L x5 y1 L s6 t2 L x6 y2 L s5 t3 L x4 y3 L hc t4 L x3 y3 L s2 t3 Z',
	decagon: 'vf=105146;shd=*/ hd2 vf 100000;dx1=cos wd2 2160000;dx2=cos wd2 4320000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;dy1=sin shd 4320000;dy2=sin shd 2160000;y1=+- vc 0 dy1;y2=+- vc 0 dy2;y3=+- vc dy2 0;y4=+- vc dy1 0|M l vc L x1 y2 L x2 y1 L x3 y1 L x4 y2 L r vc L x4 y3 L x3 y4 L x2 y4 L x1 y3 Z',
	star10: 'adj=42533;hf=105146;a=pin 0 adj 50000;swd=*/ wd2 hf 100000;dx1=*/ swd 95106 100000;dx2=*/ swd 58779 100000;x1=+- hc 0 dx1;x2=+- hc 0 dx2;x3=+- hc dx2 0;x4=+- hc dx1 0;dy1=*/ hd2 80902 100000;dy2=*/ hd2 30902 100000;y1=+- vc 0 dy1;y2=+- vc 0 dy2;y3=+- vc dy2 0;y4=+- vc dy1 0;iw=*/ swd a 50000;ih=*/ hd2 a 50000;ex1=*/ iw 80902 100000;ex2=*/ iw 30902 100000;ey1=*/ ih 95106 100000;ey2=*/ ih 58779 100000;s1=+- hc 0 iw;s2=+- hc 0 ex1;s3=+- hc 0 ex2;s4=+- hc ex2 0;s5=+- hc ex1 0;s6=+- hc iw 0;t1=+- vc 0 ey1;t2=+- vc 0 ey2;t3=+- vc ey2 0;t4=+- vc ey1 0|M x1 y2 L s2 t2 L x2 y1 L s3 t1 L hc t L s4 t1 L x3 y1 L s5 t2 L x4 y2 L s6 vc L x4 y3 L s5 t3 L x3 y4 L s4 t4 L hc b L s3 t4 L x2 y4 L s2 t3 L x1 y3 L s1 vc Z',
	chord: 'adj1=2700000;adj2=16200000;st=pin 0 adj1 21599999;en=pin 0 adj2 21599999;s1=+- en 0 st;s2=+- s1 21600000 0;sw=?: s1 s1 s2;wt=sin wd2 st;ht=cos hd2 st;dx=cat2 wd2 ht wt;dy=sat2 hd2 ht wt;x1=+- hc dx 0;y1=+- vc dy 0|M x1 y1 A wd2 hd2 st sw Z',
	arc: 'adj1=16200000;adj2=0;st=pin 0 adj1 21599999;en=pin 0 adj2 21599999;s1=+- en 0 st;s2=+- s1 21600000 0;sw=?: s1 s1 s2;wt=sin wd2 st;ht=cos hd2 st;dx=cat2 wd2 ht wt;dy=sat2 hd2 ht wt;x1=+- hc dx 0;y1=+- vc dy 0|! M x1 y1 A wd2 hd2 st sw L hc vc Z|- M x1 y1 A wd2 hd2 st sw',
	curvedRightArrow: 'adj1=25000;adj2=50000;adj3=25000;m2=*/ 50000 h ss;a2=pin 0 adj2 m2;a1=pin 0 adj1 a2;th=*/ ss a1 100000;aw=*/ ss a2 100000;q1=+/ th aw 4;hR=+- hd2 0 q1;q7=*/ hR 2 1;q8=*/ q7 q7 1;q9=*/ th th 1;q10=+- q8 0 q9;q11=sqrt q10;idx=*/ q11 w q7;m3=*/ 100000 idx ss;a3=pin 0 adj3 m3;ah=*/ ss a3 100000;y3=+- hR th 0;q2=*/ w w 1;q3=*/ ah ah 1;q4=+- q2 0 q3;q5=sqrt q4;dy=*/ q5 hR w;y5=+- hR dy 0;y7=+- y3 dy 0;q6=+- aw 0 th;dh=*/ q6 1 2;y4=+- y5 0 dh;y8=+- y7 dh 0;aw2=*/ aw 1 2;y6=+- b 0 aw2;x1=+- r 0 ah;sw=at2 ah dy;st=+- cd2 0 sw;ms=+- 0 0 sw;q12=*/ th 1 2;da=at2 idx q12;s2=+- da 0 cd4;s3=+- cd4 da 0;st3=+- cd2 0 da|! M l hR A w hR cd2 ms L x1 y4 L r y6 L x1 y8 L x1 y7 A w hR st sw Z|! ~ M r th A w hR 3cd4 s2 A w hR st3 s3 Z|- M l hR A w hR cd2 ms L x1 y4 L r y6 L x1 y8 L x1 y7 A w hR st sw L l hR A w hR cd2 cd4 L r th A w hR 3cd4 s2',
	ellipseRibbon: 'adj1=25000;adj2=50000;adj3=12500;a1=pin 0 adj1 100000;a2=pin 25000 adj2 75000;q10=+- 100000 0 a1;q11=*/ q10 1 2;q12=+- a1 0 q11;m3=max 0 q12;a3=pin m3 adj3 a1;dx2=*/ w a2 200000;x2=+- hc 0 dx2;x3=+- x2 wd8 0;x4=+- r 0 x3;x5=+- r 0 x2;x6=+- r 0 wd8;dy1=*/ h a3 100000;f1=*/ 4 dy1 w;p1=*/ x3 x3 w;p2=+- x3 0 p1;y1=*/ f1 p2 1;cx1=*/ x3 1 2;cy1=*/ f1 cx1 1;cx2=+- r 0 cx1;u1=*/ h a1 100000;dy3=+- u1 0 dy1;p3=*/ x2 x2 w;p4=+- x2 0 p3;p5=*/ f1 p4 1;y3=+- p5 dy3 0;p6=+- dy1 dy3 y3;p7=+- p6 dy1 0;cy3=+- p7 dy3 0;rh=+- b 0 u1;p8=*/ dy1 14 16;y2=+/ p8 rh 2;y5=+- p5 rh 0;y6=+- y3 rh 0;cx4=*/ x2 1 2;p9=*/ f1 cx4 1;cy4=+- p9 rh 0;cx5=+- r 0 cx4;cy6=+- cy3 rh 0;y7=+- y1 dy3 0;cy7=+- u1 u1 y7|! M l t Q cx1 cy1 x3 y1 L x2 y3 Q hc cy3 x5 y3 L x4 y1 Q cx2 cy1 r t L x6 y2 L r rh Q cx5 cy4 x5 y5 L x5 y6 Q hc cy6 x2 y6 L x2 y5 Q cx4 cy4 l rh L wd8 y2 Z|! ~ M x3 y7 L x3 y1 L x2 y3 Q hc cy3 x5 y3 L x4 y1 L x4 y7 Q hc cy7 x3 y7 Z|- M l t Q cx1 cy1 x3 y1 L x2 y3 Q hc cy3 x5 y3 L x4 y1 Q cx2 cy1 r t L x6 y2 L r rh Q cx5 cy4 x5 y5 L x5 y6 Q hc cy6 x2 y6 L x2 y5 Q cx4 cy4 l rh L wd8 y2 Z M x2 y5 L x2 y3 M x5 y3 L x5 y5 M x3 y1 L x3 y7 M x4 y7 L x4 y1',
	leftRightRibbon: 'adj1=50000;adj2=50000;adj3=16667;a3=pin 0 adj3 33333;m1=+- 100000 0 a3;a1=pin 0 adj1 m1;w1=+- wd2 0 wd32;m2=*/ 100000 w1 ss;a2=pin 0 adj2 m2;x1=*/ ss a2 100000;x4=+- r 0 x1;dy1=*/ h a1 200000;dy2=*/ h a3 -200000;ly1=+- vc dy2 dy1;ry4=+- vc dy1 dy2;ly2=+- ly1 dy1 0;ry3=+- b 0 ly2;ly4=*/ ly2 2 1;ry1=+- b 0 ly4;ly3=+- ly4 0 ly1;ry2=+- b 0 ly3;hR=*/ a3 ss 400000;x2=+- hc 0 wd32;x3=+- hc wd32 0;y1=+- ly1 hR 0;y2=+- ry2 0 hR;m90=+- 0 0 cd4;m180=+- 0 0 cd2|! M l ly2 L x1 t L x1 ly1 L hc ly1 A wd32 hR 3cd4 cd2 A wd32 hR 3cd4 m180 L x4 ry2 L x4 ry1 L r ry3 L x4 b L x4 ry4 L hc ry4 A wd32 hR cd4 cd4 L x2 ly3 L x1 ly3 L x1 ly4 Z|! ~ M x3 y1 A wd32 hR 0 cd4 A wd32 hR 3cd4 m90 L x3 ry2 Z|- M l ly2 L x1 t L x1 ly1 L hc ly1 A wd32 hR 3cd4 cd2 A wd32 hR 3cd4 m180 L x4 ry2 L x4 ry1 L r ry3 L x4 b L x4 ry4 L hc ry4 A wd32 hR cd4 cd4 L x2 ly3 L x1 ly3 L x1 ly4 Z M x3 y1 L x3 ry2 M x2 y2 L x2 ly3',
	mathDivide: 'adj1=23520;adj2=5880;adj3=11760;a1=pin 1000 adj1 36745;n1=+- 0 0 a1;m3h=+/ 73490 n1 4;m3w=*/ 36745 w h;m3=min m3h m3w;a3=pin 1000 adj3 m3;n3=*/ -4 a3 1;m2=+- 73490 n3 a1;a2=pin 0 adj2 m2;dy1=*/ h a1 200000;yg=*/ h a2 100000;rad=*/ h a3 100000;dx1=*/ w 73490 200000;y3=+- vc 0 dy1;y4=+- vc dy1 0;e=+- yg rad 0;y2=+- y3 0 e;y1=+- y2 0 rad;y5=+- b 0 y1;x1=+- hc 0 dx1;x3=+- hc dx1 0|M hc y1 A rad rad 3cd4 21600000 Z M hc y5 A rad rad cd4 21600000 Z M x1 y3 L x3 y3 L x3 y4 L x1 y4 Z',
	mathNotEqual: 'adj1=23520;adj2=6600000;adj3=11760;a1=pin 0 adj1 50000;cr=pin 4200000 adj2 6600000;d1=*/ a1 2 1;m3=+- 100000 0 d1;a3=pin 0 adj3 m3;dy1=*/ h a1 100000;dy2=*/ h a3 200000;dx1=*/ w 73490 200000;x1=+- hc 0 dx1;x8=+- hc dx1 0;y2=+- vc 0 dy2;y3=+- vc dy2 0;y1=+- y2 0 dy1;y4=+- y3 dy1 0;ca=+- cr 0 cd4;xa=tan hd2 ca;len=mod xa hd2 0;bw=*/ len dy1 hd2;b2=*/ bw 1 2;x7=+- hc xa b2;e6=*/ xa y1 hd2;x6=+- x7 0 e6;e5=*/ xa y2 hd2;x5=+- x7 0 e5;e4=*/ xa y3 hd2;x4=+- x7 0 e4;e3=*/ xa y4 hd2;x3=+- x7 0 e3;e2=*/ xa 2 1;rx7=+- x7 bw 0;rx6=+- x6 bw 0;rx5=+- x5 bw 0;rx4=+- x4 bw 0;rx3=+- x3 bw 0;dx7=*/ dy1 hd2 len;rxt=+- x7 dx7 0;lxt=+- rx7 0 dx7;rx=?: ca rxt rx7;lx=?: ca x7 lxt;dy3=*/ dy1 xa len;dy4=+- 0 0 dy3;ry=?: ca dy3 t;ly=?: ca t dy4;dlx=+- w 0 rx;drx=+- w 0 lx;dly=+- h 0 ry;dry=+- h 0 ly|M x1 y1 L x6 y1 L lx ly L rx ry L rx6 y1 L x8 y1 L x8 y2 L rx5 y2 L rx4 y3 L x8 y3 L x8 y4 L rx3 y4 L drx dry L dlx dly L x3 y4 L x1 y4 L x1 y3 L x4 y3 L x5 y2 L x1 y2 Z',
	actionButtonForwardNext: 'd=*/ ss 3 8;g9=+- vc 0 d;g10=+- vc d 0;g11=+- hc 0 d;g12=+- hc d 0|! M l t L r t L r b L l b Z M g12 vc L g11 g9 L g11 g10 Z|! ~~ M g12 vc L g11 g9 L g11 g10 Z|- M g12 vc L g11 g9 L g11 g10 Z|- M l t L r t L r b L l b Z',
	actionButtonBackPrevious: 'd=*/ ss 3 8;g9=+- vc 0 d;g10=+- vc d 0;g11=+- hc 0 d;g12=+- hc d 0|! M l t L r t L r b L l b Z M g11 vc L g12 g9 L g12 g10 Z|! ~~ M g11 vc L g12 g9 L g12 g10 Z|- M g11 vc L g12 g9 L g12 g10 Z|- M l t L r t L r b L l b Z',
	actionButtonBeginning: 'd=*/ ss 3 8;g9=+- vc 0 d;g10=+- vc d 0;g11=+- hc 0 d;g12=+- hc d 0;g=*/ ss 3 4;g14=*/ g 1 8;g15=*/ g 1 4;g16=+- g11 g14 0;g17=+- g11 g15 0|! M l t L r t L r b L l b Z M g17 vc L g12 g9 L g12 g10 Z M g16 g9 L g11 g9 L g11 g10 L g16 g10 Z|! ~~ M g17 vc L g12 g9 L g12 g10 Z M g16 g9 L g11 g9 L g11 g10 L g16 g10 Z|- M g17 vc L g12 g9 L g12 g10 Z M g16 g9 L g11 g9 L g11 g10 L g16 g10 Z|- M l t L r t L r b L l b Z',
	actionButtonEnd: 'd=*/ ss 3 8;g9=+- vc 0 d;g10=+- vc d 0;g11=+- hc 0 d;g12=+- hc d 0;g=*/ ss 3 4;g14=*/ g 3 4;g15=*/ g 7 8;g16=+- g11 g14 0;g17=+- g11 g15 0|! M l t L r t L r b L l b Z M g16 vc L g11 g9 L g11 g10 Z M g17 g9 L g12 g9 L g12 g10 L g17 g10 Z|! ~~ M g16 vc L g11 g9 L g11 g10 Z M g17 g9 L g12 g9 L g12 g10 L g17 g10 Z|- M g16 vc L g11 g9 L g11 g10 Z M g17 g9 L g12 g9 L g12 g10 L g17 g10 Z|- M l t L r t L r b L l b Z',
	actionButtonDocument: 'd=*/ ss 3 8;g9=+- vc 0 d;g10=+- vc d 0;d1=*/ ss 9 32;g11=+- hc 0 d1;g12=+- hc d1 0;g13=*/ ss 3 16;g14=+- g12 0 g13;g15=+- g9 g13 0|! M l t L r t L r b L l b Z M g11 g9 L g14 g9 L g12 g15 L g12 g10 L g11 g10 Z|! ~ M g11 g9 L g14 g9 L g14 g15 L g12 g15 L g12 g10 L g11 g10 Z|! ~~ M g14 g9 L g14 g15 L g12 g15 Z|- M g11 g9 L g14 g9 L g12 g15 L g12 g10 L g11 g10 Z M g12 g15 L g14 g15 L g14 g9|- M l t L r t L r b L l b Z',
	actionButtonHome: 'd=*/ ss 3 8;g9=+- vc 0 d;g10=+- vc d 0;g11=+- hc 0 d;g12=+- hc d 0;g=*/ ss 3 4;g14=*/ g 1 16;g15=*/ g 2 16;g16=*/ g 3 16;g17=*/ g 5 16;g18=*/ g 7 16;g19=*/ g 9 16;g20=*/ g 11 16;g21=*/ g 12 16;g22=*/ g 13 16;g23=*/ g 14 16;g24=+- g9 g14 0;g25=+- g9 g16 0;g26=+- g9 g17 0;g27=+- g9 g21 0;g28=+- g11 g15 0;g29=+- g11 g18 0;g30=+- g11 g19 0;g31=+- g11 g20 0;g32=+- g11 g22 0;g33=+- g11 g23 0|! M l t L r t L r b L l b Z M hc g9 L g11 vc L g28 vc L g28 g10 L g33 g10 L g33 vc L g12 vc L g32 g26 L g32 g24 L g31 g24 L g31 g25 Z|! ~ M g32 g26 L g32 g24 L g31 g24 L g31 g25 Z M g28 vc L g28 g10 L g29 g10 L g29 g27 L g30 g27 L g30 g10 L g33 g10 L g33 vc Z|! ~~ M hc g9 L g11 vc L g12 vc Z M g29 g27 L g30 g27 L g30 g10 L g29 g10 Z|- M hc g9 L g11 vc L g28 vc L g28 g10 L g33 g10 L g33 vc L g12 vc L g32 g26 L g32 g24 L g31 g24 L g31 g25 Z M g31 g25 L g32 g26 M g33 vc L g28 vc M g29 g10 L g29 g27 L g30 g27 L g30 g10|- M l t L r t L r b L l b Z',
};

const FLAGS: Readonly<Record<string, Readonly<Record<string, string>>>> = { '-': { fill: 'none' }, '!': { stroke: '0' }, '+': { fill: 'lightenLess' }, '++': { fill: 'lighten' }, '~': { fill: 'darkenLess' }, '~~': { fill: 'darken' } };
const STEPS: Readonly<Record<string, readonly [name: string, points: number]>> = { M: ['a:moveTo', 1], L: ['a:lnTo', 1], C: ['a:cubicBezTo', 3], Q: ['a:quadBezTo', 2], A: ['a:arcTo', 0], Z: ['a:close', 0] };
function pathOf(text: string): XmlElement {
	const words = text.trim().split(' ');
	const attributes: Record<string, string> = {};
	let i = 0;
	for (; words[i] !== 'M'; i++) {
		const [w, h] = words[i]!.split('x');
		Object.assign(attributes, h ? { w, h } : FLAGS[words[i]!]);
	}
	const steps: XmlElement[] = [];
	while (i < words.length) {
		const [name, count] = STEPS[words[i++]!]!;
		if (name === 'a:arcTo') {
			const [wR, hR, stAng, swAng] = words.slice(i, (i += 4));
			steps.push(element(name, { wR, hR, stAng, swAng }));
		} else steps.push(element(name, {}, Array.from({ length: count }, () => element('a:pt', { x: words[i++], y: words[i++] }))));
	}
	return element('a:path', attributes, steps);
}
/** The shape as an outline of its own (`a:custGeom`). */
function geometryOf(name: string, adjustments: ReadonlyMap<string, number>): XmlElement {
	const [guides = '', ...paths] = PATHS[name]!.split('|');
	const list = guides.split(';').filter(Boolean).map((guide) => {
		const [key = '', formula = ''] = guide.split('=');
		return element('a:gd', { name: key, fmla: formula.includes(' ') ? formula : `val ${adjustments.get(key) ?? formula}` });
	});
	return element('a:custGeom', {}, [element('a:gdLst', {}, list), element('a:pathLst', {}, paths.map(pathOf))]);
}
/** Presets that are another one seen in a mirror (`x`, `y`) or with its sides exchanged (`turn`). */
const TURNED: Readonly<Record<string, readonly [of: string, way: 'x' | 'y' | 'turn' | 'turn y']>> = {
	curvedLeftArrow: ['curvedRightArrow', 'x'], curvedDownArrow: ['curvedRightArrow', 'turn'], curvedUpArrow: ['curvedRightArrow', 'turn y'], ellipseRibbon2: ['ellipseRibbon', 'y'],
};
/** Outline of a preset; undefined for one that is not known here. */
export function pathOutline(name: string, adjustments: ReadonlyMap<string, number>, width: number, height: number): Outline[] | undefined {
	if (Object.hasOwn(PATHS, name)) return customOutline(geometryOf(name, adjustments), width, height);
	const [of, way] = (Object.hasOwn(TURNED, name) && TURNED[name]) || [];
	if (!of || !way) return undefined;
	const turned = way.startsWith('turn');
	return customOutline(geometryOf(of, adjustments), turned ? height : width, turned ? width : height)?.map((item) => ({
		...item,
		points: item.points.map(([x, y]) => (way === 'x' ? [width - x, y] : way === 'y' ? [x, height - y] : way === 'turn' ? [y, x] : [y, height - x])),
	}));
}
export const pathPresets: readonly string[] = Object.freeze([...Object.keys(PATHS), ...Object.keys(TURNED)]);
