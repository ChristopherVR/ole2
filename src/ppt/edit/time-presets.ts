/**
 * The steps of PowerPoint's preset entrance, exit and emphasis effects, in a
 * compact notation that {@link module:ppt/edit/time-nodes} turns into records.
 *
 * Each line is one step: `[{time filter}]duration[+delay][~|-][<accel][>decel][&] behaviour`,
 * where `~` keeps the end state, `-` removes it and `&` plays back in reverse.
 * Behaviours: `v`/`h` show and hide, `f`/`o` filter in and out, `a` animate a
 * value over time, `r` from-to, `b` by, `n` to, `s` set, `c` colour, `l` change
 * hue, saturation and luminance, `q` rotate, `z` scale and `m` move on a path.
 * `@3:.5` lines set the easing of the whole effect; `!0` and `!1` its end state.
 *
 * Showing the shape first and hiding it last is left out here.
 *
 * @module ppt/edit/time-presets
 */

import type { PptEffectDirection } from './time-nodes.js';

export interface MotionPreset {
	id: number;
	/** Direction numbers in the time tree and in the older record; the first one is the default. */
	ways?: Partial<Record<PptEffectDirection, readonly [number, number]>>;
	/** Directions of the exit where they differ. */
	leaveWays?: Partial<Record<PptEffectDirection, readonly [number, number]>>;
	/** Effect and direction in the older record. */
	old?: number;
	oldWay?: number;
	enter: string | ((way: PptEffectDirection, spokes: number) => string);
	leave: string | ((way: PptEffectDirection, spokes: number) => string);
}

const SETTLE = '{0, 0; 0.125,0.2665; 0.25,0.4; 0.375,0.465; 0.5,0.5;  0.625,0.535; 0.75,0.6; 0.875,0.7335; 1,1}';
const cardinal = (bottom: number, left: number, right: number, top: number) => ({ bottom: [4, bottom], left: [8, left], right: [2, right], top: [1, top] }) as const;
const CORNERS = { bottomLeft: [12, 6], bottomRight: [6, 7], topLeft: [9, 4], topRight: [3, 5] } as const;
const across = (horizontal: number, vertical: number) => ({ horizontal: [10, horizontal], vertical: [5, vertical] }) as const;
const named = (what: (way: PptEffectDirection, spokes: number) => string, duration = 500): Pick<MotionPreset, 'enter' | 'leave'> => ({
	enter: (way, spokes) => `${duration} f|${what(way, spokes)}`,
	leave: (way, spokes) => `${duration} o|${what(way, spokes)}`,
});
/** Fly and crawl: from outside the slide, or to it. */
const outside = (size: string, way: PptEffectDirection): readonly [string, string] => {
	const side = way.toLowerCase();
	return [
		side.includes('left') ? `0-${size}w/2` : side.includes('right') ? `1+${size}w/2` : `${size}x`,
		side.includes('top') ? `0-${size}h/2` : side.includes('bottom') ? `1+${size}h/2` : `${size}y`,
	];
};
const travel = (duration: number): Pick<MotionPreset, 'enter' | 'leave'> => ({
	enter: (way) => {
		const [x, y] = outside('#ppt_', way);
		return `${duration}~ a+|ppt_x|0=${x}|1000=#ppt_x\n${duration}~ a+|ppt_y|0=${y}|1000=#ppt_y`;
	},
	leave: (way) => {
		const [x, y] = outside('ppt_', way);
		return `${duration} a+|ppt_x|0=ppt_x|1000=${x}\n${duration} a+|ppt_y|0=ppt_y|1000=${y}`;
	},
});
/** Radial wipes. */
const radial = (id: number, shape: string, inside: number, outsideKind: number): MotionPreset => ({
	id,
	ways: { in: [16, inside], out: [32, 0] },
	old: outsideKind,
	...named((way) => `${shape}(${way})`, 2000),
});
const PEEK = { bottom: ['y', '+', 'h', 'up', 'down'], left: ['x', '-', 'w', 'right', 'left'], right: ['x', '+', 'w', 'left', 'right'], top: ['y', '-', 'h', 'down', 'up'] } as const;
const peek = (way: PptEffectDirection) => PEEK[way as keyof typeof PEEK];
const sizes = (width: string, height: string, inward: boolean): string =>
	inward ? `500~ a|ppt_w|0=${width}|1000=#ppt_w\n500~ a|ppt_h|0=${height}|1000=#ppt_h` : `500 a|ppt_w|0=ppt_w|1000=${width}\n500 a|ppt_h|0=ppt_h|1000=${height}`;
/** Size that makes a shape as large as the slide allows. */
const large = (size: string): string => `(6*min(max(${size}w*${size}h,.3),1)-7.4)/-.7`;
const stretch = (way: PptEffectDirection, inward: boolean): string => {
	const size = inward ? '#ppt_' : 'ppt_';
	const upright = way === 'top' || way === 'bottom';
	const step = (name: string, away: string): string => (inward ? `500~ a|ppt_${name}|0=${away}|1000=${size}${name}` : `500 a|ppt_${name}|0=${size}${name}|1000=${away}`);
	const lines = [step('w', upright ? `${size}w` : '=0'), step('h', upright ? '=0' : `${size}h`)];
	if (way === 'horizontal') return lines.join('\n');
	const x = upright ? `${size}x` : `${size}x${way === 'left' ? '-' : '+'}${size}w/2`;
	const y = upright ? `${size}y${way === 'top' ? '-' : '+'}${size}h/2` : `${size}y`;
	return [step('x', x), step('y', y), ...lines].join('\n');
};
const keys = (count: number, value: (t: number) => string): string =>
	Array.from({ length: count + 1 }, (_, i) => `${(i * 1000) / count}=${value(i / count)}`).join('|');
/** Turn a shape about its axis by shrinking and mirroring one of its sizes. */
const swing = (name: string): string =>
	keys(20, (t) => {
		const factor = Math.round(Math.cos(2.5 * Math.PI * t) * 100) / 100;
		return factor === 0 ? '=0' : factor === 1 ? name : factor === -1 ? `-${name}` : `${factor}*${name}`;
	});
const SWIVEL = (way: PptEffectDirection): readonly [string, string] => (way === 'vertical' ? ['h', 'w'] : ['w', 'h']);
const offset = (value: number, name: string): string => {
	const rounded = Math.round(value * 10000) / 10000;
	return rounded ? `${name}+${rounded}` : name;
};
/** Half a circle, as offsets from the start. */
const half = (name: string, rise: (t: number) => number): string => keys(20, (t) => offset(0.155 * rise(t), name));
const twist = (name: string, first: string, second: string): string =>
	keys(20, (t) => (t === 0 ? name : `${name}-${t.toFixed(4)}*(ppt_x*${first === 'cos' ? Math.cos(t * 2 * Math.PI).toFixed(4) : Math.sin(t * 2 * Math.PI).toFixed(4)}${second === 'sin' ? '+' : '-'}(1-ppt_y)*${(second === 'sin' ? Math.sin(t * 2 * Math.PI) : Math.cos(t * 2 * Math.PI)).toFixed(4)})`));

export const PRESETS = {
	appear: { id: 1, enter: '', leave: '' },
	fly: { id: 2, ways: { ...cardinal(3, 0, 2, 1), ...CORNERS }, old: 12, ...travel(500) },
	blinds: { id: 3, ways: across(1, 0), old: 2, ...named((way) => `blinds(${way})`) },
	box: { ...radial(4, 'box', 1, 11) },
	checkerboard: { id: 5, ways: across(0, 1), old: 3, ...named((way) => `checkerboard(${way === 'vertical' ? 'down' : 'across'})`) },
	circle: { ...radial(6, 'circle', 0, 27) },
	crawl: { id: 7, ways: { ...cardinal(15, 12, 14, 13), bottomLeft: [12, 0], bottomRight: [6, 0], topLeft: [9, 0], topRight: [3, 0] }, old: 12, ...travel(5000) },
	diamond: { ...radial(8, 'diamond', 0, 17) },
	peek: {
		id: 12,
		ways: cardinal(9, 8, 10, 11),
		old: 12,
		enter: (way) => {
			const [axis, sign, size, wipe] = peek(way);
			return `500 a+|ppt_${axis}|0=#ppt_${axis}${sign}#ppt_${size}*1.125000|1000=#ppt_${axis}\n500 f|wipe(${wipe})`;
		},
		leave: (way) => {
			const [axis, sign, size, , wipe] = peek(way);
			return `500 a+|ppt_${axis}|0=#ppt_${axis}|1000=#ppt_${axis}${sign}#ppt_${size}*1.125000\n500 o|wipe(${wipe})`;
		},
	},
	plus: { ...radial(13, 'plus', 0, 18) },
	randomBars: { id: 14, ways: across(0, 1), old: 8, ...named((way) => `randombar(${way})`) },
	spiral: {
		id: 15,
		old: 12,
		oldWay: 28,
		enter: `1000~ a|ppt_w|0==0|1000=#ppt_w
1000~ a|ppt_h|0==0|1000=#ppt_h
1000~ a|ppt_x|0==0@#ppt_x+(cos(-2*pi*(1-$))*-#ppt_x-sin(-2*pi*(1-$))*(1-#ppt_y))*(1-$)|1000==1
1000~ a|ppt_y|0==0@#ppt_y+(sin(-2*pi*(1-$))*-#ppt_x+cos(-2*pi*(1-$))*(1-#ppt_y))*(1-$)|1000==1`,
		leave: `1000 a|ppt_w|0=ppt_w|1000==0\n1000 a|ppt_h|0=ppt_h|1000==0\n1000 a|ppt_x|${twist('ppt_x', 'cos', 'sin')}\n1000 a|ppt_y|${twist('ppt_y', 'sin', 'cos')}`,
	},
	split: {
		id: 16,
		ways: { verticalIn: [21, 3], verticalOut: [37, 2], horizontalIn: [26, 1], horizontalOut: [42, 0] },
		old: 13,
		...named((way) => `barn(${way.endsWith('In') ? 'in' : 'out'}${way.startsWith('vertical') ? 'Vertical' : 'Horizontal'})`),
	},
	stretch: {
		id: 17,
		ways: { horizontal: [10, 22], ...cardinal(26, 23, 25, 24) },
		old: 12,
		enter: (way) => stretch(way, true),
		leave: (way) => stretch(way, false),
	},
	strips: {
		id: 18,
		ways: CORNERS,
		old: 9,
		...named((way) => `strips(${way.startsWith('top') ? 'up' : 'down'}${way.endsWith('Left') ? 'Left' : 'Right'})`),
	},
	swivel: {
		id: 19,
		ways: { horizontal: [10, 27], vertical: [5, 0] },
		old: 12,
		enter: (way) => {
			const [turned, still] = SWIVEL(way);
			const steps = [`5000~ a|ppt_${turned}|0==0@#ppt_${turned}*sin(2.5*pi*$)|1000==1`, `5000~ a|ppt_${still}|0=#ppt_${still}|1000=#ppt_${still}`];
			return (way === 'vertical' ? steps.reverse() : steps).join('\n');
		},
		leave: (way) => {
			const [turned, still] = SWIVEL(way);
			return `5000 a|ppt_${still}|0=ppt_${still}|1000=ppt_${still}\n5000 a|ppt_${turned}|${swing(`ppt_${turned}`)}`;
		},
	},
	wheel: { id: 21, old: 26, oldWay: 1, ...named((_, spokes) => `wheel(${spokes})`, 2000) },
	wipe: { id: 22, ways: cardinal(1, 2, 0, 3), old: 10, ...named((way) => `wipe(${way === 'top' ? 'up' : way === 'bottom' ? 'down' : way})`) },
	zoom: {
		id: 23,
		ways: { in: [16, 16], inSlightly: [272, 17], inCenter: [528, 20], out: [32, 18], outSlightly: [288, 19], outBottom: [36, 21] },
		leaveWays: { out: [32, 0], outSlightly: [288, 0], outCenter: [544, 0], in: [16, 0], inSlightly: [272, 0], inBottom: [20, 0] },
		old: 12,
		enter: (way) => {
			const by: Partial<Record<PptEffectDirection, string>> = { out: '4*', inSlightly: '2/3*', outSlightly: '4/3*', outBottom: `${large('#ppt_')}*` };
			const factor = by[way];
			const place = way === 'inCenter' ? ['=.5', '=.5'] : way === 'outBottom' ? ['=.5', `1+${factor}#ppt_h/2`] : undefined;
			return `${sizes(factor ? `${factor}#ppt_w` : '=0', factor ? `${factor}#ppt_h` : '=0', true)}${place ? `\n500~ a|ppt_x|0=${place[0]}|1000=#ppt_x\n500~ a|ppt_y|0=${place[1]}|1000=#ppt_y` : ''}`;
		},
		leave: (way) => {
			const by: Partial<Record<PptEffectDirection, string>> = { in: '4*', outSlightly: '2/3*', inSlightly: '4/3*', inBottom: `${large('ppt_')}*` };
			const factor = by[way];
			const more = way === 'outCenter' ? '\n500 a|ppt_x|0=ppt_x|1000==.5\n500 a|ppt_y|0=ppt_y|1000==.5' : way === 'inBottom' ? `\n500 a|ppt_y|0=ppt_y|1000=1+${factor}ppt_h/2` : '';
			return `${sizes(factor ? `${factor}ppt_w` : '=0', factor ? `${factor}ppt_h` : '=0', false)}${more}`;
		},
	},
	bounce: {
		id: 26,
		enter: `580+0 f|wipe(down)
{0,0; 0.14,0.36; 0.43,0.73; 0.71,0.91; 1.0,1.0}1822+0 a|ppt_x|0=#ppt_x-0.25|1000=#ppt_x
{0.0,0.0; 0.25,0.07; 0.50,0.2; 0.75,0.467; 1.0,1.0}664+0 a|ppt_y|0==.5@#ppt_y-sin(pi*$)/3|1000==1
${SETTLE}664+664 a|ppt_y|0==0@#ppt_y-sin(pi*$)/9|1000==1
${SETTLE}332+1324 a|ppt_y|0==0@#ppt_y-sin(pi*$)/27|1000==1
${SETTLE}164+1656 a|ppt_y|0==0@#ppt_y-sin(pi*$)/81|1000==1
26+650 z4|100,100,0,0,100,60
166+676>.5 z4|100,100,0,0,100,100
26+1312 z4|100,100,0,0,100,80
166+1338>.5 z4|100,100,0,0,100,100
26+1642 z4|100,100,0,0,100,90
166+1668>.5 z4|100,100,0,0,100,100
26+1808 z4|100,100,0,0,100,95
166+1834>.5 z4|100,100,0,0,100,100`,
		leave: `180+1820<.5 o|wipe(down)
{0,0; 0.14,0.31; 0.43,0.73; 0.71,0.91; 1.0,1.0}1822+0 a|ppt_x|0=ppt_x|1000=#ppt_x+0.25
178+1822 a|ppt_x|0=ppt_x|1000=ppt_x
{0.0,0.0;0.25,0.07;0.50,0.2;0.75,0.467;1.0,1.0}664+0 a|ppt_y|0=ppt_y|50=ppt_y+0.026|100=ppt_y+0.052|150=ppt_y+0.078|200=ppt_y+0.103|300=ppt_y+0.151|400=ppt_y+0.196|500=ppt_y+0.236|600=ppt_y+0.270|700=ppt_y+0.297|800=ppt_y+0.317|900=ppt_y+0.329|1000=ppt_y+0.333
${SETTLE}664+664 a|ppt_y|0=ppt_y|100=ppt_y-0.034|200=ppt_y-0.065|300=ppt_y-0.090|400=ppt_y-0.106|500=ppt_y-0.111|600=ppt_y-0.106|700=ppt_y-0.090|800=ppt_y-0.065|900=ppt_y-0.034|1000=ppt_y
${SETTLE}332+1324 a|ppt_y|0=ppt_y|100=ppt_y-0.011|200=ppt_y-0.022|300=ppt_y-0.030|400=ppt_y-0.035|500=ppt_y-0.037|600=ppt_y-0.035|700=ppt_y-0.030|800=ppt_y-0.022|900=ppt_y-0.011|1000=ppt_y
${SETTLE}164+1656 a|ppt_y|0=ppt_y|100=ppt_y-0.004|200=ppt_y-0.007|300=ppt_y-0.010|400=ppt_y-0.012|500=ppt_y-0.0123|600=ppt_y-0.012|700=ppt_y-0.010|800=ppt_y-0.007|900=ppt_y-0.004|1000=ppt_y
180+1820<.5 a|ppt_y|0=ppt_y|1000=ppt_y+ppt_h
26+620 z4|100,100,0,0,100,60
166+646>.5 z4|100,100,0,0,100,100
26+1312 z4|100,100,0,0,100,80
166+1338>.5 z4|100,100,0,0,100,100
26+1642 z4|100,100,0,0,100,90
166+1668>.5 z4|100,100,0,0,100,100
26+1808 z4|100,100,0,0,100,95
166+1834>.5 z4|100,100,0,0,100,100`,
	},
	centerRevolve: {
		id: 43,
		enter: `100 f|fade
400~ a|ppt_x|0=#ppt_x|1000=#ppt_x
400~ a|ppt_y|0=#ppt_y+0.31|1000=#ppt_y+0.31
600+400~>.5 a|ppt_x|${half('#ppt_x', (t) => Math.sin(t * Math.PI))}
600+400~>.5 a|ppt_y|${half('#ppt_y', (t) => 1 + Math.cos(t * Math.PI))}`,
		leave: `600+0>.5 a|ppt_x|${half('ppt_x', (t) => Math.sin(t * Math.PI))}
400+600 a|ppt_x|0=ppt_x|1000=ppt_x
600+0>.5 a|ppt_y|${half('ppt_y', (t) => 1 - Math.cos(t * Math.PI))}
400+600 a|ppt_y|0=ppt_y|1000=ppt_y
100+900 o|fade`,
	},
	fadedSwivel: {
		id: 45,
		enter: `2000 f|fade
2000~ a|ppt_w|0==0@#ppt_w*sin(2.5*pi*$)|1000==1
2000~ a|ppt_h|0=#ppt_h|1000=#ppt_h`,
		leave: `2000 o|fade\n2000 a|ppt_w|${swing('ppt_w')}\n2000 a|ppt_h|0=ppt_h|1000=ppt_h`,
	},
	fadedZoom: {
		id: 53,
		ways: { in: [16, 0], inCenter: [528, 0] },
		leaveWays: { out: [32, 0], outCenter: [544, 0] },
		enter: (way) => `${sizes('=0', '=0', true)}\n500 f|fade${way === 'inCenter' ? '\n500~ a|ppt_x|0==.5|1000=#ppt_x\n500~ a|ppt_y|0==.5|1000=#ppt_y' : ''}`,
		leave: (way) => `${sizes('=0', '=0', false)}\n500 o|fade${way === 'outCenter' ? '\n500 a|ppt_x|0=ppt_x|1000==.5\n500 a|ppt_y|0=ppt_y|1000==.5' : ''}`,
	},
	dissolve: {
		id: 9,
		old: 5,
		enter: `500 f|dissolve`,
		leave: `500 o|dissolve`,
	},
	fade: {
		id: 10,
		enter: `500 f|fade`,
		leave: `500 o|fade`,
	},
	flashOnce: {
		id: 11,
		old: 14,
		enter: `1000+0 v`,
		leave: `1000 ad|style.visibility|0=hidden|500=visible`,
	},
	wedge: {
		id: 20,
		old: 19,
		enter: `2000 f|wedge`,
		leave: `2000 o|wedge`,
	},
	randomEffects: {
		id: 24,
		old: 1,
		enter: `1~ n||`,
		leave: `1 n||`,
	},
	boomerang: {
		id: 25,
		enter: `500+0~>.5 a|style.rotation|0==-90|1000==0
500+0~>.5 a|ppt_w|0=#ppt_w|1000=#ppt_w*.05
500+500~<.5 a|ppt_w|0=#ppt_w*.05|1000=#ppt_w
1000~ a|ppt_h|0=#ppt_h|1000=#ppt_h
500+0~>.5 a|ppt_x|0=#ppt_x+.4|1000=#ppt_x
500+0~>.5 a|ppt_y|0=#ppt_y-.2|1000=#ppt_y+.1
500+500~<.5 a|ppt_y|0=#ppt_y+.1|1000=#ppt_y
1000+0>.5 f|fade`,
		leave: `1000+0<.5 o|fade
500+0<.5 a|ppt_y|0=ppt_y|1000=ppt_y+.1
500+500>.5 a|ppt_y|0=ppt_y|1000=ppt_y-.1
500+500<.5 a|ppt_x|0=ppt_x|1000=ppt_x+.4
1000 a|ppt_h|0=ppt_h|1000=ppt_h
500+0<.5 a|ppt_w|0=ppt_w|1000=ppt_w*.05
500+500>.5 a|ppt_w|0=ppt_w|1000=ppt_w/.05
500+500<.5 a|style.rotation|0==0|1000==-90`,
	},
	colorReveal: {
		id: 27,
		enter: `80 act|style.color|0=$c|500=$d
80 ac|fillcolor|0=$c|500=$d
80 s|fill.type|solid`,
		leave: `80 act|style.color|0=$d|500=$c
80 ac|fillcolor|0=$d|500=$c
80 s|fill.type|solid`,
	},
	credits: {
		id: 28,
		enter: `15000~ a|ppt_x|0=#ppt_x|1000=#ppt_x
15000~ a|ppt_y|0=#ppt_y+1|1000=#ppt_y-1`,
		leave: `15000 a|ppt_x|0=ppt_x|1000=ppt_x
15000 a|ppt_y|0=ppt_y-1|1000=ppt_y+1`,
	},
	easeIn: {
		id: 29,
		enter: `1000~ a|ppt_x|0=#ppt_x-.2|1000=#ppt_x
1000~ a|ppt_y|0=#ppt_y|1000=#ppt_y
1000 f|wipe(right)|gradientSize: 0.1`,
		leave: `1000 a|ppt_x|0=ppt_x|1000=ppt_x-.2
1000 a|ppt_y|0=ppt_y|1000=ppt_y
1000 o|fade`,
	},
	float: {
		id: 30,
		enter: `800>1 f|fade
800~>1 a|style.rotation|0==-90|1000==0
800~>1 a|ppt_x|0=#ppt_x+0.4|1000=#ppt_x-0.05
800~>1 a|ppt_y|0=#ppt_y-0.4|1000=#ppt_y+0.1
200+800~<1 a|ppt_x|0=#ppt_x-0.05|1000=#ppt_x
200+800~<1 a|ppt_y|0=#ppt_y+0.1|1000=#ppt_y`,
		leave: `800+200<1 o|fade
800+200<1 a|style.rotation|0==0|1000==-90
200>1 a|ppt_x|0=ppt_x|1000=ppt_x-0.05
200>1 a|ppt_y|0=ppt_y|1000=ppt_y+0.1
800+200<1 a|ppt_x|0=ppt_x|1000=ppt_x+0.4+0.05
800+200<1 a|ppt_y|0=ppt_y|1000=ppt_y-0.4-0.1`,
	},
	growAndTurn: {
		id: 31,
		enter: `1000~ a|ppt_w|0==0|1000=#ppt_w
1000~ a|ppt_h|0==0|1000=#ppt_h
1000~ a|style.rotation|0==90|1000==0
1000 f|fade`,
		leave: `1000 a|ppt_w|0=ppt_w|1000==0
1000 a|ppt_h|0=ppt_h|1000==0
1000 a|style.rotation|0==0|1000==90
1000 o|fade`,
	},
	lightSpeed: {
		id: 34,
		enter: `600+0~ r|ppt_x|(-#ppt_w/2)|(#ppt_x)
200+600~>.5& r|xshear|0|-1.0
200+600~>1& z6|100,100,100,100,80,100
200+600~>1& b*|ppt_x|(#ppt_h/3+#ppt_w*0.1)`,
		leave: `1000+0 r|ppt_x|(ppt_x)|(ppt_x+1)
200+0<.5 r|xshear|0|-1.0
800+200 s|xshear|-1.0`,
	},
	pinwheel: {
		id: 35,
		enter: `2000 f|fade
2000~ a|style.rotation|0==720|1000==0
2000~ a|ppt_h|0==0|1000=#ppt_h
2000~ a|ppt_w|0==0|1000=#ppt_w`,
		leave: `2000 o|fade
2000 a|style.rotation|0==0|1000==720
2000 a|ppt_h|0=ppt_h|1000==0
2000 a|ppt_w|0=ppt_w|1000==0`,
	},
	riseUp: {
		id: 37,
		enter: `1000 f|fade
1000~ a|ppt_x|0=#ppt_x|1000=#ppt_x
900~>1 a|ppt_y|0=#ppt_y+1|1000=#ppt_y-.03
100+900~<1 a|ppt_y|0=#ppt_y-.03|1000=#ppt_y`,
		leave: `1000 o|fade
1000 a|ppt_x|0=ppt_x|1000=ppt_x
100>1 a|ppt_y|0=ppt_y|1000=ppt_y-.03
900+100<1 a|ppt_y|0=ppt_y|1000=ppt_y+1`,
	},
	swish: {
		id: 38,
		enter: `@3:.5
455+0~ s|style.rotation|-45.0
455+455~ a|style.rotation|0==-45|699==45|1000==0
455+0~ a|ppt_y|0=#ppt_y-1|1000=#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)
156+455~>.5& a|ppt_y|0=#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)|1000=#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)-#ppt_h/2
136+864~ a|ppt_y|0=#ppt_y-(0.354*#ppt_w-0.172*#ppt_h)|1000=#ppt_y`,
		leave: `@3:.5
1000+0 a|style.rotation|0==0|1000==45
1000+0 a|ppt_y|0=ppt_y|1000=ppt_y+1`,
	},
	thinLine: {
		id: 39,
		enter: `@3:1
500~ a|ppt_h|0=#ppt_h/20|500=#ppt_h/20|1000=#ppt_h
500~ a|ppt_w|0=#ppt_w+.3|500=#ppt_w+.3|1000=#ppt_w
500~ a|ppt_x|0=#ppt_x-.3|500=#ppt_x|1000=#ppt_x
500~ a|ppt_y|0=#ppt_y|1000=#ppt_y`,
		leave: `@4:1
500 a|ppt_h|0=ppt_h|500=ppt_h/20|1000=ppt_h/20
500 a|ppt_w|0=ppt_w|500=ppt_w+.3|1000=ppt_w+.3
500 a|ppt_x|0=ppt_x|500=ppt_x|1000=ppt_x-.3
500 a|ppt_y|0=ppt_y|1000=ppt_y`,
	},
	unfold: {
		id: 40,
		enter: `1000 f|fade
1000~ a|ppt_x|0=#ppt_x-.1|1000=#ppt_x
1000~ a|ppt_y|0=#ppt_y|1000=#ppt_y`,
		leave: `1000 o|fade
1000 a|ppt_x|0=ppt_x|1000=ppt_x-.1
1000 a|ppt_y|0=ppt_y|1000=ppt_y`,
	},
	whip: {
		id: 41,
		enter: `500~ a|ppt_x|0=#ppt_x|500=#ppt_x+.1|1000=#ppt_x
500~ a|ppt_y|0=#ppt_y|1000=#ppt_y
500~ a|ppt_h|0=#ppt_h/10|500=#ppt_h+.01|1000=#ppt_h
500~ a|ppt_w|0=#ppt_w/10|500=#ppt_w+.01|1000=#ppt_w
{0,0; .5, 1; 1, 1}500 f|fade`,
		leave: `500 a|ppt_x|0=ppt_x|500=ppt_x+.1|1000=ppt_x
500 a|ppt_y|0=ppt_y|1000=ppt_y
500 a|ppt_h|0=ppt_h|500=ppt_h+.01|1000=ppt_h/10
500 a|ppt_w|0=ppt_w|500=ppt_w+.01|1000=ppt_w/10
{0,0; .5, 0; 1, 1}500 o|fade`,
	},
	ascend: {
		id: 42,
		enter: `1000 f|fade
1000~ a|ppt_x|0=#ppt_x|1000=#ppt_x
1000~ a|ppt_y|0=#ppt_y+.1|1000=#ppt_y`,
		leave: `1000 o|fade
1000 a|ppt_x|0=ppt_x|1000=ppt_x
1000 a|ppt_y|0=ppt_y|1000=ppt_y+.1`,
	},
	descend: {
		id: 47,
		enter: `1000 f|fade
1000~ a|ppt_x|0=#ppt_x|1000=#ppt_x
1000~ a|ppt_y|0=#ppt_y-.1|1000=#ppt_y`,
		leave: `1000 o|fade
1000 a|ppt_x|0=ppt_x|1000=ppt_x
1000 a|ppt_y|0=ppt_y|1000=ppt_y-.1`,
	},
	sling: {
		id: 48,
		enter: `@3:.5
1000~ a|style.rotation|0==90|800==90|800==90|1000==0
1000~ a|ppt_x|0==-1|500==.95|1000=#ppt_x
1000~ a|ppt_y|0=#ppt_y|1000=#ppt_y
1000 f|fade`,
		leave: `@4:.5
1000 a|style.rotation|0==0|200==90|200==90|1000==90
1000 a|ppt_x|0=ppt_x|500==.95|1000==-1
1000 a|ppt_y|0=ppt_y|1000=ppt_y
1000 o|fade`,
	},
	spinner: {
		id: 49,
		enter: `@4:1
500~ a|ppt_w|0==0|1000=#ppt_w
500~ a|ppt_h|0==0|1000=#ppt_h
500~ a|style.rotation|0==360|1000==0
500 f|fade`,
		leave: `@3:1
500 a|ppt_w|0=ppt_w|1000==0
500 a|ppt_h|0=ppt_h|1000==0
500 a|style.rotation|0==0|1000==360
500 o|fade`,
	},
	stretchy: {
		id: 50,
		enter: `@4:1
1000~ a|ppt_w|0=#ppt_w+.3|1000=#ppt_w
1000~ a|ppt_h|0=#ppt_h|1000=#ppt_h
1000 f|fade`,
		leave: `@3:1
1000 a|ppt_w|0=ppt_w|1000=ppt_w+.3
1000 a|ppt_h|0=ppt_h|1000=ppt_h
1000 o|fade`,
	},
	zip: {
		id: 51,
		enter: `770>1 f|fade
770>1 z6|100,100,10,10,200,450
1230+770~<1 z6|100,100,200,450,100,100
770~ s|ppt_x|(0.5)
1230+770~<1 r|ppt_x|(0.5)|(#ppt_x)
770~ s|ppt_y|(#ppt_y+0.4)
1230+770~<1 r|ppt_y|(#ppt_y+0.4)|(#ppt_y)`,
		leave: `770+1230<1 o|fade
770+1230<1 z6|100,100,200,450,10,10
1230>1 z6|100,100,100,100,200,450
1230>1 r|ppt_x|(ppt_x)|(0.5)
770+1230 r|ppt_x|(0.5)|(0.5)
1230>1 r|ppt_y|(ppt_y)|(ppt_y+0.4)
770+1230 r|ppt_y|(ppt_y)|(ppt_y)`,
	},
	arcUp: {
		id: 52,
		enter: `1000+0~>.5 z6|100,100,250,250,100,100
1000+0~>.5 m|M -0.46736 0.92887  C -0.37517 0.88508  -0.02552 0.75279  0.0908 0.66613  C  0.20747 0.57948  0.21649 0.50394  0.23177 0.40825  C 0.24705 0.31256  0.22118 0.15964   0.18264 0.09152  C 0.1441 0.02341  0.03802 0.0  0.0 0.0  
1000 f|fade`,
		leave: `1000+0<.5 z6|100,100,100,100,250,250
1000+0<.5 m|M 0.0000 0.0000 C 0.03802 0.0 0.1441 0.02341 0.1826 0.0915 C 0.22118 0.15964 0.24705 0.31256 0.2318 0.4083 C 0.21649 0.50394 0.20747 0.57948 0.0908 0.6661 C -0.02552 0.75279 -0.37517 0.88508 -0.4674 0.9289
1000 o|fade`,
	},
	glide: {
		id: 54,
		enter: `@3:1
500~ a|ppt_w|0=#ppt_w*0.05|1000=#ppt_w
500~ a|ppt_h|0=#ppt_h|1000=#ppt_h
500~ a|ppt_x|0=#ppt_x-.2|1000=#ppt_x
500~ a|ppt_y|0=#ppt_y|1000=#ppt_y
500 f|fade`,
		leave: `@4:1
500 a|ppt_w|0=ppt_w|1000=ppt_w*0.05
500 a|ppt_h|0=ppt_h|1000=ppt_h
500 a|ppt_x|0=ppt_x|1000=ppt_x-.2
500 a|ppt_y|0=ppt_y|1000=ppt_y
500 o|fade`,
	},
	expand: {
		id: 55,
		enter: `1000~ a|ppt_w|0=#ppt_w*0.70|1000=#ppt_w
1000~ a|ppt_h|0=#ppt_h|1000=#ppt_h
1000 f|fade`,
		leave: `1000 a|ppt_w|0=ppt_w|1000=ppt_w*0.70
1000 a|ppt_h|0=ppt_h|1000=ppt_h
1000 o|fade`,
	},
	flip: {
		id: 56,
		enter: `500+0~& bp|ppt_w|(-#ppt_w*2)
500+0~>.5& b|ppt_x|(#ppt_w*0.50)
1000+0~ r|ppt_y|(-#ppt_h/2)|(#ppt_y)
1000+0~ q|360`,
		leave: `500+0& rp|ppt_w|(ppt_w)|(-ppt_w*2)
500+0>.5& b|ppt_x|(ppt_w*0.50)
1000+0 r|ppt_y|(ppt_y)|(1+ppt_h/2)
1000+0 q|360`,
	},
	fold: {
		id: 58,
		enter: `@3:1
500~ a|ppt_w|0=#ppt_w*2.5|1000=#ppt_w
500~ a|ppt_h|0=#ppt_h*0.01|1000=#ppt_h
500~ a|ppt_x|0=#ppt_x|1000=#ppt_x
500~ a|ppt_y|0=#ppt_h+1|1000=#ppt_y
500 f|fade`,
		leave: `@4:1
500 a|ppt_w|0=ppt_w|1000=ppt_w*2.5
500 a|ppt_h|0=ppt_h|1000=ppt_h*0.01
500 a|ppt_x|0=ppt_x|1000=ppt_x
500 a|ppt_y|0=ppt_y|1000=ppt_h+1
500 o|fade`,
	},
} as const satisfies Record<string, MotionPreset>;

const HSL = (change: string): string => ['style.color', 'fillcolor', 'stroke.color'].map((name) => `500~ l${name === 'style.color' ? 't' : ''}|${name}|${change}`).concat('500~ s|fill.type|solid').join('\n');
export interface EmphasisPreset {
	id: number;
	/** What the caller chooses: `$c` is a colour, `$n` a number and `$f` a font name in the steps. */
	color?: true;
	font?: true;
	amount?: readonly [initial: number, low: number, high: number];
	/** Direction number PowerPoint gives the effect. */
	way?: number;
	steps: string;
}
/** Emphasis effects; transparency has records of its own. */
export const EMPHASIS_PRESETS = {
	fillColor: { id: 1, way: 2, color: true, steps: '2000~ c|fillcolor|$c\n2000~ s|fill.type|solid\n2000~ s|fill.on|true' },
	font: { id: 2, font: true, steps: '!0\n-1 st|style.fontFamily|$f' },
	fontColor: { id: 3, way: 2, color: true, steps: '2000~ ct|style.color|$c' },
	fontSize: { id: 4, way: 2, amount: [1.5, 0.05, 100], steps: '2000~ nt|style.fontSize|$n' },
	fontStyle: { id: 5, way: 1, steps: '!0\n-1 st|style.fontStyle|$i\n-1 st|style.fontWeight|$b\n-1 st|style.textDecorationUnderline|$u' },
	growShrink: { id: 6, amount: [150, 0, 10000], steps: '2000~ z1|$n,$n,0,0,100,100' },
	lineColor: { id: 7, way: 2, color: true, steps: '2000~ c|stroke.color|$c\n2000~ s|stroke.on|true' },
	spin: { id: 8, amount: [360, -36000, 36000], steps: '2000~ q|$n' },
	transparency: { id: 9, amount: [0.5, 0, 1], steps: '!0' },
	boldFlash: { id: 10, steps: '2000~ adt|style.fontWeight|0=normal|500=bold|600=normal|1000=normal' },
	blast: {
		id: 14,
		color: true,
		steps: `1900+100~ ct|style.color|$c
1900+100~ c|fillColor|$c
1900+100~ s|fill.type|solid
1900+100~ s|fill.on|true
200+0~ z6|100,100,100,100,100,5
200+200~ z6|100,100,100,5,120,150
600+1400~ z4|100,100,0,0,120,150`,
	},
	boldReveal: { id: 15, steps: '!0\n-1 st|style.fontWeight|bold' },
	brushOnColor: { id: 16, color: true, steps: '500~ st|style.color|$c\n500~ s|fillcolor|$c\n500~ s|fill.type|solid' },
	brushOnUnderline: { id: 18, steps: '500~ st|style.textDecorationUnderline|true' },
	colorBlend: { id: 19, color: true, steps: '500~ ct|style.color|$c\n500~ c|fillcolor|$c\n500~ s|fill.type|solid\n500~ s|fill.on|true' },
	colorWave: { id: 20, color: true, steps: '500~& st|style.color|$c\n500~& s|fillcolor|$c\n500~& s|fill.type|solid' },
	complementaryColor: { id: 21, steps: HSL('85,0,0') },
	complementaryColor2: { id: 22, steps: HSL('-85,0,0') },
	contrastingColor: { id: 23, steps: HSL('128,0,0') },
	darken: { id: 24, steps: HSL('0,-32,-64') },
	desaturate: { id: 25, steps: HSL('0,-180,0') },
	flashBulb: { id: 26, steps: '{0, 0; .2, .5; .8, .5; 1, 0}500 o|fade\n250~& z1|105,105,0,0,100,100' },
	flicker: { id: 27, color: true, steps: '!1\n250-& ct|style.color|$c\n250-& c|fillcolor|$c\n250-& s|fill.type|solid\n250-& s|fill.on|true' },
	growWithColor: { id: 28, color: true, amount: [1.5, 0.05, 100], steps: '500~ ct|style.color|$c\n500~ c|fillcolor|$c\n500~ s|fill.type|solid\n500~ nt|style.fontSize|$n' },
	lighten: { id: 30, steps: HSL('0,32,64') },
	styleEmphasis: { id: 31, color: true, steps: '!0\n500~ st|style.color|$c\n500~ st|style.fontStyle|italic\n500~ s|style.fontWeight|bold\n500~ s|style.textDecorationUnderline|true' },
	teeter: { id: 32, steps: '100+0~ q|2\n200+200~ q|-4\n200+400~ q|4\n200+600~ q|-4\n200+800~ q|2' },
	verticalGrow: {
		id: 33,
		color: true,
		steps: `!1
{0, 0; .33333, 1; 1, 1}1500+0~<.5& ct|style.color|$c
{0, 0; .33333, 1; 1, 1}1500+0~<.5& c|fillcolor|$c
3000~ s|fill.type|solid
3000~ s|fill.on|true
{0, 0; .33333, 1; 1, 1}1500+0~<.5& z6|100,100,100,100,100,140`,
	},
	wave: { id: 34, steps: '250+0~<.5>.5& m|M 0.0 0.0 L 0.0 -0.07213\n125+0~ q|25\n125+125~ q|-25\n125+250~ q|-25\n125+375~ q|25' },
	shimmer: { id: 36, steps: '250+0~& z4|100,100,0,0,80,100\n250+0~& b|ppt_x|(#ppt_w*0.10)\n250+0~& b|ppt_y|(-#ppt_w*0.10)\n250+0~& q|-8' },
} as const satisfies Record<string, EmphasisPreset>;
