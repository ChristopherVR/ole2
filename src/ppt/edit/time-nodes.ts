/**
 * Records of the animation time tree ([MS-PPT] 2.8.15 and following) and the
 * effects this package can create, in the form PowerPoint writes them.
 *
 * @module ppt/edit/time-nodes
 */

import { ByteWriter } from '../writer/byte-writer.js';
import { atom, childOf, childrenOf, container, patched, viewOf, type PptNode } from './record-node.js';
import { refuse } from './text-body.js';

export const TN = {
	node: 0xf144,
	nodeAtom: 0xf127,
	props: 0xf13d,
	variant: 0xf142,
	condition: 0xf125,
	conditionAtom: 0xf128,
	modifier: 0xf129,
	sequence: 0xf141,
	behavior: 0xf12a,
	behaviorAtom: 0xf133,
	names: 0xf13e,
	target: 0xf13c,
	visual: 0x2afb,
	slideTarget: 0x2b01,
	values: 0xf13f,
	time: 0xf143,
	animate: 0xf12b,
	animateAtom: 0xf134,
	color: 0xf12c,
	colorAtom: 0xf135,
	effect: 0xf12d,
	effectAtom: 0xf136,
	rotate: 0xf12f,
	rotateAtom: 0xf138,
	scale: 0xf130,
	scaleAtom: 0xf139,
	set: 0xf131,
	setAtom: 0xf13a,
} as const;
/** Property numbers of a time node. */
export const VAR = { effectId: 9, direction: 10, effectClass: 11, group: 19, nodeType: 20 } as const;
export const NODE_TYPE = { click: 1, with: 2, after: 3, mainSequence: 4, interactive: 5, root: 9 } as const;
const DURATION = 24;
const DELAY = 12;

const words = (...values: number[]): Uint8Array => {
	const w = new ByteWriter();
	for (const value of values) w.i32(value);
	return w.toBytes();
};
export const integer = (instance: number, value: number): PptNode =>
	atom(TN.variant, new ByteWriter().u8(1).i32(value).toBytes(), instance);
const float = (value: number): Uint8Array => {
	const bytes = new Uint8Array(4);
	viewOf(bytes).setFloat32(0, value, true);
	return bytes;
};
const text = (value: string, instance = 0): PptNode =>
	atom(TN.variant, new ByteWriter().u8(3).utf16(`${value}\0`).toBytes(), instance);

/** Timing of a node: kind 0 runs its children together, 1 in sequence, 3 is a behaviour. */
export function timeNode(options: { kind?: number; restart?: number; fill?: number; duration?: number; flags: number }, props: PptNode[], children: PptNode[]): PptNode {
	const { kind = 0, restart = 0, fill = 0, duration = 0, flags } = options;
	return container(
		TN.node,
		[
			atom(TN.nodeAtom, words(0, restart, kind, fill, 0, 0, duration, flags)),
			container(TN.props, props),
			...children,
		],
		1,
	);
}
export const condition = (instance: number, values: readonly [number, number, number, number], target?: PptNode): PptNode =>
	container(TN.condition, [atom(TN.conditionAtom, words(...values)), ...(target ? [container(TN.target, [target])] : [])], instance);
export const startAfter = (delay: number): PptNode => condition(1, [0, 0, 0, delay]);

export function variant(props: PptNode | undefined, id: number): number | undefined {
	const data = props?.children?.find((node) => node.type === TN.variant && node.instance === id)?.data;
	return data?.length === 5 && data[0] === 1 ? viewOf(data).getInt32(1, true) : undefined;
}
export const nodeVariant = (node: PptNode, id: number): number | undefined => variant(childOf(node, TN.props), id);
export function setVariant(node: PptNode, id: number, value: number): void {
	const props = childOf(node, TN.props) ?? refuse('Animation has no properties');
	const old = props.children!.findIndex((item) => item.type === TN.variant && item.instance === id);
	if (old < 0) props.children!.push(integer(id, value));
	else props.children![old] = integer(id, value);
}
const startAtom = (node: PptNode): PptNode | undefined => {
	const start = childrenOf(node, TN.condition).find((item) => item.instance === 1);
	const data = start && childOf(start, TN.conditionAtom);
	return data?.data?.length === 16 ? data : undefined;
};
export const delayOf = (node: PptNode): number => {
	const start = startAtom(node);
	return start ? Math.max(0, viewOf(start.data!).getInt32(DELAY, true)) : 0;
};
export function setDelay(node: PptNode, delay: number): void {
	patched(startAtom(node) ?? refuse('Animation has no start condition'), (view) => view.setInt32(DELAY, delay, true));
}
const ownDuration = (node: PptNode): number => {
	const data = childOf(node, TN.nodeAtom)?.data;
	return data?.length === 32 ? viewOf(data).getInt32(DURATION, true) : 0;
};
/** Milliseconds an effect runs; a set to a value takes one, which does not count. */
export function durationOf(effect: PptNode): number {
	return childrenOf(effect, TN.node).reduce((end, node) => {
		const own = ownDuration(node);
		return own <= 1 ? end : Math.max(end, delayOf(node) + own);
	}, 0);
}
/** Stretch the parts of an effect to a new total. */
export function setDuration(effect: PptNode, duration: number): void {
	const old = durationOf(effect);
	if (!old) refuse('This animation effect has no duration');
	for (const node of childrenOf(effect, TN.node)) {
		const own = ownDuration(node);
		const delay = delayOf(node);
		// The step that hides a shape comes just before the end.
		if (own <= 1) {
			if (delay) setDelay(node, delay === old - 1 ? duration - 1 : Math.round((delay * duration) / old));
			continue;
		}
		if (delay) setDelay(node, Math.round((delay * duration) / old));
		patched(childOf(node, TN.nodeAtom)!, (view) => view.setInt32(DURATION, Math.max(2, Math.round((own * duration) / old)), true));
	}
}

export const EFFECT_CLASSES = ['entrance', 'exit', 'emphasis'] as const;
export type PptEffectClass = (typeof EFFECT_CLASSES)[number];
export type PptEffectDirection =
	| 'top'
	| 'right'
	| 'bottom'
	| 'left'
	| 'topLeft'
	| 'topRight'
	| 'bottomLeft'
	| 'bottomRight'
	| 'horizontal'
	| 'vertical'
	| 'horizontalIn'
	| 'horizontalOut'
	| 'verticalIn'
	| 'verticalOut';
/** Effect number, directions with their numbers, and the older record's effect and direction numbers. */
interface Motion {
	id: number;
	directions: Partial<Record<PptEffectDirection, readonly [number, number]>>;
	old: number;
	oldWay?: number;
}
const SIDES = { bottom: [4, 3], top: [1, 1], left: [8, 0], right: [2, 2] } as const;
export const MOTIONS = {
	appear: { id: 1, directions: {}, old: 0 },
	fly: {
		id: 2,
		directions: { ...SIDES, topLeft: [9, 4], topRight: [3, 5], bottomLeft: [12, 6], bottomRight: [6, 7] },
		old: 12,
	},
	blinds: { id: 3, directions: { horizontal: [10, 1], vertical: [5, 0] }, old: 2 },
	dissolve: { id: 9, directions: {}, old: 5 },
	fade: { id: 10, directions: {}, old: 0 },
	split: {
		id: 16,
		directions: { verticalIn: [21, 3], verticalOut: [37, 2], horizontalIn: [26, 1], horizontalOut: [42, 0] },
		old: 13,
	},
	wipe: { id: 22, directions: { bottom: [4, 1], top: [1, 3], left: [8, 2], right: [2, 0] }, old: 10 },
	zoom: { id: 23, directions: {}, old: 12, oldWay: 16 },
} as const satisfies Record<string, Motion>;
export const EMPHASES = { fillColor: 1, growShrink: 6, spin: 8, transparency: 9, boldFlash: 10, teeter: 32 } as const;
export type PptMotionEffect = keyof typeof MOTIONS;
export type PptEmphasisEffect = keyof typeof EMPHASES;

const FLAGS = 0x19;
const FILTER_FLAGS = 0x18;
const HOLD = 3;
type Behavior = { type: number; own: PptNode[]; names?: readonly string[]; additive?: boolean; nameProps?: PptNode[]; props?: PptNode[] };
/** One behaviour node acting on a target. */
function step(target: PptNode, duration: number, behavior: Behavior, options: { delay?: number; fill?: number; flags?: number } = {}): PptNode {
	const { type, own, names, additive, nameProps = [], props } = behavior;
	return timeNode({ kind: 3, fill: options.fill ?? HOLD, duration, flags: options.flags ?? FLAGS }, [], [
		container(type, [
			...own,
			container(TN.behavior, [
				atom(TN.behaviorAtom, words((names ? 4 : 0) | (additive ? 1 : 0), 0, 0, 0)),
				...(names ? [container(TN.names, [...names.map((name) => text(name)), ...nameProps], 1)] : []),
				...(props ? [container(TN.props, props)] : []),
				container(TN.target, [target]),
			]),
		]),
		...(options.delay === undefined ? [] : [startAfter(options.delay)]),
	]);
}
const setTo = (target: PptNode, name: string, value: string, duration: number, options: { delay?: number; fill?: number } = {}, kind = 1): PptNode =>
	step(target, duration, { type: TN.set, own: [atom(TN.setAtom, words(kind === 3 ? 3 : 1, kind === 3 ? 0 : 1)), text(value, 1)], names: [name] }, options);
type Key = readonly [number, string | number];
const animate = (target: PptNode, name: string, keys: readonly Key[], duration: number, fill: number, additive: boolean, how: readonly [number, number, number] = [1, 0x38, 1], nameProps?: PptNode[]): PptNode =>
	step(
		target,
		duration,
		{
			type: TN.animate,
			own: [
				atom(TN.animateAtom, words(...how)),
				container(
					TN.values,
					keys.flatMap(([at, value]) => [
						atom(TN.time, words(at)),
						typeof value === 'string' ? text(value) : atom(TN.variant, new ByteWriter().u8(2).bytes(float(value)).toBytes()),
						text('', 1),
					]),
				),
			],
			names: [name],
			additive,
			...(nameProps ? { nameProps } : {}),
		},
		{ fill },
	);
const filter = (target: PptNode, name: string, duration: number, out: boolean): PptNode =>
	step(target, duration, { type: TN.effect, own: [atom(TN.effectAtom, words(3, out ? 1 : 0)), text(name, 1)] }, { fill: 0, flags: FILTER_FLAGS });
const rotate = (target: PptNode, by: number, duration: number, delay?: number): PptNode =>
	step(
		target,
		duration,
		{ type: TN.rotate, own: [atom(TN.rotateAtom, new ByteWriter().u32(1).bytes(float(by)).u32(0).bytes(float(360)).u32(0).toBytes())], names: ['r'] },
		delay === undefined ? {} : { delay },
	);

/** Steps of an entrance or exit. */
function motionSteps(name: PptMotionEffect, way: PptEffectDirection | undefined, out: boolean, target: () => PptNode, duration: number): PptNode[] {
	const visible = setTo(target(), 'style.visibility', out ? 'hidden' : 'visible', 1, { delay: out ? (name === 'appear' ? 0 : duration - 1) : 0 });
	const size = out ? 'ppt_' : '#ppt_';
	const move = (axis: string, away: string | number, additive: boolean): PptNode => {
		const home = `${size}${axis}`;
		return animate(target(), `ppt_${axis}`, out ? [[0, home], [1000, away]] : [[0, away], [1000, home]], duration, out ? 0 : HOLD, additive);
	};
	let steps: PptNode[] = [];
	if (name === 'fly') {
		const side = way!.toLowerCase();
		const x = side.includes('left') ? `0-${size}w/2` : side.includes('right') ? `1+${size}w/2` : `${size}x`;
		const y = side.includes('top') ? `0-${size}h/2` : side.includes('bottom') ? `1+${size}h/2` : `${size}y`;
		steps = [move('x', x, true), move('y', y, true)];
	} else if (name === 'zoom') steps = [move('w', 0, false), move('h', 0, false)];
	else if (name !== 'appear') {
		const wipe: Partial<Record<PptEffectDirection, string>> = { top: 'up', bottom: 'down', left: 'left', right: 'right' };
		const kind =
			name === 'wipe'
				? `wipe(${wipe[way!]})`
				: name === 'blinds'
					? `blinds(${way})`
					: name === 'split'
						? `barn(${way!.endsWith('In') ? 'in' : 'out'}${way!.startsWith('vertical') ? 'Vertical' : 'Horizontal'})`
						: name;
		steps = [filter(target(), kind, duration, out)];
	}
	return out ? [...steps, visible] : [visible, ...steps];
}
export interface EmphasisOptions {
	/** Percent for growShrink, degrees for spin, 0 to 1 for transparency. */
	amount?: number;
	/** RRGGBB for fillColor. */
	color?: string;
}
const EMPHASIS_TIME = 2000;
function emphasisSteps(name: PptEmphasisEffect, options: EmphasisOptions, target: () => PptNode, duration: number): PptNode[] {
	const { amount, color } = options;
	const within = (fallback: number, low: number, high: number): number => {
		const value = amount ?? fallback;
		if (!Number.isFinite(value) || value < low || value > high) refuse(`Amount of this effect must be ${low} to ${high}`);
		return value;
	};
	if (amount !== undefined && !['growShrink', 'spin', 'transparency'].includes(name)) refuse('This effect has no amount');
	if (color !== undefined && name !== 'fillColor') refuse('This effect has no colour');
	switch (name) {
		case 'spin':
			return [rotate(target(), within(360, -36000, 36000), duration)];
		case 'growShrink': {
			const percent = float(within(150, 0, 10000));
			const own = new ByteWriter().u32(1).bytes(percent).bytes(percent).u32(0).u32(0).bytes(float(100)).bytes(float(100)).u32(1);
			return [step(target(), duration, { type: TN.scale, own: [atom(TN.scaleAtom, own.toBytes())] })];
		}
		case 'teeter':
			return [rotate(target(), 2, 100, 0), rotate(target(), -4, 200, 200), rotate(target(), 4, 200, 400), rotate(target(), -4, 200, 600), rotate(target(), 2, 200, 800)];
		case 'transparency': {
			const opacity = String(Math.round((1 - within(0.5, 0, 1)) * 1000) / 1000);
			return [
				setTo(target(), 'style.opacity', opacity, -1, { fill: 0 }),
				step(
					target(),
					-1,
					{ type: TN.effect, own: [atom(TN.effectAtom, words(2, 0)), text('image', 1), text('IE', 3)], props: [text(`opacity: ${opacity}`, 1), text('IE', 2)] },
					{ fill: 0 },
				),
			];
		}
		case 'boldFlash':
			return [
				animate(target(), 'style.fontWeight', [[0, 'normal'], [500, 'bold'], [600, 'normal'], [1000, 'normal']], duration, HOLD, false, [0, 0x38, 0], [integer(6, 1)]),
			];
		case 'fillColor': {
			if (typeof color !== 'string' || !/^[0-9a-f]{6}$/i.test(color)) refuse('Fill colour effect needs an RRGGBB colour');
			const channel = (at: number): number => Number.parseInt(color.slice(at, at + 2), 16);
			const own = atom(TN.colorAtom, words(4, 0, 0, 0, 0, 0, 0, 0, 0, 0, channel(0), channel(2), channel(4)));
			return [
				step(target(), duration, { type: TN.color, own: [own], names: ['fillcolor'], props: [integer(4, 0), integer(5, 0)] }),
				setTo(target(), 'fill.type', 'solid', duration),
				setTo(target(), 'fill.on', 'true', duration, {}, 3),
			];
		}
	}
}

export interface EffectSpec extends EmphasisOptions {
	effect: PptMotionEffect | PptEmphasisEffect;
	effectClass: PptEffectClass;
	direction?: PptEffectDirection;
	durationMs?: number;
}
const isMotion = (name: string): name is PptMotionEffect => Object.hasOwn(MOTIONS, name);
/** Check a request and fill in PowerPoint's defaults. */
export function resolveEffect(spec: EffectSpec): EffectSpec {
	const { effect, effectClass, direction, durationMs } = spec;
	if (!EFFECT_CLASSES.includes(effectClass)) refuse('Animation class must be entrance, emphasis or exit');
	if (typeof effect !== 'string' || !(effectClass === 'emphasis' ? Object.hasOwn(EMPHASES, effect) : isMotion(effect))) refuse(`Unknown ${effectClass} effect`);
	if (durationMs !== undefined && !(Number.isInteger(durationMs) && durationMs >= 10 && durationMs <= 86400000))
		refuse('Animation duration must be 10 to 86400000 milliseconds');
	if (durationMs !== undefined && (effect === 'appear' || effect === 'transparency')) refuse('This animation effect has no duration');
	const directions = isMotion(effect) ? (Object.keys(MOTIONS[effect].directions) as PptEffectDirection[]) : [];
	if (direction !== undefined && !directions.includes(direction)) refuse('This animation effect does not have that direction');
	if (isMotion(effect) && (spec.amount !== undefined || spec.color !== undefined)) refuse('Only an emphasis effect has an amount or colour');
	const way = direction ?? directions[0];
	return { ...spec, ...(way ? { direction: way } : {}) };
}
/** Time node of one effect. `target` makes a fresh target record each time. */
export function effectNode(spec: EffectSpec, target: () => PptNode, nodeType: number, group: number, delay: number): PptNode {
	const { effect, effectClass, direction, durationMs } = spec;
	const motion: Motion | undefined = isMotion(effect) ? MOTIONS[effect] : undefined;
	const out = effectClass === 'exit';
	const steps = motion
		? motionSteps(effect as PptMotionEffect, direction, out, target, durationMs ?? 500)
		: emphasisSteps(effect as PptEmphasisEffect, spec, target, effect === 'teeter' ? 1000 : (durationMs ?? EMPHASIS_TIME));
	const way = motion ? (effect === 'zoom' ? (out ? 32 : 16) : direction ? motion.directions[direction]![0] : 0) : 0;
	const node = timeNode(
		{ fill: effect === 'transparency' ? 0 : HOLD, flags: 1 },
		[
			integer(VAR.nodeType, nodeType),
			integer(VAR.effectId, motion?.id ?? EMPHASES[effect as PptEmphasisEffect]),
			integer(VAR.direction, way),
			integer(VAR.effectClass, EFFECT_CLASSES.indexOf(effectClass) + 1),
			integer(VAR.group, group),
		],
		[
			startAfter(delay),
			...(effect === 'boldFlash' ? [condition(2, [2, 3, 5, 0])] : []),
			...(out ? [3, 4, 5].map((id) => atom(TN.modifier, words(id, 0))) : []),
			...steps,
		],
	);
	if (effect === 'teeter' && durationMs !== undefined) setDuration(node, durationMs);
	return node;
}
export interface EffectName {
	effectClass: PptEffectClass | 'motionPath' | 'media' | 'other';
	effect?: PptMotionEffect | PptEmphasisEffect;
	direction?: PptEffectDirection;
	effectId: number;
}
export function nameEffect(node: PptNode): EffectName {
	const effectId = nodeVariant(node, VAR.effectId) ?? 0;
	const kind = nodeVariant(node, VAR.effectClass) ?? 0;
	const way = nodeVariant(node, VAR.direction) ?? 0;
	const effectClass = EFFECT_CLASSES[kind - 1] ?? (kind === 4 ? 'motionPath' : kind === 5 || kind === 6 ? 'media' : 'other');
	if (effectClass === 'emphasis') {
		const effect = (Object.keys(EMPHASES) as PptEmphasisEffect[]).find((name) => EMPHASES[name] === effectId);
		return { effectClass, ...(effect ? { effect } : {}), effectId };
	}
	if (effectClass !== 'entrance' && effectClass !== 'exit') return { effectClass, effectId };
	const effect = (Object.keys(MOTIONS) as PptMotionEffect[]).find((name) => MOTIONS[name].id === effectId);
	const directions = Object.entries(effect ? MOTIONS[effect].directions : {}) as Array<[PptEffectDirection, readonly [number, number]]>;
	const direction = directions.find(([, [value]]) => value === way)?.[0];
	return { effectClass, ...(effect ? { effect } : {}), ...(direction ? { direction } : {}), effectId };
}
