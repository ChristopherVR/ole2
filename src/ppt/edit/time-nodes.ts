/**
 * Records of the animation time tree ([MS-PPT] 2.8.15 and following) and the
 * effects this package can create, in the form PowerPoint writes them.
 *
 * @module ppt/edit/time-nodes
 */

import { ByteWriter } from '../writer/byte-writer.js';
import { checkPath, isMotionPath, motionPathId, motionPathName, NAMES, presetPath, type PptMotionPathEffect } from './motion-paths.js';
import { atom, childOf, childrenOf, container, patched, viewOf, type PptNode } from './record-node.js';
import { refuse } from './text-body.js';
import { EMPHASIS_PRESETS, PRESETS, type EmphasisPreset, type MotionPreset } from './time-presets.js';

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
	motion: 0xf12e,
	motionAtom: 0xf137,
	command: 0xf132,
	commandAtom: 0xf13b,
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
export const VAR = { effectId: 9, direction: 10, effectClass: 11, slideCount: 15, hideWhenStopped: 18, group: 19, nodeType: 20, volume: 22, muted: 23, fullScreen: 26 } as const;
export const NODE_TYPE = { click: 1, with: 2, after: 3, mainSequence: 4, interactive: 5, root: 9 } as const;
export type { PptMotionPathEffect } from './motion-paths.js';
const DURATION = 24;
const DELAY = 12;

export const words = (...values: number[]): Uint8Array => {
	const w = new ByteWriter();
	for (const value of values) w.i32(value);
	return w.toBytes();
};
export const integer = (instance: number, value: number): PptNode =>
	atom(TN.variant, new ByteWriter().u8(1).i32(value).toBytes(), instance);
export const float = (value: number): Uint8Array => {
	const bytes = new Uint8Array(4);
	viewOf(bytes).setFloat32(0, value, true);
	return bytes;
};
export const text = (value: string, instance = 0): PptNode =>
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
	| 'verticalOut'
	| 'in'
	| 'inSlightly'
	| 'inCenter'
	| 'inBottom'
	| 'out'
	| 'outSlightly'
	| 'outCenter'
	| 'outBottom';
export type PptMotionEffect = keyof typeof PRESETS;
export type PptEmphasisEffect = keyof typeof EMPHASIS_PRESETS;
export type PptEffect = PptMotionEffect | PptEmphasisEffect | PptMotionPathEffect;
export const MOTIONS: Readonly<Record<PptMotionEffect, MotionPreset>> = PRESETS;
const EMPHASES: Readonly<Record<PptEmphasisEffect, EmphasisPreset>> = EMPHASIS_PRESETS;
/** Names of the effects that can be added, by class. */
export const pptAnimationEffects = Object.freeze({
	entrance: Object.freeze(Object.keys(PRESETS) as PptMotionEffect[]),
	exit: Object.freeze(Object.keys(PRESETS) as PptMotionEffect[]),
	emphasis: Object.freeze(Object.keys(EMPHASIS_PRESETS) as PptEmphasisEffect[]),
	motionPath: Object.freeze([...NAMES, 'customPath'] as PptMotionPathEffect[]),
});
type Ways = NonNullable<MotionPreset['ways']>;
const waysOf = (motion: MotionPreset, out: boolean): Ways => (out ? motion.leaveWays : undefined) ?? motion.ways ?? {};

const HOLD = 3;
const MOTION_PATH = 4;
const SPOKES: readonly number[] = [1, 2, 3, 4, 8];
const numbers = (list: string): number[] => list.split(',').map(Number);
const plainNode = (id: number, value: string): PptNode => (value.startsWith('=') ? atom(TN.variant, new ByteWriter().u8(2).bytes(float(Number(value.slice(1)))).toBytes(), id) : text(value, id));
/** Behaviour records for the part of a step after its timing; see time-presets. */
function behaviour(line: string, target: PptNode): PptNode {
	const [word = '', name = '', ...rest] = line.split('|');
	const [kind, option] = [word[0]!, word.slice(1)];
	let type: number;
	let own: PptNode[] = [];
	let names = name ? name.split(',') : [''];
	let props: PptNode[] = option.includes('t') ? [integer(6, 1)] : option.includes('p') ? [text('PPT', 2)] : [];
	let additive = option.includes('+') ? [5, 0] : option.includes('*') ? [5, 1] : undefined;
	switch (kind) {
		case 'v':
		case 'h':
			type = TN.set;
			names = ['style.visibility'];
			own = [atom(TN.setAtom, words(1, 1)), text(kind === 'v' ? 'visible' : 'hidden', 1)];
			break;
		case 's':
			type = TN.set;
			own = [atom(TN.setAtom, words(1, 1)), text(rest[0]!, 1)];
			break;
		case 'f':
		case 'o':
			type = TN.effect;
			own = [atom(TN.effectAtom, words(3, kind === 'o' ? 1 : 0)), text(name, 1)];
			names = [];
			if (rest[0]) props = [text(rest[0], 1)];
			break;
		case 'a': {
			type = TN.animate;
			const how = option.includes('c') ? [0, 0x38, 2] : option.includes('d') ? [0, 0x38, 0] : [1, 0x38, 1];
			const keys = rest.flatMap((key) => {
				const at = key.indexOf('=');
				const [value = '', formula = ''] = key.slice(at + 1).split('@');
				return [atom(TN.time, words(Number(key.slice(0, at)))), plainNode(0, value), text(formula, 1)];
			});
			own = [atom(TN.animateAtom, words(...how)), container(TN.values, keys)];
			break;
		}
		case 'r':
			type = TN.animate;
			own = [atom(TN.animateAtom, words(1, 0x2e, 1)), text(rest[0]!, 2), text(rest[1]!, 3)];
			break;
		case 'b':
			type = TN.animate;
			own = [atom(TN.animateAtom, words(1, 0x29, 1)), text(rest[0]!, 1)];
			break;
		case 'n':
			type = TN.animate;
			own = [atom(TN.animateAtom, words(1, 0x2c, 1)), text(rest[0] ?? '', 3)];
			break;
		case 'c': {
			type = TN.color;
			const rgb = rest[0]!.replace('#', '');
			own = [atom(TN.colorAtom, words(4, 0, 0, 0, 0, 0, 0, 0, 0, 0, ...[0, 2, 4].map((at) => Number.parseInt(rgb.slice(at, at + 2), 16))))];
			props.push(integer(4, 0), integer(5, 0));
			break;
		}
		case 'l':
			type = TN.color;
			own = [atom(TN.colorAtom, words(1, 1, ...numbers(rest[0]!), 0, 0, 0, 0, 0, 0, 0, 0))];
			props.push(integer(4, 1), integer(5, 0));
			break;
		case 'm':
			type = TN.motion;
			names = ['ppt_x', 'ppt_y'];
			own = [atom(TN.motionAtom, new ByteWriter().u32(152).bytes(float(100)).bytes(float(100)).u32(0).u32(0).bytes(float(100)).bytes(float(100)).u32(2).toBytes()), text(name, 1)];
			props = [atom(TN.variant, Uint8Array.of(0, 1), 3), text('', 10)];
			break;
		case 'q':
			type = TN.rotate;
			names = ['r'];
			own = [atom(TN.rotateAtom, new ByteWriter().u32(1).bytes(float(Number(name))).u32(0).bytes(float(360)).u32(0).toBytes())];
			break;
		case 'z': {
			type = TN.scale;
			names = [];
			const w = new ByteWriter().u32(Number(option));
			for (const value of numbers(name)) w.bytes(float(value));
			own = [atom(TN.scaleAtom, w.u32(1).toBytes())];
			break;
		}
		default:
			throw new Error(`Unknown animation step ${line}`);
	}
	return container(type, [
		...own,
		container(TN.behavior, [
			atom(TN.behaviorAtom, words(...(additive ?? [names.length ? 4 : 0, 0]), 0, 0)),
			container(TN.names, names.map((item) => text(item)), 1),
			...(props.length ? [container(TN.props, props)] : []),
			container(TN.target, [target]),
		]),
	]);
}
const modifier = (id: number, value: number): PptNode => atom(TN.modifier, new ByteWriter().u32(id).bytes(float(value)).toBytes());
const STEP = /^(?:\{([^}]*)\})?(-?\d+)(?:\+(\d+))?([~-]?)(?:<([\d.]+))?(?:>([\d.]+))?(&?) (.*)$/s;
/** Turn the notation of time-presets into the parts of an effect. */
function compile(source: string, target: () => PptNode): { fill: number; flags: number; modifiers: PptNode[]; steps: PptNode[] } {
	const result = { fill: HOLD, flags: 1, modifiers: [] as PptNode[], steps: [] as PptNode[] };
	for (const line of source.split('\n')) {
		if (!line) continue;
		if (line[0] === '!') {
			result.fill = Number(line[1]);
			result.flags = result.fill ? 1 : 0;
			continue;
		}
		if (line[0] === '@') {
			result.modifiers = line.slice(1).split(',').map((item) => modifier(Number(item[0]), Number(item.slice(2))));
			continue;
		}
		const [, timing, duration, delay, end, faster, slower, back, rest] = STEP.exec(line) ?? refuse('Animation step cannot be read');
		const fill = end === '~' ? HOLD : end === '-' ? 1 : 0;
		result.steps.push(
			timeNode({ kind: 3, fill, duration: Number(duration), flags: fill ? 0x19 : 0x18 }, timing ? [text(timing, 16)] : [], [
				behaviour(rest!, target()),
				...(delay === undefined ? [] : [startAfter(Number(delay))]),
				...(faster ? [modifier(3, Number(faster))] : []),
				...(slower ? [modifier(4, Number(slower))] : []),
				...(back ? [modifier(5, 1)] : []),
			]),
		);
	}
	return result;
}
/** Fading to a fixed transparency uses a filter of Internet Explorer. */
function transparency(opacity: string, target: () => PptNode): PptNode[] {
	return [
		...compile(`-1 s|style.opacity|${opacity}`, target).steps,
		timeNode({ kind: 3, duration: -1, flags: 0x18 }, [], [
			container(TN.effect, [
				atom(TN.effectAtom, words(2, 0)),
				text('image', 1),
				text('IE', 3),
				container(TN.behavior, [
					atom(TN.behaviorAtom, words(0, 0, 0, 0)),
					container(TN.names, [], 1),
					container(TN.props, [text('IE', 2), text(`opacity: ${opacity}`, 1)]),
					container(TN.target, [target()]),
				]),
			]),
		]),
	];
}

export interface EmphasisOptions {
	/** Percent for growShrink, degrees for spin, 0 to 1 for transparency, a factor for font sizes. */
	amount?: number;
	/** RRGGBB for effects with a colour. */
	color?: string;
	/** Second colour of colorReveal. */
	secondColor?: string;
	fontName?: string;
	fontStyle?: { readonly bold?: boolean; readonly italic?: boolean; readonly underline?: boolean };
}
export interface EffectSpec extends EmphasisOptions {
	effect: PptEffect;
	effectClass: PptEffectClass | 'motionPath';
	direction?: PptEffectDirection;
	/** Spokes of the wheel effect. */
	spokes?: number;
	/** Path of a customPath effect. */
	path?: string;
	durationMs?: number;
}
const isMotion = (name: string): name is PptMotionEffect => Object.hasOwn(MOTIONS, name);
const isEmphasis = (name: string): name is PptEmphasisEffect => Object.hasOwn(EMPHASES, name);
export const defaultClass = (effect: string): EffectSpec['effectClass'] => (isMotion(effect) ? 'entrance' : isMotionPath(effect) ? 'motionPath' : 'emphasis');
/** Check a request and fill in PowerPoint's defaults. */
export function resolveEffect(spec: EffectSpec): EffectSpec {
	const { effect, effectClass, direction, durationMs, amount, color, secondColor, fontName, fontStyle, spokes, path } = spec;
	if (effectClass !== 'motionPath' && !EFFECT_CLASSES.includes(effectClass)) refuse('Animation class must be entrance, emphasis, exit or motionPath');
	const known = typeof effect === 'string' && (effectClass === 'emphasis' ? isEmphasis : effectClass === 'motionPath' ? isMotionPath : isMotion)(effect);
	if (!known) refuse(`Unknown ${effectClass} effect`);
	if (durationMs !== undefined && !(Number.isInteger(durationMs) && durationMs >= 10 && durationMs <= 86400000))
		refuse('Animation duration must be 10 to 86400000 milliseconds');
	const motion = effectClass === 'entrance' || effectClass === 'exit' ? MOTIONS[effect as PptMotionEffect] : undefined;
	const directions = Object.keys(motion ? waysOf(motion, effectClass === 'exit') : {}) as PptEffectDirection[];
	if (direction !== undefined && !directions.includes(direction)) refuse('This animation effect does not have that direction');
	const emphasis = effectClass === 'emphasis' ? EMPHASES[effect as PptEmphasisEffect] : undefined;
	if (motion && amount !== undefined) refuse('Only an emphasis effect has an amount or colour');
	if (amount !== undefined) {
		const [, low, high] = emphasis?.amount ?? refuse('This effect has no amount');
		if (!Number.isFinite(amount) || amount < low || amount > high) refuse(`Amount of this effect must be ${low} to ${high}`);
	}
	const isColor = (value: unknown): boolean => typeof value === 'string' && /^[0-9a-f]{6}$/i.test(value);
	const colored = emphasis?.color === true || effect === 'colorReveal';
	if (color !== undefined && !colored) refuse(motion ? 'Only an emphasis effect has an amount or colour' : 'This effect has no colour');
	if (colored && !isColor(color)) refuse(effect === 'fillColor' ? 'Fill colour effect needs an RRGGBB colour' : 'This effect needs an RRGGBB colour');
	if (secondColor !== undefined && (effect !== 'colorReveal' || !isColor(secondColor))) refuse('Only colorReveal has a second RRGGBB colour');
	if (effect === 'font' ? typeof fontName !== 'string' || !fontName || fontName.length > 31 || /[\0-\x1f|]/.test(fontName) : fontName !== undefined)
		refuse(effect === 'font' ? 'Font effect needs a font name of 1 to 31 characters' : 'This effect has no font');
	if (fontStyle !== undefined && (effect !== 'fontStyle' || typeof fontStyle !== 'object' || fontStyle === null || Object.values(fontStyle).some((value) => value !== undefined && typeof value !== 'boolean')))
		refuse('Font style of an effect must be bold, italic and underline values for fontStyle');
	if (spokes !== undefined && (effect !== 'wheel' || !SPOKES.includes(spokes))) refuse('Only a wheel has 1, 2, 3, 4 or 8 spokes');
	if (effect === 'customPath' ? path === undefined : path !== undefined) refuse(effect === 'customPath' ? 'A custom motion path needs its path' : 'Only customPath takes a path');
	const way = direction ?? directions[0];
	const result = { ...spec, ...(way ? { direction: way } : {}), ...(path === undefined ? {} : { path: checkPath(path) }) };
	if (durationMs !== undefined && !durationOf(effectNode(result, () => atom(TN.visual, new Uint8Array(20)), 1, 0, 0, true))) refuse('This animation effect has no duration');
	return result;
}
function sourceOf(spec: EffectSpec): string {
	const { effect, effectClass, direction, amount, color, secondColor, fontName, fontStyle, spokes, path } = spec;
	const colors = (source: string): string => source.replaceAll('$c', `#${color}`).replaceAll('$d', `#${secondColor ?? color}`);
	if (effectClass === 'motionPath') return `@3:.5,4:.5\n2000~ m|${path ?? presetPath(effect as Exclude<PptMotionPathEffect, 'customPath'>)}`;
	if (effectClass === 'emphasis') {
		const preset = EMPHASES[effect as PptEmphasisEffect];
		const onOff = (value: boolean | undefined, on: string, off: string): string => (value ? on : off);
		return colors(preset.steps)
			.replaceAll('$n', String(amount ?? preset.amount?.[0]))
			.replaceAll('$i', onOff(fontStyle?.italic, 'italic', 'normal'))
			.replaceAll('$b', onOff(fontStyle?.bold ?? fontStyle === undefined, 'bold', 'normal'))
			.replaceAll('$u', onOff(fontStyle?.underline, 'true', 'false'))
			.replaceAll('$f', () => fontName!);
	}
	const motion = MOTIONS[effect as PptMotionEffect];
	const out = effectClass === 'exit';
	const written = out ? motion.leave : motion.enter;
	const source = effect === 'colorReveal' ? colors(written as string) : typeof written === 'string' ? written : written(direction!, spokes ?? 1);
	if (!out) return effect === 'flashOnce' ? source : `1+0~ v\n${source}`;
	const total = Math.max(1, ...source.split('\n').map((line) => { const step = STEP.exec(line); return step ? Number(step[2]) + Number(step[3] ?? 0) : 0; }));
	return `${source}\n1+${total - 1}~ h`;
}
/** Time node of one effect. `target` makes a fresh target record each time. */
export function effectNode(spec: EffectSpec, target: () => PptNode, nodeType: number, group: number, delay: number, keepLength = false): PptNode {
	const { effect, effectClass, direction, durationMs, spokes, amount } = spec;
	const { fill, flags, modifiers, steps } = compile(sourceOf(spec), target);
	if (effect === 'transparency') steps.push(...transparency(String(Math.round((1 - (amount ?? 0.5)) * 1000) / 1000), target));
	const motion = effectClass === 'entrance' || effectClass === 'exit' ? MOTIONS[effect as PptMotionEffect] : undefined;
	const id = motion?.id ?? (effectClass === 'motionPath' ? motionPathId(effect as PptMotionPathEffect) : EMPHASES[effect as PptEmphasisEffect].id);
	const way = effect === 'wheel' ? (spokes ?? 1) : motion && direction ? waysOf(motion, effectClass === 'exit')[direction]![0] : effectClass === 'emphasis' ? (EMPHASES[effect as PptEmphasisEffect].way ?? 0) : 0;
	const node = timeNode(
		{ fill, flags },
		[
			integer(VAR.effectId, id),
			integer(VAR.effectClass, effectClass === 'motionPath' ? MOTION_PATH : EFFECT_CLASSES.indexOf(effectClass) + 1),
			integer(VAR.direction, way),
			integer(VAR.nodeType, nodeType),
			integer(VAR.group, group),
		],
		[startAfter(delay), ...modifiers, ...steps],
	);
	if (durationMs !== undefined && !keepLength) setDuration(node, durationMs);
	return node;
}

export interface EffectName {
	effectClass: PptEffectClass | 'motionPath' | 'media' | 'other';
	effect?: PptEffect;
	direction?: PptEffectDirection;
	spokes?: number;
	path?: string;
	effectId: number;
}
const wideText = (data: Uint8Array): string => {
	const view = viewOf(data);
	let value = '';
	for (let at = 1; at + 1 < data.length; at += 2) value += String.fromCharCode(view.getUint16(at, true));
	return value.replace(/\0+$/, '');
};
const pathNode = (effect: PptNode): { owner: PptNode; node: PptNode } | undefined => {
	for (const step of childrenOf(effect, TN.node)) {
		const owner = childOf(step, TN.motion);
		const node = owner && childOf(owner, TN.variant, 1);
		if (owner && node?.data?.[0] === 3) return { owner, node };
	}
	return undefined;
};
export function setPath(effect: PptNode, path: string): void {
	if (nodeVariant(effect, VAR.effectClass) !== MOTION_PATH) refuse('Only a motion path effect has a path');
	const { owner, node } = pathNode(effect) ?? refuse('This motion effect has no path that can be changed');
	owner.children![owner.children!.indexOf(node)] = text(checkPath(path), 1);
}
export function nameEffect(node: PptNode): EffectName {
	const found = nodeVariant(node, VAR.effectClass) === MOTION_PATH ? pathNode(node) : undefined;
	return nameOf(nodeVariant(node, VAR.effectId) ?? 0, nodeVariant(node, VAR.effectClass) ?? 0, nodeVariant(node, VAR.direction) ?? 0, found && wideText(found.node.data!));
}
/** Name of an effect by PowerPoint's numbers. */
export function nameOf(effectId: number, kind: number, way: number, path?: string): EffectName {
	const effectClass = (EFFECT_CLASSES as ReadonlyArray<PptEffectClass | undefined>)[kind - 1] ?? (kind === MOTION_PATH ? 'motionPath' : kind === 5 || kind === 6 ? 'media' : 'other');
	if (effectClass === 'motionPath') {
		const effect = motionPathName(effectId);
		return { effectClass, ...(effect ? { effect } : {}), ...(path === undefined ? {} : { path }), effectId };
	}
	if (effectClass === 'emphasis') {
		const effect = (Object.keys(EMPHASES) as PptEmphasisEffect[]).find((name) => EMPHASES[name].id === effectId);
		return { effectClass, ...(effect ? { effect } : {}), effectId };
	}
	if (effectClass !== 'entrance' && effectClass !== 'exit') return { effectClass, effectId };
	const effect = (Object.keys(MOTIONS) as PptMotionEffect[]).find((name) => MOTIONS[name].id === effectId);
	const directions = Object.entries(effect ? waysOf(MOTIONS[effect], effectClass === 'exit') : {}) as Array<[PptEffectDirection, readonly [number, number]]>;
	const direction = directions.find(([, [value]]) => value === way)?.[0];
	return { effectClass, ...(effect ? { effect } : {}), ...(direction ? { direction } : {}), ...(effect === 'wheel' ? { spokes: way } : {}), effectId };
}
