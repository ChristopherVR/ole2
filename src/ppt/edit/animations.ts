/**
 * The animation sequence of a slide.
 *
 * PowerPoint 2002 and later keep a time tree in the slide's ___PPT10 tag; each
 * shape also carries the simpler record of older versions for its entrance
 * ([MS-PPT] 2.8.1). Both are kept in step, together with the hash that tells
 * PowerPoint the time tree still belongs to the older records.
 *
 * @module ppt/edit/animations
 */

import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { clientData, insertClientRecord } from './links.js';
import { PPT10, readTag, writeTag } from './prog-tags.js';
import { atom, childOf, childrenOf, container, patched, viewOf, walk, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { shapeIdOf, shapesOf } from './shape-tree.js';
import { locateText, shapeTextRef } from './text-access.js';
import { refuse, type TextMove } from './text-body.js';
import { copiedAnimations, editTimingCopy, reserveTiming } from '../ooxml/timing-copy.js';
import { effectsOf, isLater, orderedEffects, retimeEffect, setEffects, starterOf as starterInCopy } from '../ooxml/timing-steps.js';
import {
	condition,
	defaultClass,
	delayOf,
	durationOf,
	effectNode,
	integer,
	MOTIONS,
	nameEffect,
	NODE_TYPE,
	nodeVariant,
	resolveEffect,
	setDelay,
	setDuration,
	setPath,
	setVariant,
	startAfter,
	text,
	timeNode,
	TN,
	VAR,
	type EffectName,
	type EffectSpec,
	type PptEffect,
	type PptEffectClass,
	type PptEffectDirection,
	type PptMotionEffect,
} from './time-nodes.js';

export { pptAnimationEffects } from './time-nodes.js';
export type { PptEffect, PptEffectClass, PptEffectDirection, PptEmphasisEffect, PptMotionEffect, PptMotionPathEffect } from './time-nodes.js';

const RT_INFO = 0x1014;
const RT_INFO_ATOM = 0x0ff1;
const RT_HASH = 0x2b00;
const RT_BUILDS = 0x2b02;
const RT_BUILD_ATOM = 0x2b03;
const RT_PARAGRAPH_BUILD = 0x2b08;
const RT_PARAGRAPH_BUILD_ATOM = 0x2b09;
/** OOXML copy of the animations and its checksum. */
const COPIES: readonly number[] = [0x2b0b, 0x2b0d];
const MAX_DELAY = 86400000;
const FIRST_BY_CLICK = 'The first effect that a shape starts must wait for the click';
function checkDelay(delay: number): void {
	if (!Number.isInteger(delay) || delay < 0 || delay > MAX_DELAY) refuse('Animation delay must be 0 to 86400000 milliseconds');
}
function checkDuration(duration: number): void {
	if (!Number.isInteger(duration) || duration < 10 || duration > MAX_DELAY) refuse('Animation duration must be 10 to 86400000 milliseconds');
}

export type PptAnimationTrigger = 'click' | 'withPrevious' | 'afterPrevious';
const TRIGGERS: Readonly<Record<PptAnimationTrigger, number>> = {
	click: NODE_TYPE.click,
	withPrevious: NODE_TYPE.with,
	afterPrevious: NODE_TYPE.after,
};
export interface PptAnimation {
	readonly shapeId: number;
	/** Text range of an effect that applies to part of the shape's text. */
	readonly text?: { readonly start: number; readonly end: number };
	readonly effectClass: PptEffectClass | 'motionPath' | 'media' | 'other';
	/** Undefined for effects this package can only move, retime and remove. */
	readonly effect?: PptEffect;
	readonly direction?: PptEffectDirection;
	/** Spokes of the wheel effect. */
	readonly spokes?: number;
	/** Path of a motion path effect, in fractions of the slide from the shape's place. */
	readonly path?: string;
	/** PowerPoint's own number of the effect within its class. */
	readonly effectId: number;
	readonly trigger: PptAnimationTrigger;
	readonly delayMs: number;
	/** Undefined for effects without a length. */
	readonly durationMs?: number;
	/** Shape whose click starts the effect, outside the main sequence. */
	readonly onClickOf?: number;
	/** Part of a graphic, such as a point of a SmartArt graphic. Only the OOXML copy of a slide names one. */
	readonly part?: string;
}
export interface PptAnimationTiming {
	readonly trigger?: PptAnimationTrigger;
	readonly delayMs?: number;
	readonly durationMs?: number;
	/** New path of a motion path effect. */
	readonly path?: string;
}
export interface PptAnimationOptions extends PptAnimationTiming {
	/** Effects whose names start with 'path' move the shape; 'customPath' takes `path`. */
	readonly effect: PptEffect;
	/** By default 'entrance', or 'emphasis' or 'motionPath' where the effect is one. */
	readonly effectClass?: PptEffectClass | 'motionPath';
	readonly direction?: PptEffectDirection;
	/** Spokes of the wheel effect: 1, 2, 3, 4 or 8. */
	readonly spokes?: number;
	/** Percent for growShrink, degrees for spin, 0 to 1 for transparency, a factor for fontSize and growWithColor. */
	readonly amount?: number;
	/** Colour of effects such as fillColor, fontColor and colorBlend. */
	readonly color?: { readonly rgb: string };
	/** Second colour of colorReveal; the first one by default. */
	readonly secondColor?: { readonly rgb: string };
	/** Font of the font effect. */
	readonly fontName?: string;
	/** Style of the fontStyle effect; bold by default. */
	readonly fontStyle?: { readonly bold?: boolean; readonly italic?: boolean; readonly underline?: boolean };
	/** Shape whose click starts the effect, by itself or by its identifier. */
	readonly onClickOf?: number | { readonly shapeId: number };
	/** Animate the paragraphs of the shape's text one by one. */
	readonly byParagraph?: boolean;
	/** Position in the main sequence, or among the effects that start with the same shape; the end by default. */
	readonly index?: number;
}

export type AddOptions = Omit<PptAnimationOptions, 'color' | 'secondColor'> & { readonly color?: string | { readonly rgb: string }; readonly secondColor?: string | { readonly rgb: string } };

/** One effect of a sequence. */
interface Item {
	effect: PptNode;
	/** Click step it came from, to keep unchanged steps as they are. */
	step?: PptNode;
	changed?: boolean;
}
interface Visual {
	node: PptNode;
	shapeId: number;
	start: number;
	end: number;
}
/** Shape targets below a time node. */
function* visuals(root: PptNode): Generator<Visual> {
	for (const { node } of walk(root)) {
		if (node.type !== TN.visual || node.data?.length !== 20) continue;
		const view = viewOf(node.data);
		if (view.getUint32(4, true) !== 1) continue;
		const text = view.getUint32(0, true) === 2;
		yield { node, shapeId: view.getUint32(8, true), start: text ? view.getInt32(12, true) : -1, end: text ? view.getInt32(16, true) : -1 };
	}
}
const effectTargets = (effect: PptNode): Visual[] => childrenOf(effect, TN.node).flatMap((node) => [...visuals(node)]);
const isEffect = (node: PptNode): boolean => nodeVariant(node, VAR.effectId) !== undefined && nodeVariant(node, VAR.effectClass) !== undefined;
const sequences = (root: PptNode): PptNode[] => childrenOf(root, TN.node).filter((node) => childOf(node, TN.sequence));
const isMain = (sequence: PptNode): boolean => nodeVariant(sequence, VAR.nodeType) === NODE_TYPE.mainSequence;
const starterOf = (sequence: PptNode): number | undefined => childrenOf(sequence, TN.condition).flatMap((node) => [...visuals(node)])[0]?.shapeId;
const itemsOf = (sequence: PptNode): Item[] =>
	childrenOf(sequence, TN.node).flatMap((step) =>
		childrenOf(step, TN.node).flatMap((group) => childrenOf(group, TN.node).map((effect) => ({ effect, step }))),
	);

const infoOf = (shape: PptNode): PptNode | undefined => {
	const client = childOf(shape, OA.ClientData);
	return client && childOf(client, RT_INFO);
};
const infoAtomOf = (shape: PptNode): PptNode | undefined => {
	const info = infoOf(shape);
	const data = info && childOf(info, RT_INFO_ATOM);
	return data?.data?.length === 28 ? data : undefined;
};
interface OldEffect {
	shape: PptNode;
	spec?: EffectSpec;
	trigger: PptAnimationTrigger;
	delay: number;
	byParagraph: boolean;
}
/** Effects of a slide that only has the records of older versions. */
function oldEffects(sheet: PptNode): OldEffect[] {
	return [...shapesOf(sheet)]
		.flatMap(({ shape }) => {
			const info = infoAtomOf(shape);
			return info ? [{ shape, view: viewOf(info.data!) }] : [];
		})
		.sort((a, b) => a.view.getInt16(16, true) - b.view.getInt16(16, true))
		.map(({ shape, view }) => {
			const [kind, way] = [view.getUint8(21), view.getUint8(22)];
			const automatic = (view.getUint8(4) & 0x0c) !== 0;
			let spec: EffectSpec | undefined;
			if (kind === 0) spec = { effect: 'appear', effectClass: 'entrance' };
			for (const name of Object.keys(MOTIONS) as PptMotionEffect[]) {
				const motion = MOTIONS[name];
				if (spec || motion.old !== kind) continue;
				const directions = Object.entries(motion.ways ?? {}) as Array<[PptEffectDirection, readonly [number, number]]>;
				const direction = directions.find(([, [, old]]) => old === way)?.[0];
				if (direction) spec = { effect: name, effectClass: 'entrance', direction };
				else if (!directions.length && (motion.oldWay ?? way) === way) spec = { effect: name, effectClass: 'entrance' };
			}
			return {
				shape,
				...(spec ? { spec } : {}),
				trigger: automatic ? 'afterPrevious' : 'click',
				delay: automatic ? Math.max(0, view.getInt32(12, true)) : 0,
				byParagraph: view.getUint8(20) > 1,
			};
		});
}

/** Effects as PowerPoint plays them; without the ones that only an OOXML copy has if that copy is to go. */
export function readAnimations(sheet: PptNode, discard = false): PptAnimation[] {
	const own = readTree(sheet);
	const copied = discard ? undefined : copiedAnimations(sheet);
	if (!copied || copied.total !== own.length + copied.effects.length) return own;
	for (const { index, ...effect } of copied.effects) own.splice(index, 0, Object.freeze(effect));
	return own;
}
function readTree(sheet: PptNode): PptAnimation[] {
	const root = readTag(sheet, PPT10)?.find((node) => node.type === TN.node);
	if (!root)
		return oldEffects(sheet).map(({ shape, spec, trigger, delay }) =>
			Object.freeze({
				shapeId: shapeIdOf(shape),
				effectClass: 'entrance' as const,
				...(spec ? { effect: spec.effect } : {}),
				...(spec?.direction ? { direction: spec.direction } : {}),
				effectId: spec ? MOTIONS[spec.effect as PptMotionEffect].id : 0,
				trigger,
				delayMs: delay,
			}),
		);
	return sequences(root).flatMap((sequence) => {
		const starter = isMain(sequence) ? undefined : starterOf(sequence);
		return itemsOf(sequence).flatMap(({ effect }) => {
			const target = effectTargets(effect)[0];
			if (!target) return [];
			const nodeType = nodeVariant(effect, VAR.nodeType);
			const duration = durationOf(effect);
			return [
				Object.freeze({
					shapeId: target.shapeId,
					...(target.end > target.start ? { text: Object.freeze({ start: target.start, end: target.end }) } : {}),
					...nameEffect(effect),
					trigger: nodeType === NODE_TYPE.with ? ('withPrevious' as const) : nodeType === NODE_TYPE.after ? ('afterPrevious' as const) : ('click' as const),
					delayMs: delayOf(effect),
					...(duration ? { durationMs: duration } : {}),
					...(starter === undefined ? {} : { onClickOf: starter }),
				}),
			];
		});
	});
}

let table: Uint32Array | undefined;
const isMedia = (shape: PptNode): boolean => {
	const client = childOf(shape, OA.ClientData);
	return (client ? childrenOf(client, RT.InteractiveInfo) : []).some((info) => childOf(info, RT.InteractiveInfoAtom)?.data?.[8] === 6);
};
/** Animation records with the check value of a sheet whose shapes were renumbered. */
export const rehashed = (sheet: PptNode, records: readonly PptNode[]): PptNode[] =>
	records.map((node) => (node.type === RT_HASH ? atom(RT_HASH, new ByteWriter().u32(hashOf(sheet)).toBytes()) : node));
/** Hash over the older animation records of a slide ([MS-PPT] 2.8.3). */
function hashOf(sheet: PptNode): number {
	if (!table) {
		table = new Uint32Array(65536);
		const next = (value: number): number => ((Math.imul(value, 0x343fd) + 0x269ec3) >>> 16) & 0x7fff;
		let seed = 1;
		for (let i = 0; i < table.length; i++) {
			let word = 0;
			for (let byte = 0; byte < 4; byte++) {
				seed = next(seed);
				word |= (seed & 0xff) << (byte * 8);
			}
			table[i] = word;
		}
	}
	let hash = 0;
	for (const { shape } of shapesOf(sheet)) {
		// Sounds and movies count even without a record of their own.
		const data = infoAtomOf(shape)?.data ?? (isMedia(shape) ? new Uint8Array(28) : undefined);
		const id = shapeIdOf(shape);
		data?.forEach((value, i) => {
			hash ^= table![((id * (i + 1)) % 256) * 256 + value]!;
		});
	}
	return hash >>> 0;
}

function newRoot(): PptNode {
	const slide = (): PptNode => atom(TN.slideTarget, new ByteWriter().u32(1).toBytes());
	const main = timeNode({ kind: 1, duration: -1, flags: 0x18 }, [integer(VAR.nodeType, NODE_TYPE.mainSequence)], [
		atom(TN.sequence, new ByteWriter().u32(1).u32(1).u32(0).u32(0).u32(3).toBytes()),
		condition(3, [1, 9, 0, 0], slide()),
		condition(4, [1, 10, 0, 0], slide()),
	]);
	return timeNode({ restart: 3, duration: -1, flags: 0x12 }, [integer(VAR.nodeType, NODE_TYPE.root)], [main]);
}
/** Sequence that a click on a shape starts. */
function newInteractive(target: () => PptNode): PptNode {
	return timeNode({ restart: 2, kind: 1, fill: 3, flags: 0x0b }, [text('cancelBubble', 17), integer(VAR.nodeType, NODE_TYPE.interactive)], [
		atom(TN.sequence, new ByteWriter().u32(1).u32(1).u32(0).u32(0).u32(3).toBytes()),
		condition(3, [1, 5, 0, 0], target()),
		condition(1, [1, 5, 0, 0], target()),
		condition(5, [3, 4, 2, 0]),
	]);
}
/** What a time node acts on: 0 the whole shape, 2 a range of its text, 3 its sound, 4 its movie. */
export const visualTarget = (shapeId: number, kind = 0, start = -1, end = -1): PptNode =>
	atom(TN.visual, new ByteWriter().u32(kind).u32(1).u32(shapeId).i32(start).i32(end).toBytes());
const group = (start: PptNode[], children: PptNode[]): PptNode => timeNode({ fill: 3, flags: 1 }, [], [...start, ...children]);

/** Lay the effects of a sequence out in click steps again. */
function arrange(main: PptNode, items: readonly Item[], interactive = false): void {
	const steps: Item[][] = [];
	for (const item of items) {
		if (!steps.length || nodeVariant(item.effect, VAR.nodeType) === NODE_TYPE.click) steps.push([]);
		steps[steps.length - 1]!.push(item);
	}
	const nodes = steps.map((step, index) => {
		const old = step[0]!.step;
		const byClick = nodeVariant(step[0]!.effect, VAR.nodeType) === NODE_TYPE.click;
		const waits = old && childrenOf(old, TN.condition).length === 1;
		if (old && !step.some((item) => item.changed) && (interactive || waits === (byClick || index > 0))) {
			const before = childrenOf(old, TN.node).flatMap((node) => childrenOf(node, TN.node));
			if (before.length === step.length && before.every((node, i) => node === step[i]!.effect)) return old;
		}
		const groups: PptNode[] = [];
		let begin = 0;
		let end = 0;
		let effects: PptNode[] = [];
		const close = (): void => {
			if (effects.length) groups.push(group([startAfter(begin)], effects));
			effects = [];
		};
		for (const { effect } of step) {
			if (effects.length && nodeVariant(effect, VAR.nodeType) === NODE_TYPE.after) {
				close();
				begin = end;
			}
			effects.push(effect);
			end = Math.max(end, begin + delayOf(effect) + durationOf(effect));
		}
		close();
		// Without a first click the sequence itself starts the step.
		return group([startAfter(interactive && !index ? 0 : -1), ...(byClick || interactive ? [] : [condition(1, [2, 1, 2, 0])])], groups);
	});
	const children = main.children!;
	const at = children.findIndex((node) => node.type === TN.node);
	const rest = children.filter((node) => node.type !== TN.node);
	rest.splice(at < 0 ? rest.length : at, 0, ...nodes);
	main.children = rest;
}
/** Remove effects below any time node, and the groups that end up empty. */
function prune(node: PptNode, gone: (effect: PptNode) => boolean): void {
	node.children = node.children!.filter((child) => {
		if (child.type !== TN.node || !child.children) return true;
		if (isEffect(child)) return !gone(child);
		const had = childrenOf(child, TN.node).length;
		prune(child, gone);
		return !had || childrenOf(child, TN.node).length > 0;
	});
}

export class Timeline {
	readonly #session: EditSession;
	readonly #sheetId: number;
	readonly #sheet: PptNode;
	readonly #root: PptNode;
	readonly #main: PptNode;
	#builds: PptNode[];
	items: Item[];
	constructor(session: EditSession, sheetId: number, records: readonly PptNode[]) {
		this.#session = session;
		this.#sheetId = sheetId;
		this.#sheet = session.edit(sheetId, 'Slide');
		const root = records.find((node) => node.type === TN.node);
		this.#root = root ?? newRoot();
		this.#builds = records.find((node) => node.type === RT_BUILDS)?.children ?? [];
		let main = sequences(this.#root).find(isMain);
		if (!main) {
			main = sequences(newRoot())[0]!;
			const at = this.#root.children!.findIndex((node) => node.type === TN.node);
			this.#root.children!.splice(at < 0 ? this.#root.children!.length : at, 0, main);
		}
		this.#main = main;
		this.items = itemsOf(main);
		const effects = [...walk(main)].filter(({ node }) => node.type === TN.node && isEffect(node)).length;
		if (effects !== this.items.length || this.items.some((item) => !isEffect(item.effect))) refuse('Slide has an animation sequence of an unknown form');
		if (!root)
			for (const { shape, spec, trigger, delay, byParagraph } of oldEffects(this.#sheet))
				{
				const { effect, direction } = spec ?? refuse('Slide has an older animation effect that cannot be converted');
				this.add(shapeIdOf(shape), { effect, ...(direction ? { direction } : {}), trigger, delayMs: delay, byParagraph });
			}
	}
	get #interactive(): PptNode[] {
		return sequences(this.#root).filter((node) => node !== this.#main);
	}
	/** Sequences in the order callers see their effects. */
	#lists(): Array<{ node: PptNode; items: Item[] }> {
		return [{ node: this.#main, items: this.items }, ...this.#interactive.map((node) => ({ node, items: itemsOf(node) }))];
	}
	/** Effect by its position in the list that callers see. */
	#effectAt(index: number): { node: PptNode; items: Item[]; item: Item } {
		const visible = this.#lists().flatMap(({ node, items }) => items.filter(({ effect }) => effectTargets(effect).length).map((item) => ({ node, items, item })));
		return (Number.isInteger(index) ? visible[index] : undefined) ?? refuse('Slide has no such animation');
	}
	#store(node: PptNode, items: Item[]): void {
		if (node === this.#main) {
			this.items = items;
			return;
		}
		const [first] = items;
		if (first && nodeVariant(first.effect, VAR.nodeType) !== NODE_TYPE.click) refuse(FIRST_BY_CLICK);
		arrange(node, items, true);
	}

	/** Sequence started by a click on a shape, made when there is none. */
	interactive(starter: number, kind = 0): PptNode {
		const own = this.#interactive.find((node) => starterOf(node) === starter && childrenOf(node, TN.condition).some((item) => [...visuals(item)].some((target) => viewOf(target.node.data!).getUint32(0, true) === kind)));
		if (own) return own;
		const node = newInteractive(() => visualTarget(starter, kind));
		this.#root.children!.push(node);
		return node;
	}
	/** Put effects in the main sequence, or in one that a shape starts. */
	place(added: readonly PptNode[], index?: number, sequence?: PptNode): void {
		const list = [...(sequence ? itemsOf(sequence) : this.items)];
		const at = index ?? list.length;
		if (!Number.isInteger(at) || at < 0 || at > list.length) refuse('Animation position is out of range');
		list.splice(at, 0, ...added.map((effect) => ({ effect })));
		this.#store(sequence ?? this.#main, list);
	}
	/** Nodes that play a sound or movie and are not part of a sequence. */
	players(shapeId: number): PptNode[] {
		return childrenOf(this.#root, TN.node).filter((node) => {
			const target = childOf(node, TN.sequence) ? undefined : childOf(node, TN.target);
			return target !== undefined && [...visuals(target)].some((item) => item.shapeId === shapeId);
		});
	}
	setPlayer(shapeId: number, node: PptNode): void {
		const [old, ...extra] = this.players(shapeId);
		const children = this.#root.children!.filter((item) => !extra.includes(item));
		if (old) children[children.indexOf(old)] = node;
		else children.push(node);
		this.#root.children = children;
	}
	/** Effects that play the sound or movie of a shape, with the way they start. */
	plays(shapeId: number): Array<{ effect: PptNode; starter?: number; nodeType: number }> {
		return this.#lists().flatMap(({ node, items }) =>
			items
				.filter(({ effect }) => nameEffect(effect).effectClass === 'media' && effectTargets(effect).some((target) => target.shapeId === shapeId))
				.map(({ effect }) => {
					const starter = node === this.#main ? undefined : starterOf(node);
					return { effect, nodeType: nodeVariant(effect, VAR.nodeType) ?? 0, ...(starter === undefined ? {} : { starter }) };
				}),
		);
	}

	add(shapeId: number, options: AddOptions): void {
		const shapes = [...shapesOf(this.#sheet)];
		const found = shapes.filter(({ shape }) => shapeIdOf(shape) === shapeId);
		if (found.length !== 1) refuse('Animated shape is not on this slide');
		// PowerPoint drops this and every later effect of the slide.
		if (found[0]!.groups.length) refuse('Shapes inside a group cannot be animated; animate the group');
		const { effect, direction, amount, color, secondColor, fontName, fontStyle, spokes, path, durationMs, byParagraph = false, delayMs = 0, trigger = 'click', onClickOf } = options;
		const rgb = (value: string | { rgb: string }): string => (typeof value === 'string' ? value : value.rgb);
		const spec = resolveEffect({
			effect,
			effectClass: options.effectClass ?? defaultClass(effect),
			...(direction ? { direction } : {}),
			...(amount === undefined ? {} : { amount }),
			...(color === undefined ? {} : { color: rgb(color) }),
			...(secondColor === undefined ? {} : { secondColor: rgb(secondColor) }),
			...(fontName === undefined ? {} : { fontName }),
			...(fontStyle === undefined ? {} : { fontStyle }),
			...(spokes === undefined ? {} : { spokes }),
			...(path === undefined ? {} : { path }),
			...(durationMs === undefined ? {} : { durationMs }),
		});
		const nodeType = this.#trigger(trigger);
		checkDelay(delayMs);
		const starter = typeof onClickOf === 'object' ? onClickOf.shapeId : onClickOf;
		if (starter !== undefined) {
			const by = shapes.find(({ shape }) => shapeIdOf(shape) === starter) ?? refuse('Shape that starts the effect is not on this slide');
			// PowerPoint moves the effect to the main sequence when it saves.
			if (by.groups.length) refuse('A shape inside a group cannot start an effect; use the group');
		}
		let ranges: Array<readonly [number, number]> = [[-1, -1]];
		if (byParagraph) {
			const ref = shapeTextRef(this.#session, 0, this.#sheetId, shapeId);
			const body = ref && locateText(this.#session, ref, false).body;
			const starts = body?.paragraphStarts() ?? [];
			ranges = starts.slice(0, -1).flatMap((start, i) => (starts[i + 1]! - start > 1 ? [[start, starts[i + 1]!] as const] : []));
			if (!ranges.length) refuse('Shape has no text to animate');
		}
		const groups = [...walk(this.#root)].flatMap(({ node }) =>
			node.type === TN.node && isEffect(node) && effectTargets(node).some((item) => item.shapeId === shapeId) ? [nodeVariant(node, VAR.group) ?? 0] : [],
		);
		const build = Math.max(-1, ...groups) + 1;
		this.place(
			ranges.map(([start, end]) => effectNode(spec, () => visualTarget(shapeId, byParagraph ? 2 : 0, start, end), nodeType, build, delayMs)),
			options.index,
			starter === undefined ? undefined : this.interactive(starter),
		);
		// PowerPoint can leave the entry of an effect that is gone.
		this.#builds = this.#builds.filter((node) => {
			const data = childOf(node, RT_BUILD_ATOM)?.data;
			return !data || data.length < 12 || viewOf(data).getUint32(8, true) !== shapeId || viewOf(data).getUint32(4, true) !== build;
		});
		const background = byParagraph || spec.effect === 'boldFlash' ? 0 : 1;
		this.#builds.push(
			container(RT_PARAGRAPH_BUILD, [
				atom(RT_BUILD_ATOM, new ByteWriter().u32(1).u32(build).u32(shapeId).u32(1).toBytes()),
				atom(RT_PARAGRAPH_BUILD_ATOM, new ByteWriter().u32(byParagraph ? 1 : 3).u32(1).u32(background).u32(0).toBytes(), 0, 1),
			]),
		);
	}
	#trigger(trigger: PptAnimationTrigger): number {
		return Object.hasOwn(TRIGGERS, trigger) ? TRIGGERS[trigger] : refuse('Unknown animation trigger');
	}
	retime(index: number, { trigger, delayMs, durationMs, path }: PptAnimationTiming): void {
		const { node, items, item } = this.#effectAt(index);
		if (trigger !== undefined) setVariant(item.effect, VAR.nodeType, this.#trigger(trigger));
		if (delayMs !== undefined) {
			checkDelay(delayMs);
			setDelay(item.effect, delayMs);
		}
		if (durationMs !== undefined) {
			checkDuration(durationMs);
			setDuration(item.effect, durationMs);
		}
		if (path !== undefined) setPath(item.effect, path);
		item.changed = true;
		this.#store(node, items);
	}
	move(from: number, to: number): void {
		const { node, items, item } = this.#effectAt(from);
		const { items: target, item: other } = Number.isInteger(to) && to >= 0 ? (from === to ? { items, item } : this.#visible(to)) : refuse('Animation position is out of range');
		if (target !== items && !target.some(({ effect }) => items.some((mine) => mine.effect === effect)))
			refuse('An effect that starts by clicking a shape has no place in the main sequence');
		const at = items.findIndex(({ effect }) => effect === other.effect);
		const next = items.filter((mine) => mine !== item);
		next.splice(at, 0, item);
		this.#store(node, next);
	}
	#visible(index: number): { items: Item[]; item: Item } {
		const count = this.#lists().flatMap(({ items }) => items.filter(({ effect }) => effectTargets(effect).length)).length;
		return index < count ? this.#effectAt(index) : refuse('Animation position is out of range');
	}
	remove(index: number): void {
		const { effect } = this.#effectAt(index).item;
		this.drop((node) => node === effect);
	}
	drop(gone: (effect: PptNode) => boolean, starter: (shapeId: number) => boolean = () => false): void {
		this.items = this.items.filter(({ effect }) => !gone(effect));
		for (const sequence of this.#interactive) prune(sequence, gone);
		const targetGone = (node: PptNode): boolean => {
			const target = childOf(node, TN.target);
			return target !== undefined && [...visuals(target)].some(({ shapeId }) => starter(shapeId));
		};
		this.#root.children = this.#root.children!.filter(
			(node) =>
				node === this.#main ||
				// Players of sounds and movies stand next to the sequences.
				(!childOf(node, TN.sequence) && !targetGone(node)) ||
				(childOf(node, TN.sequence) !== undefined && childrenOf(node, TN.node).length > 0 && !childrenOf(node, TN.condition).some((item) => [...visuals(item)].some(({ shapeId }) => starter(shapeId)))),
		);
	}
	/** Apply `change` to every target of the main and the interactive sequences. */
	retarget(change: (target: Visual) => boolean): void {
		this.drop((effect) => effectTargets(effect).filter((target) => !change(target)).length > 0);
	}
	/** Records of the slide's tag, with the shapes' older records brought in line. */
	save(records: readonly PptNode[]): PptNode[] {
		arrange(this.#main, this.items);
		const live = new Map<number, Set<number>>();
		for (const { node } of walk(this.#root))
			if (node.type === TN.node && isEffect(node))
				for (const { shapeId } of effectTargets(node)) {
					const groups = live.get(shapeId) ?? new Set<number>();
					live.set(shapeId, groups.add(nodeVariant(node, VAR.group) ?? 0));
				}
		this.#builds = this.#builds.filter((build) => {
			const data = childOf(build, RT_BUILD_ATOM)?.data;
			if (!data || data.length < 12) return true;
			return live.get(viewOf(data).getUint32(8, true))?.has(viewOf(data).getUint32(4, true)) === true;
		});
		for (const { shape } of shapesOf(this.#sheet)) this.#syncShape(shape);
		const own: readonly number[] = [TN.node, RT_BUILDS, RT_HASH, ...COPIES];
		const rest = records.filter((node) => !own.includes(node.type));
		const players = childrenOf(this.#root, TN.node).some((node) => !childOf(node, TN.sequence));
		if (!live.size && !players) return rest;
		if (!this.items.length && players) this.#root.children = this.#root.children!.filter((node) => node !== this.#main);
		return [
			...rest,
			atom(RT_HASH, new ByteWriter().u32(hashOf(this.#sheet)).toBytes()),
			this.#root,
			...(this.#builds.length ? [container(RT_BUILDS, this.#builds)] : []),
		];
	}
	/** The older record describes a shape's first entrance. */
	#syncShape(shape: PptNode): void {
		const id = shapeIdOf(shape);
		const mine = this.items.map((item, index) => ({ ...item, index, name: nameEffect(item.effect) })).filter(({ effect }) => effectTargets(effect)[0]?.shapeId === id);
		const first = mine.find(({ name }) => name.effectClass === 'entrance') ?? mine.find(({ name }) => name.effectClass === 'media');
		const info = infoOf(shape);
		if (!first) {
			if (!info) return;
			const client = childOf(shape, OA.ClientData)!;
			client.children = client.children!.filter((node) => node !== info);
			if (!client.children.length) shape.children = shape.children!.filter((node) => node !== client);
			return;
		}
		let data = infoAtomOf(shape);
		const media = first.name.effectClass === 'media';
		if (!data) {
			if (info) return;
			const text = effectTargets(first.effect)[0]!.end >= 0;
			data = atom(
				RT_INFO_ATOM,
				new ByteWriter().u32(0x07000000).u32(media ? 0 : text ? 0x0400 : 0x4400).u32(0).u32(0).u16(0).u16(media ? 0 : 1).u8(media ? 0 : text ? 2 : 1).u8(0).u8(0).u8(0).u32(0).toBytes(),
				0,
				1,
			);
			insertClientRecord(clientData(shape), container(RT_INFO, [data]));
		}
		const motion = first.name.effectClass === 'entrance' && first.name.effect ? MOTIONS[first.name.effect as PptMotionEffect] : undefined;
		const automatic = nodeVariant(first.effect, VAR.nodeType) !== NODE_TYPE.click;
		patched(data, (view) => {
			view.setUint8(4, (view.getUint8(4) & ~0x0c) | (automatic ? 4 : 0));
			view.setInt32(12, automatic ? delayOf(first.effect) : 0, true);
			view.setInt16(16, first.index + 2, true);
			const player = this.players(id)[0];
			if (player) {
				const hides = childOf(player, TN.props)?.children?.some((node) => node.instance === VAR.hideWhenStopped && node.data?.[0] === 0 && node.data[1] === 1);
				view.setUint16(4, (view.getUint16(4, true) & ~0x1100) | (mine.some(({ name }) => name.effectClass === 'media') ? 0x0100 : 0) | (hides ? 0x1000 : 0), true);
				view.setUint16(18, nodeVariant(player, VAR.slideCount) ?? 0, true);
			}
			if (!motion) return;
			view.setUint8(21, motion.old ?? 0);
			view.setUint8(22, (first.name.direction && motion.ways?.[first.name.direction]?.[1]) ?? motion.oldWay ?? 0);
		});
	}
}

function write(session: EditSession, sheetId: number, records: PptNode[]): void {
	const sheet = session.edit(sheetId, 'Slide');
	if (!records.length && !readTag(sheet, PPT10)) return;
	writeTag(sheet, PPT10, records, (tags) => {
		const before: readonly number[] = [RT.Drawing, RT.ColorSchemeAtom, RT.CString];
		const last = sheet.children!.reduce((found, node, i) => (before.includes(node.type) ? i : found), -1);
		sheet.children!.splice(last + 1, 0, tags);
	});
}
const COPY_REFUSAL = 'Slide has an OOXML copy of its animations';
/** Whether the slide has effects that only its OOXML copy can hold; decides what happens to the copy. */
function keepsCopy(session: EditSession, sheet: PptNode): boolean {
	if (!session.discardMirrors) {
		// PowerPoint never puts one inside the tag, so its meaning there is not known.
		if (readTag(sheet, PPT10)?.some((node) => COPIES.includes(node.type))) refuse(COPY_REFUSAL);
		if (!copiedAnimations(sheet)) return false;
		return session.updateMirrors || refuse(COPY_REFUSAL);
	}
	sheet.children = sheet.children!.filter((node) => !COPIES.includes(node.type));
	return false;
}
export function editAnimations(session: EditSession, sheetId: number, change: (timeline: Timeline) => void): void {
	keepsCopy(session, session.edit(sheetId, 'Slide'));
	editTree(session, sheetId, change);
}
function editTree(session: EditSession, sheetId: number, change: (timeline: Timeline) => void): void {
	const sheet = session.edit(sheetId, 'Slide');
	const records = readTag(sheet, PPT10) ?? [];
	const timeline = new Timeline(session, sheetId, records);
	change(timeline);
	write(session, sheetId, timeline.save(records));
}
/** Effect of the whole list: one of the OOXML copy, or its position in the time tree. */
function locate(sheet: PptNode, index: number): { copied: true } | { own: number } {
	const { effects, total } = copiedAnimations(sheet)!;
	if (!Number.isInteger(index) || index < 0 || index >= total) refuse('Slide has no such animation');
	return effects.some((effect) => effect.index === index) ? { copied: true } : { own: index - effects.filter((effect) => effect.index < index).length };
}
export function addAnimation(session: EditSession, sheetId: number, shapeId: number, options: PptAnimationOptions): void {
	const sheet = session.edit(sheetId, 'Slide');
	const { index, onClickOf } = options;
	const kept = keepsCopy(session, sheet);
	const place = kept && index !== undefined ? reserveTiming(sheet, typeof onClickOf === 'object' ? onClickOf.shapeId : onClickOf, index) : index;
	editTree(session, sheetId, (timeline) => timeline.add(shapeId, place === undefined ? options : { ...options, index: place }));
}
export function retimeAnimation(session: EditSession, sheetId: number, index: number, change: PptAnimationTiming): void {
	const sheet = session.edit(sheetId, 'Slide');
	const found = keepsCopy(session, sheet) ? locate(sheet, index) : { own: index };
	if ('own' in found) {
		editTree(session, sheetId, (timeline) => timeline.retime(found.own, change));
		return;
	}
	const { trigger, delayMs, durationMs, path } = change;
	if (path !== undefined) refuse('Only a motion path effect has a path');
	if (delayMs !== undefined) checkDelay(delayMs);
	if (durationMs !== undefined) checkDuration(durationMs);
	editTimingCopy(sheet, (timing) => {
		const { effect, sequence } = orderedEffects(timing)[index]!;
		if (trigger !== undefined && trigger !== 'click' && starterInCopy(sequence) && effectsOf(sequence)[0] === effect) refuse(FIRST_BY_CLICK);
		retimeEffect(effect, { ...(trigger === undefined ? {} : { trigger }), ...(delayMs === undefined ? {} : { delayMs }), ...(durationMs === undefined ? {} : { durationMs }) });
	});
}
export function moveAnimation(session: EditSession, sheetId: number, from: number, to: number): void {
	const sheet = session.edit(sheetId, 'Slide');
	if (!keepsCopy(session, sheet)) {
		editTree(session, sheetId, (timeline) => timeline.move(from, to));
		return;
	}
	const [moved] = [locate(sheet, from), locate(sheet, to)];
	const { effects } = copiedAnimations(sheet)!;
	const copied = new Set(effects.map((effect) => effect.index));
	// Order of the effects of the time tree once the whole list has changed.
	const order = Array.from({ length: copiedAnimations(sheet)!.total }, (_, i) => i).filter((i) => i !== from);
	order.splice(to, 0, from);
	const target = order.filter((i) => !copied.has(i)).indexOf(from);
	editTimingCopy(sheet, (timing) => {
		const list = orderedEffects(timing);
		const { effect, sequence } = list[from]!;
		if (list[to]!.sequence !== sequence) refuse('An effect that starts by clicking a shape has no place in the main sequence');
		const start = list.findIndex((item) => item.sequence === sequence);
		const own = effectsOf(sequence).filter((item) => item !== effect);
		own.splice(to - start, 0, effect);
		if (starterInCopy(sequence) && copied.has(from) && isLater(own[0]!)) refuse(FIRST_BY_CLICK);
		setEffects(sequence, own);
	});
	if ('own' in moved && target !== moved.own) editTree(session, sheetId, (timeline) => timeline.move(moved.own, target));
}
/** Remove every effect of a slide, whatever its form. */
export function clearAnimations(session: EditSession, sheetId: number): void {
	const sheet = session.edit(sheetId, 'Slide');
	const records = readTag(sheet, PPT10);
	const own: readonly number[] = [TN.node, RT_BUILDS, RT_HASH, ...COPIES];
	sheet.children = sheet.children!.filter((node) => !COPIES.includes(node.type));
	for (const { shape } of shapesOf(sheet)) dropInfo(shape);
	if (!records?.some((node) => own.includes(node.type))) return;
	const root = records.find((node) => node.type === TN.node);
	if (!root || !childrenOf(root, TN.node).some((node) => !childOf(node, TN.sequence))) {
		write(session, sheetId, records.filter((node) => !own.includes(node.type)));
		return;
	}
	// The players of sounds and movies are not effects.
	const kept = records.filter((node) => !COPIES.includes(node.type));
	const timeline = new Timeline(session, sheetId, kept);
	timeline.drop(() => true);
	write(session, sheetId, timeline.save(kept));
}
function dropInfo(shape: PptNode): void {
	const client = childOf(shape, OA.ClientData);
	const info = infoOf(shape);
	if (!client || !info) return;
	client.children = client.children!.filter((node) => node !== info);
	if (!client.children.length) shape.children = shape.children!.filter((node) => node !== client);
}
/** Take one effect out. A slide with only older records does not need converting for that. */
export function removeAnimation(session: EditSession, sheetId: number, index: number): void {
	const sheet = session.edit(sheetId, 'Slide');
	if (keepsCopy(session, sheet)) {
		const found = locate(sheet, index);
		if ('own' in found) editTree(session, sheetId, (timeline) => timeline.remove(found.own));
		else
			editTimingCopy(sheet, (timing) => {
				const { effect, sequence } = orderedEffects(timing)[index]!;
				const left = effectsOf(sequence).filter((item) => item !== effect);
				if (starterInCopy(sequence) && left[0] && isLater(left[0])) refuse(FIRST_BY_CLICK);
				setEffects(sequence, left);
			});
		return;
	}
	if (readTag(sheet, PPT10)?.some((node) => node.type === TN.node)) {
		editAnimations(session, sheetId, (timeline) => timeline.remove(index));
		return;
	}
	const old = Number.isInteger(index) ? oldEffects(sheet)[index] : undefined;
	dropInfo(old?.shape ?? refuse('Slide has no such animation'));
}
/** Remove the effects of shapes that are about to be deleted. */
export function releaseAnimations(session: EditSession, sheetId: number, ids: ReadonlySet<number>): void {
	const sheet = session.edit(sheetId, 'Slide');
	const records = readTag(sheet, PPT10);
	const root = records?.find((node) => node.type === TN.node);
	if (!records || !root) return;
	if (![...visuals(root)].some(({ shapeId }) => ids.has(shapeId))) {
		// PowerPoint can leave the build entry of an effect that is gone.
		const builds = records.find((node) => node.type === RT_BUILDS);
		const left = builds?.children?.filter((build) => {
			const data = childOf(build, RT_BUILD_ATOM)?.data;
			return !data || data.length < 12 || !ids.has(viewOf(data).getUint32(8, true));
		});
		if (!builds || !left || left.length === builds.children!.length) return;
		builds.children = left;
		write(session, sheetId, left.length ? records : records.filter((node) => node !== builds));
		return;
	}
	editAnimations(session, sheetId, (timeline) =>
		timeline.drop(
			(effect) => effectTargets(effect).some(({ shapeId }) => ids.has(shapeId)),
			(shapeId) => ids.has(shapeId),
		),
	);
}

/**
 * Follow text edits with the effects that apply to single paragraphs. An
 * effect goes when its range no longer consists of whole paragraphs.
 */
export function moveTextTargets(session: EditSession, sheetId: number, shapeId: number, moves: readonly TextMove[], starts: readonly number[]): void {
	if (!moves.length) return;
	const root = readTag(session.read(sheetId), PPT10)?.find((node) => node.type === TN.node);
	const texts = root ? [...visuals(root)].filter((target) => target.shapeId === shapeId && target.end >= 0) : [];
	const shift = (position: number): number =>
		moves.reduce((at, { start, end, length }) => (at <= start ? at : at >= end ? at + length - (end - start) : start + length), position);
	if (texts.every(({ start, end }) => shift(start) === start && shift(end) === end)) return;
	editAnimations(session, sheetId, (timeline) =>
		timeline.retarget((target) => {
			if (target.shapeId !== shapeId || target.end < 0) return true;
			const [start, end] = [shift(target.start), shift(target.end)];
			patched(target.node, (view) => {
				view.setInt32(12, start, true);
				view.setInt32(16, end, true);
			});
			return end > start && starts.includes(start) && starts.includes(end);
		}),
	);
}
