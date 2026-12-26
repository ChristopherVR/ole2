/**
 * Sequences, click steps and effects of a `p:timing` element.
 *
 * @module ppt/ooxml/timing-steps
 */

import { refuse } from '../edit/text-body.js';
import { nameOf, type EffectName } from '../edit/time-nodes.js';
import { attribute, child, element, elements, isElement, removeChildren, setAttribute, type XmlElement } from './xml.js';

const CLASSES = ['', 'entr', 'exit', 'emph', 'path', 'verb', 'mediacall'];
const NODE_TYPES = { click: 'clickEffect', withPrevious: 'withEffect', afterPrevious: 'afterEffect' } as const;
type Trigger = keyof typeof NODE_TYPES;

export interface CopiedEffect extends EffectName {
	/** Position among all effects of the slide. */
	index: number;
	shapeId: number;
	/** Identifier of the part of the graphic. */
	part?: string;
	trigger: Trigger;
	delayMs: number;
	durationMs?: number;
	onClickOf?: number;
}

const timeOf = (node: XmlElement): XmlElement | undefined => child(node, 'p:cTn');
const listOf = (node: XmlElement): XmlElement[] | undefined => {
	const list = child(timeOf(node), 'p:childTnLst');
	return list && elements(list);
};
/** The main sequence and the ones that a shape starts; undefined when the tree has another form. */
export function sequencesOf(timing: XmlElement): XmlElement[] | undefined {
	const root = child(child(timing, 'p:tnLst'), 'p:par');
	const found = (root && listOf(root))?.filter((node) => node.name === 'p:seq');
	const regular = found?.every((sequence) =>
		listOf(sequence)?.every((step) => step.name === 'p:par' && listOf(step)?.every((group) => group.name === 'p:par' && listOf(group)?.every((effect) => effect.name === 'p:par' && timeOf(effect)))),
	);
	return regular ? found : undefined;
}
export const effectsOf = (sequence: XmlElement): XmlElement[] => listOf(sequence)!.flatMap((step) => listOf(step)!.flatMap((group) => listOf(group)!));
/** Shape whose click starts a sequence; 0 for the main one. */
export function starterOf(sequence: XmlElement): number {
	if (attribute(timeOf(sequence)!, 'nodeType') !== 'interactiveSeq') return 0;
	const start = child(timeOf(sequence), 'p:stCondLst') ?? child(sequence, 'p:nextCondLst');
	return (start && [...targetsOf(start)][0]) ?? -1;
}
function* below(node: XmlElement): Generator<XmlElement> {
	yield node;
	for (const item of elements(node)) yield* below(item);
}
/** Numbers of the shapes that an element names. */
export const targetsOf = (node: XmlElement): Set<number> =>
	new Set([...below(node)].filter((item) => item.name === 'p:spTgt').map((item) => Number(attribute(item, 'spid'))));
const partOf = (effect: XmlElement): XmlElement | undefined => [...below(effect)].find((node) => node.name === 'p:graphicEl');
/** Whether the time tree has no form for an effect. */
export const isCopied = (effect: XmlElement): boolean => partOf(effect) !== undefined;

const milliseconds = (value: string | undefined): number => (value !== undefined && /^\d+$/.test(value) ? Number(value) : 0);
const startOf = (time: XmlElement): XmlElement | undefined => child(child(time, 'p:stCondLst'), 'p:cond');
const delayOf = (time: XmlElement): number => milliseconds(startOf(time) && attribute(startOf(time)!, 'delay'));
/** Time nodes of the behaviours of an effect. */
const behaviours = (effect: XmlElement): XmlElement[] =>
	(listOf(effect) ?? []).flatMap((node) => {
		const time = child(child(node, 'p:cBhvr'), 'p:cTn');
		return time ? [time] : [];
	});
const lengthOf = (effect: XmlElement): number =>
	behaviours(effect).reduce((end, time) => {
		const own = milliseconds(attribute(time, 'dur'));
		return own <= 1 ? end : Math.max(end, delayOf(time) + own);
	}, 0);
const triggerOf = (effect: XmlElement): Trigger => {
	const type = attribute(timeOf(effect)!, 'nodeType');
	return type === NODE_TYPES.withPrevious ? 'withPrevious' : type === NODE_TYPES.afterPrevious ? 'afterPrevious' : 'click';
};
/** Whether an effect starts by itself. */
export const isLater = (effect: XmlElement): boolean => triggerOf(effect) !== 'click';

export function copiedEffects(timing: XmlElement, ids: ReadonlyMap<number, number>): { effects: CopiedEffect[]; total: number } {
	const effects: CopiedEffect[] = [];
	const ordered = orderedEffects(timing);
	ordered.forEach(({ effect, sequence }, index) => {
		if (!isCopied(effect)) return;
		const time = timeOf(effect)!;
		const [target] = targetsOf(effect);
		const graphic = elements(partOf(effect)!)[0];
		const part = graphic && attribute(graphic, 'id');
		const starter = starterOf(sequence);
		const length = lengthOf(effect);
		const number = (name: string): number => Number(attribute(time, name) ?? 0) || 0;
		effects.push({
			index,
			shapeId: ids.get(target ?? 0) ?? 0,
			...(part ? { part } : {}),
			...nameOf(number('presetID'), CLASSES.indexOf(attribute(time, 'presetClass') ?? ''), number('presetSubtype')),
			trigger: triggerOf(effect),
			delayMs: delayOf(time),
			...(length ? { durationMs: length } : {}),
			...(starter ? { onClickOf: ids.get(starter) ?? 0 } : {}),
		});
	});
	return { effects, total: ordered.length };
}
/** Effects in the order callers see them. */
export function orderedEffects(timing: XmlElement): Array<{ effect: XmlElement; sequence: XmlElement }> {
	const sequences = sequencesOf(timing) ?? refuse('OOXML copy has an animation sequence of an unknown form');
	return [...sequences.filter((item) => !starterOf(item)), ...sequences.filter(starterOf)].flatMap((sequence) => effectsOf(sequence).map((effect) => ({ effect, sequence })));
}
/** Put the effects of a sequence in one step; `arrangeSteps` lays them out. */
export function setEffects(sequence: XmlElement, effects: readonly XmlElement[]): void {
	const wrap = (children: XmlElement[]): XmlElement => element('p:par', {}, [element('p:cTn', {}, [element('p:childTnLst', {}, children)])]);
	const list = child(timeOf(sequence), 'p:childTnLst')!;
	list.children = effects.length ? [wrap([wrap([...effects])])] : [];
	list.empty = !effects.length;
}
export function retimeEffect(effect: XmlElement, { trigger, delayMs, durationMs }: { trigger?: Trigger; delayMs?: number; durationMs?: number }): void {
	const time = timeOf(effect)!;
	if (trigger !== undefined) setAttribute(time, 'nodeType', Object.hasOwn(NODE_TYPES, trigger) ? NODE_TYPES[trigger] : refuse('Unknown animation trigger'));
	const setDelay = (node: XmlElement, delay: number): void => setAttribute(startOf(node) ?? refuse('Animation has no start condition'), 'delay', delay);
	if (delayMs !== undefined) setDelay(time, delayMs);
	if (durationMs === undefined) return;
	const old = lengthOf(effect);
	if (!old) refuse('This animation effect has no duration');
	for (const node of behaviours(effect)) {
		const [own, delay] = [milliseconds(attribute(node, 'dur')), delayOf(node)];
		if (own <= 1) {
			// The step that hides a shape comes just before the end.
			if (delay) setDelay(node, delay === old - 1 ? durationMs - 1 : Math.round((delay * durationMs) / old));
			continue;
		}
		if (delay) setDelay(node, Math.round((delay * durationMs) / old));
		setAttribute(node, 'dur', Math.max(2, Math.round((own * durationMs) / old)));
	}
}

/** Lay the effects of every sequence out in click steps, and number all time nodes again. */
export function arrangeSteps(timing: XmlElement): void {
	const time = (delay: number | 'indefinite', type: string, children: XmlElement[], more: XmlElement[] = []): XmlElement =>
		element('p:par', {}, [
			element('p:cTn', { fill: 'hold', nodeType: type }, [element('p:stCondLst', {}, [element('p:cond', { delay }), ...more]), element('p:childTnLst', {}, children)]),
		]);
	for (const sequence of sequencesOf(timing)!) {
		const interactive = starterOf(sequence) !== 0;
		const steps: XmlElement[][] = [];
		for (const effect of effectsOf(sequence)) {
			if (!steps.length || triggerOf(effect) === 'click') steps.push([]);
			steps[steps.length - 1]!.push(effect);
		}
		const list = child(timeOf(sequence), 'p:childTnLst')!;
		list.children = steps.map((step, index) => {
			const groups: Array<{ begin: number; effects: XmlElement[] }> = [];
			let end = 0;
			for (const effect of step) {
				if (!groups.length || triggerOf(effect) === 'afterPrevious') groups.push({ begin: end, effects: [] });
				const group = groups[groups.length - 1]!;
				group.effects.push(effect);
				end = Math.max(end, group.begin + delayOf(timeOf(effect)!) + lengthOf(effect));
			}
			const own = groups.map(({ begin, effects }) => time(begin, triggerOf(effects[0]!) === 'afterPrevious' ? 'afterGroup' : 'withGroup', effects));
			// Without a first click the sequence itself starts the step.
			const byClick = interactive || triggerOf(step[0]!) === 'click';
			return time(interactive && !index ? 0 : 'indefinite', 'clickPar', own, byClick ? [] : [element('p:cond', { evt: 'onBegin', delay: 0 }, [element('p:tn', { val: 2 })])]);
		});
	}
	// An empty sequence takes no part.
	const root = child(timeOf(child(child(timing, 'p:tnLst'), 'p:par')!), 'p:childTnLst')!;
	root.children = root.children.filter((node) => !isElement(node) || node.name !== 'p:seq' || effectsOf(node).length);
	removeChildren(timing, elements(child(timing, 'p:bldLst') ?? timing).length ? [] : ['p:bldLst']);
	// References to the main sequence, which comes second, stay right.
	let id = 0;
	for (const node of below(timing)) if (node.name === 'p:cTn') setAttribute(node, 'id', ++id);
}
