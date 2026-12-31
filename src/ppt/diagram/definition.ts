/**
 * Reads a SmartArt layout definition (ECMA-376 part 1, 21.4.2) into the form
 * that the layout engine works with.
 *
 * @module ppt/diagram/definition
 */

import { attribute, child, childrenNamed, elements, type XmlElement } from '../ooxml/xml.js';
import { extraFormat, extraLevels } from './extras.js';

/** The graphic cannot be laid out here. */
export class Unlaid extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'Unlaid';
	}
}

/** One step along an axis of the data. */
export interface AxisStep {
	readonly axis: string;
	readonly type: string;
	readonly start: number;
	readonly count: number;
	readonly step: number;
	readonly hideLast: boolean;
}
export type Relation = 'self' | 'ch' | 'des';
export interface Selector {
	readonly relation: Relation;
	/** Name of layout nodes; empty for any. */
	readonly name: string;
	/** Type of the points that the layout nodes stand for. */
	readonly points: string;
}
export interface Constraint {
	readonly type: string;
	readonly target: Selector;
	readonly refType: string | undefined;
	readonly source: Selector;
	readonly factor: number;
	readonly value: number;
	readonly operator: 'none' | 'equ' | 'gte' | 'lte';
}
export interface Rule {
	readonly type: string;
	readonly target: Selector;
	readonly value: number;
	readonly factor: number;
	readonly max: number;
}
export interface ShapeSpec {
	/** Preset name; 'none' for no shape and 'conn' for a connector. */
	readonly type: string;
	readonly rotation: number;
	readonly zOrder: number;
	readonly hidden: boolean;
	/** Whether the shape is a place for a picture. */
	readonly picture: boolean;
	readonly adjustments: ReadonlyMap<number, number>;
	/** Fill, line and effects that the layout gives the shape itself (`dgm1612:spPr`). */
	readonly format: readonly XmlElement[];
}
export interface Algorithm {
	readonly type: string;
	readonly params: ReadonlyMap<string, string>;
}
export interface Condition {
	readonly steps: readonly AxisStep[];
	readonly func: string;
	readonly argument: string;
	readonly operator: string;
	readonly value: string;
}
export interface NodeSpec {
	readonly kind: 'node';
	readonly name: string;
	readonly label: string;
	readonly topFirst: boolean;
	readonly moveWith: string;
	readonly body: readonly Item[];
}
export interface Loop {
	readonly kind: 'forEach';
	/** Name of the loop that this one repeats; empty for one of its own. */
	readonly ref: string;
	readonly steps: readonly AxisStep[];
	readonly body: readonly Item[];
}
export type Item =
	| NodeSpec
	| Loop
	| { readonly kind: 'choose'; readonly options: readonly { readonly test: Condition | undefined; readonly body: readonly Item[] }[] }
	| { readonly kind: 'algorithm'; readonly algorithm: Algorithm }
	| { readonly kind: 'shape'; readonly shape: ShapeSpec }
	| { readonly kind: 'content'; readonly steps: readonly AxisStep[] }
	| { readonly kind: 'constraints'; readonly list: readonly Constraint[] }
	| { readonly kind: 'rules'; readonly list: readonly Rule[] }
	| { readonly kind: 'variables'; readonly values: ReadonlyMap<string, string> };
export interface LayoutDefinition {
	readonly root: NodeSpec;
	/** Loops by name, for those that repeat another one. */
	readonly loops: ReadonlyMap<string, Loop>;
	/** Formats of paragraphs by the level of their node (`dgm1612:lstStyle`), from 1 on. */
	readonly levels: ReadonlyMap<number, XmlElement>;
}

const flag = (node: XmlElement, name: string, standard: boolean): boolean => {
	const value = attribute(node, name);
	return value === undefined ? standard : value === '1' || value === 'true';
};
const words = (node: XmlElement, name: string): string[] => (attribute(node, name) ?? '').split(/\s+/).filter(Boolean);
/** NaN stands for "not given", INF for no limit. */
const real = (text: string | undefined, standard: number): number => (text === undefined ? standard : text === 'INF' ? Infinity : text === '-INF' ? -Infinity : Number(text));

export function axisSteps(node: XmlElement): AxisStep[] {
	const [types, starts, counts, steps, hides] = ['ptType', 'st', 'cnt', 'step', 'hideLastTrans'].map((name) => words(node, name));
	const whole = (list: readonly string[], i: number, standard: number): number => {
		const value = list[i] === undefined ? standard : Number(list[i]);
		return Number.isInteger(value) ? value : standard;
	};
	return words(node, 'axis').map((axis, i) => ({
		axis,
		type: types![i] ?? 'all',
		start: whole(starts!, i, 1),
		count: whole(counts!, i, 0),
		step: whole(steps!, i, 1),
		hideLast: !['0', 'false'].includes(hides![i] ?? '1'),
	}));
}
const selector = (node: XmlElement, prefix: '' | 'ref'): Selector => {
	const name = (key: string): string => (prefix ? prefix + key[0]!.toUpperCase() + key.slice(1) : key);
	const relation = attribute(node, name('for'));
	return { relation: relation === 'ch' || relation === 'des' ? relation : 'self', name: attribute(node, name('forName')) ?? '', points: attribute(node, name('ptType')) ?? 'all' };
};
const constraint = (node: XmlElement): Constraint => {
	const [refType, operator] = [attribute(node, 'refType'), attribute(node, 'op')];
	return {
		type: attribute(node, 'type') ?? '',
		target: selector(node, ''),
		refType: refType === 'none' ? undefined : refType,
		source: selector(node, 'ref'),
		factor: real(attribute(node, 'fact'), 1),
		value: real(attribute(node, 'val'), 0),
		operator: operator === 'equ' || operator === 'gte' || operator === 'lte' ? operator : 'none',
	};
};
const rule = (node: XmlElement): Rule => ({
	type: attribute(node, 'type') ?? '',
	target: selector(node, ''),
	value: real(attribute(node, 'val'), NaN),
	factor: real(attribute(node, 'fact'), NaN),
	max: real(attribute(node, 'max'), NaN),
});
/** Elements that later versions put into the extensions of an element. */
const extension = (node: XmlElement, name: string): XmlElement[] => childrenNamed(child(node, 'dgm:extLst') ?? node, 'a:ext').flatMap((item) => childrenNamed(item, name));
function shape(node: XmlElement, standard: readonly XmlElement[]): ShapeSpec {
	const adjustments = new Map<number, number>();
	const format = extension(node, 'dgm1612:spPr').flatMap(elements).map(checked);
	for (const item of childrenNamed(child(node, 'dgm:adjLst') ?? node, 'dgm:adj')) adjustments.set(Number(attribute(item, 'idx')), Number(attribute(item, 'val')));
	return {
		type: attribute(node, 'type') ?? 'none',
		rotation: Number(attribute(node, 'rot') ?? 0) || 0,
		zOrder: Number(attribute(node, 'zOrderOff') ?? 0) || 0,
		hidden: flag(node, 'hideGeom', false),
		picture: flag(node, 'blipPhldr', false),
		adjustments,
		format: format.length ? format : standard,
	};
}

export function readLayout(root: XmlElement): LayoutDefinition {
	const id = attribute(root, 'uniqueId') ?? '';
	const loops = new Map<string, Loop>();
	const body = (owner: XmlElement, of: string): Item[] => elements(owner).flatMap((node): Item[] => {
		switch (node.name) {
			case 'dgm:layoutNode':
				return [layoutNode(node)];
			case 'dgm:forEach': {
				const loop: Loop = { kind: 'forEach', ref: attribute(node, 'ref') ?? '', steps: axisSteps(node), body: body(node, of) };
				const name = attribute(node, 'name');
				if (name && !loop.ref) loops.set(name, loop);
				return [loop];
			}
			case 'dgm:choose':
				return [{ kind: 'choose', options: elements(node).filter((item) => item.name === 'dgm:if' || item.name === 'dgm:else').map((item) => ({
					test: item.name === 'dgm:else' ? undefined : { steps: axisSteps(item), func: attribute(item, 'func') ?? '', argument: attribute(item, 'arg') ?? '', operator: attribute(item, 'op') ?? '', value: attribute(item, 'val') ?? '' },
					body: body(item, of),
				})) }];
			case 'dgm:alg':
				return [{ kind: 'algorithm', algorithm: { type: attribute(node, 'type') ?? '', params: new Map(childrenNamed(node, 'dgm:param').map((item) => [attribute(item, 'type') ?? '', attribute(item, 'val') ?? ''])) } }];
			case 'dgm:shape':
				return [{ kind: 'shape', shape: shape(node, extraFormat(id, of)) }];
			case 'dgm:presOf':
				return [{ kind: 'content', steps: axisSteps(node) }];
			case 'dgm:constrLst':
				return [{ kind: 'constraints', list: childrenNamed(node, 'dgm:constr').map(constraint) }];
			case 'dgm:ruleLst':
				return [{ kind: 'rules', list: childrenNamed(node, 'dgm:rule').map(rule) }];
			case 'dgm:varLst':
				return [{ kind: 'variables', values: readVariables(node) }];
			default:
				return [];
		}
	});
	const layoutNode = (node: XmlElement): NodeSpec => ({ kind: 'node', name: attribute(node, 'name') ?? '', label: attribute(node, 'styleLbl') ?? '', topFirst: attribute(node, 'chOrder') === 't', moveWith: attribute(node, 'moveWith') ?? '', body: body(node, attribute(node, 'name') ?? '') });
	const top = child(root, 'dgm:layoutNode');
	if (!top) throw new Unlaid('Layout definition has no layout node');
	const levels = new Map(extension(root, 'dgm1612:lstStyle').flatMap(elements).flatMap((item) => {
		const level = /^a:lvl([1-9])pPr$/.exec(item.name)?.[1];
		return level ? [[Number(level), checked(item)] as const] : [];
	}));
	return { root: layoutNode(top), loops, levels: levels.size ? levels : extraLevels(id) };
}
/** A format of the layout goes into the drawing as it is, so its values have to be ones that can stand there. A picture would be one of another part. */
function checked(item: XmlElement): XmlElement {
	if (/^a:(?:blip|blipFill|buBlip)$/.test(item.name)) throw new Unlaid('Layout has a format with a picture');
	for (const [, name, value] of item.head.matchAll(/\s([\w:]+)\s*=\s*["']([^"']*)["']/g)) {
		const isGood = name === 'b' || name === 'i' ? /^(?:[01]|true|false)$/.test(value!) : name === 'typeface' || name!.startsWith('xmlns') || (/^-?\w{1,64}$/.test(value!) && !/^-?(?:NaN|INF|Infinity)$/i.test(value!));
		if (!isGood) throw new Unlaid(`Layout has a format with the unknown value ${value!.slice(0, 40)}`);
	}
	elements(item).forEach(checked);
	return item;
}
/** Values that a variable has when it is named without one. */
const STANDARD: Readonly<Record<string, string>> = { orgChart: '0', chMax: '-1', chPref: '-1', bulletEnabled: '0', dir: 'norm', hierBranch: 'std', animOne: 'one', animLvl: 'none', resizeHandles: 'rel' };
export const readVariables = (list: XmlElement): Map<string, string> =>
	new Map(elements(list).map((item) => {
		const name = item.name.replace(/^dgm:/, '');
		return [name, attribute(item, 'val') ?? STANDARD[name] ?? ''];
	}));
