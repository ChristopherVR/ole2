/**
 * The time tree of a slide as the `p:timing` element that PowerPoint writes for
 * the same animations ([MS-PPT] 2.8.15 and following, ECMA-376 19.5).
 *
 * @module ppt/ooxml/timing-xml
 */

import { childOf, childrenOf, viewOf, type PptNode } from '../edit/record-node.js';
import { NODE_TYPE, nodeVariant, TN, VAR } from '../edit/time-nodes.js';
import { refuse } from '../edit/text-body.js';
import { element, type XmlElement } from './xml.js';

export interface TimingTargets {
	/** Number that the copy uses for a shape. */
	shape(shapeId: number): number;
	/** First and last paragraph of a range of whole paragraphs. */
	paragraphs(shapeId: number, start: number, end: number): readonly [number, number] | undefined;
}

type Attributes = Record<string, string | number | undefined>;

const FILL = ['', 'remove', 'freeze', 'hold', 'transition'];
const RESTART = ['', 'always', 'whenNotActive', 'never'];
const CLASS = ['', 'entr', 'exit', 'emph', 'path', 'verb', 'mediacall'];
const NODE = ['', 'clickEffect', 'withEffect', 'afterEffect', 'mainSeq', 'interactiveSeq', 'clickPar', 'withGroup', 'afterGroup', 'tmRoot'];
const EVENT: Readonly<Record<number, string>> = { 1: 'onBegin', 3: 'begin', 4: 'end', 5: 'onClick', 7: 'onMouseOver', 9: 'onNext', 10: 'onPrev', 11: 'onStopAudio' };
const RUNTIME = ['first', 'last', 'all'];
const VALUE_TYPE = ['str', 'num', 'clr'];
const CALC = ['discrete', 'lin', 'fmla'];
const TIME_FILTER = 16;
const EVENT_FILTER = 17;
const POINT_TYPES = 10;

const unknown = (): never => refuse('OOXML copy cannot follow an animation of an unknown form');
const pick = (list: readonly string[] | Readonly<Record<number, string>>, index: number): string => (list as Record<number, string>)[index] || unknown();
/** PowerPoint keeps fractions as single precision and writes them with few digits. */
const short = (value: number): string => String(Number(value.toPrecision(7)));

function words(node: PptNode | undefined, count: number): DataView {
	const data = node?.data;
	return data && data.length >= count * 4 ? viewOf(data) : unknown();
}
/** Value of a variant record: a flag, a number or text. */
function valueOf(node: PptNode | undefined): string | number | boolean | undefined {
	const data = node?.data;
	if (!data?.length) return undefined;
	const view = viewOf(data);
	if (data[0] === 0) return data[1] === 1;
	if (data[0] === 1 && data.length === 5) return view.getInt32(1, true);
	if (data[0] === 2 && data.length === 5) return view.getFloat32(1, true);
	if (data[0] !== 3) return unknown();
	let text = '';
	for (let at = 1; at + 1 < data.length; at += 2) text += String.fromCharCode(view.getUint16(at, true));
	return text.replace(/\0+$/, '');
}
const variantOf = (node: PptNode, instance: number): string | number | boolean | undefined => valueOf(childOf(node, TN.variant, instance));
const textAt = (node: PptNode, instance: number): string | undefined => {
	const value = variantOf(node, instance);
	return value === undefined || typeof value === 'string' ? value : unknown();
};
const delayText = (value: number): string => (value === -1 ? 'indefinite' : String(value));

/** Writer of one tree; the time nodes are numbered in the order they are written. */
export class TimingWriter {
	readonly #targets: TimingTargets;
	#id = 0;
	constructor(targets: TimingTargets) {
		this.#targets = targets;
	}
	write(root: PptNode, builds: readonly PptNode[]): XmlElement {
		const list = builds.map((node) => this.build(node));
		return element('p:timing', {}, [element('p:tnLst', {}, [this.node(root)]), ...(list.length ? [element('p:bldLst', {}, list)] : [])]);
	}
	/** Entry of the list that says how shapes and their text take part. */
	build(node: PptNode): XmlElement {
		const [atom, paragraph] = [childOf(node, 0x2b03), childOf(node, 0x2b09)];
		if (node.type !== 0x2b08) unknown();
		const [own, how] = [words(atom, 4), words(paragraph, 4)];
		const [kind, level, background, reverse] = [0, 4, 8].map((at) => how.getUint32(at, true)).concat(how.getUint8(12)) as [number, number, number, number];
		const delay = paragraph!.data!.length >= 16 ? how.getUint8(13) : 0;
		if (delay || kind > 3) unknown();
		return element('p:bldP', {
			spid: this.#targets.shape(own.getUint32(8, true)),
			grpId: own.getUint32(4, true),
			...(kind === 1 ? { build: 'p' } : kind === 0 ? { build: 'allAtOnce' } : kind === 2 ? { build: 'cust' } : {}),
			...(kind === 1 && level > 1 ? { bldLvl: level } : {}),
			...(background ? { animBg: 1 } : {}),
			...(reverse ? { rev: 1 } : {}),
		});
	}
	node(node: PptNode): XmlElement {
		const behavior = node.children!.find((item) => [TN.animate, TN.color, TN.effect, TN.motion, TN.rotate, TN.scale, TN.set, TN.command].includes(item.type as never));
		if (behavior) return this.#behavior(node, behavior);
		const sequence = childOf(node, TN.sequence);
		if (!sequence) {
			// Players of sounds and movies need parts that this writer does not make.
			if (childOf(node, TN.target)) unknown();
			return element('p:par', {}, [this.#common(node)]);
		}
		const view = words(sequence, 5);
		const flags = view.getUint32(16, true);
		const common = this.#common(node);
		const list = (instance: number, name: string): XmlElement[] => {
			const found = childrenOf(node, TN.condition).filter((item) => item.instance === instance);
			return found.length ? [element(name, {}, found.map((item) => this.#condition(item)))] : [];
		};
		return element(
			'p:seq',
			{
				...(flags & 1 ? { concurrent: view.getUint32(0, true) } : {}),
				...(flags & 4 ? { prevAc: view.getUint32(8, true) === 1 ? 'skipTimed' : 'none' } : {}),
				...(flags & 2 ? { nextAc: view.getUint32(4, true) === 1 ? 'seek' : 'none' } : {}),
			},
			[common, ...list(4, 'p:prevCondLst'), ...list(3, 'p:nextCondLst')],
		);
	}
	#condition(node: PptNode, name = 'p:cond'): XmlElement {
		const view = words(childOf(node, TN.conditionAtom), 4);
		const [object, event, id, delay] = [0, 4, 8, 12].map((at) => view.getInt32(at, true)) as [number, number, number, number];
		const target = childOf(node, TN.target);
		const inner = object === 1 ? [this.#target(target ?? unknown())] : object === 2 ? [element('p:tn', { val: id })] : object === 3 ? [element('p:rtn', { val: pick(RUNTIME, id) })] : [];
		return element(name, { ...(event ? { evt: pick(EVENT, event) } : {}), delay: delayText(delay) }, inner);
	}
	#target(node: PptNode): XmlElement {
		const [target] = node.children ?? [];
		if (target?.type === TN.slideTarget) return element('p:tgtEl', {}, [element('p:sldTgt')]);
		if (target?.type !== TN.visual) return unknown();
		const view = words(target, 5);
		const [kind, reference, shapeId, start, end] = [0, 4, 8, 12, 16].map((at) => view.getInt32(at, true)) as [number, number, number, number, number];
		if (reference !== 1 || (kind !== 0 && kind !== 2)) unknown();
		const inner: XmlElement[] = [];
		if (kind === 2) {
			const range = this.#targets.paragraphs(shapeId, start, end) ?? refuse('OOXML copy cannot follow an effect on part of a paragraph');
			inner.push(element('p:txEl', {}, [element('p:pRg', { st: range[0], end: range[1] })]));
		} else if (end > start) unknown();
		return element('p:tgtEl', {}, [element('p:spTgt', { spid: this.#targets.shape(shapeId) }, inner)]);
	}
	#common(node: PptNode): XmlElement {
		const id = ++this.#id;
		const atom = words(childOf(node, TN.nodeAtom), 8);
		const [restart, fill, duration, flags] = [4, 12, 24, 28].map((at) => atom.getInt32(at, true)) as [number, number, number, number];
		const props = childOf(node, TN.props);
		const number = (instance: number): number | undefined => nodeVariant(node, instance);
		const known: readonly number[] = [VAR.effectId, VAR.direction, VAR.effectClass, VAR.group, VAR.nodeType, TIME_FILTER, EVENT_FILTER];
		if (props?.children!.some((item) => item.type !== TN.variant || !known.includes(item.instance))) unknown();
		const modifiers: Attributes = {};
		for (const item of childrenOf(node, TN.modifier)) {
			const view = words(item, 2);
			const value = view.getFloat32(4, true);
			const scaled = value < 0 || !Number.isFinite(value) || value > 1e9 ? 'indefinite' : Math.round(value * 1000);
			const name = pick(['repeatCount', 'repeatDur', 'spd', 'accel', 'decel', 'autoRev'], view.getUint32(0, true));
			modifiers[name] = name === 'autoRev' ? (value ? 1 : undefined) : name === 'spd' || name === 'accel' || name === 'decel' ? Math.round(value * 100000) : name === 'repeatDur' && scaled !== 'indefinite' ? Math.round(value) : scaled;
		}
		const start = childrenOf(node, TN.condition).filter((item) => item.instance === 1);
		const end = childrenOf(node, TN.condition).filter((item) => item.instance === 2);
		const sync = childrenOf(node, TN.condition).filter((item) => item.instance === 5);
		const effectClass = number(VAR.effectClass);
		const nodeType = number(VAR.nodeType);
		const conditions = [
			...(start.length ? [element('p:stCondLst', {}, start.map((item) => this.#condition(item)))] : []),
			...(end.length ? [element('p:endCondLst', {}, end.map((item) => this.#condition(item)))] : []),
			...sync.map((item) => this.#condition(item, 'p:endSync')),
		];
		const children = childrenOf(node, TN.node).map((item) => this.node(item));
		const { repeatCount, repeatDur, spd, accel, decel, autoRev } = modifiers;
		return element(
			'p:cTn',
			{
				id,
				presetID: number(VAR.effectId),
				presetClass: effectClass === undefined ? undefined : pick(CLASS, effectClass),
				presetSubtype: effectClass === undefined ? undefined : (number(VAR.direction) ?? 0),
				dur: flags & 0x10 ? delayText(duration) : undefined,
				repeatCount,
				repeatDur,
				spd,
				accel,
				decel,
				autoRev,
				restart: flags & 2 && restart ? pick(RESTART, restart) : undefined,
				fill: flags & 1 && fill ? pick(FILL, fill) : undefined,
				tmFilter: props && textAt(props, TIME_FILTER),
				evtFilter: props && textAt(props, EVENT_FILTER),
				grpId: number(VAR.group),
				nodeType: nodeType === undefined ? undefined : pick(NODE, nodeType),
			},
			[...conditions, ...(children.length ? [element('p:childTnLst', {}, children)] : [])],
		);
	}
	#behavior(node: PptNode, own: PptNode): XmlElement {
		const base = childOf(own, TN.behavior) ?? unknown();
		const props = childOf(base, TN.props);
		const [flags, additive] = [0, 4].map((at) => words(childOf(base, TN.behaviorAtom), 4).getInt32(at, true)) as [number, number];
		const names = childrenOf(childOf(base, TN.names) ?? unknown(), TN.variant).map((item) => {
			const name = String(valueOf(item) ?? '');
			return element('p:attrName', {}, name ? [name.replace(/[&<>]/g, (c) => `&#${c.charCodeAt(0)};`)] : []);
		});
		const common = element(
			'p:cBhvr',
			{
				...(flags & 1 ? { additive: pick(['base', 'sum', 'repl', 'mult', 'none'], additive) } : {}),
				...(props && textAt(props, 2) ? { rctx: textAt(props, 2) } : {}),
				...(props && variantOf(props, 6) === 1 ? { override: 'childStyle' } : {}),
			},
			[this.#common(node), this.#target(childOf(base, TN.target) ?? unknown()), ...(names.length ? [element('p:attrNameLst', {}, names)] : [])],
		);
		const fraction = (view: DataView, at: number): number => Math.round(view.getFloat32(at, true) * 1000);
		switch (own.type) {
			case TN.set:
				return element('p:set', {}, [common, element('p:to', {}, [this.#value(childOf(own, TN.variant, 1))])]);
			case TN.effect: {
				const view = words(childOf(own, TN.effectAtom), 2);
				return element('p:animEffect', { transition: view.getUint32(0, true) & 1 ? (view.getUint32(4, true) ? 'out' : 'in') : undefined, filter: textAt(own, 1), prLst: props && textAt(props, 1) }, [common]);
			}
			case TN.animate: {
				const view = words(childOf(own, TN.animateAtom), 3);
				const list = childOf(own, TN.values)?.children ?? [];
				const steps = list.flatMap((item, i) => {
					if (item.type !== TN.time) return [];
					const formula = list[i + 2]?.type === TN.variant && list[i + 2]!.instance === 1 ? valueOf(list[i + 2]) : undefined;
					return [element('p:tav', { tm: words(item, 1).getInt32(0, true) * 100, fmla: typeof formula === 'string' && formula ? formula : undefined }, [element('p:val', {}, [this.#value(list[i + 1])])])];
				});
				return element(
					'p:anim',
					{ by: textAt(own, 1), from: textAt(own, 2), to: textAt(own, 3), calcmode: pick(CALC, view.getUint32(0, true)), valueType: pick(VALUE_TYPE, view.getUint32(8, true)) },
					[common, ...(steps.length ? [element('p:tavLst', {}, steps)] : [])],
				);
			}
			case TN.color: {
				const view = words(childOf(own, TN.colorAtom), 13);
				const color = (at: number): XmlElement => {
					const [type, a, b, c] = [0, 4, 8, 12].map((offset) => view.getInt32(at + offset, true)) as [number, number, number, number];
					if (type === 1) return element('p:hsl', { h: Math.round((a * 21600000) / 255), s: Math.round((b * 100000) / 255), l: Math.round((c * 100000) / 255) });
					return type === 0 ? element('a:srgbClr', { val: [a, b, c].map((part) => (part & 255).toString(16).padStart(2, '0')).join('').toUpperCase() }) : unknown();
				};
				const parts = view.getUint32(0, true);
				return element('p:animClr', { clrSpc: props && variantOf(props, 4) === 1 ? 'hsl' : 'rgb', dir: props && variantOf(props, 5) === 1 ? 'ccw' : 'cw' }, [
					common,
					...(parts & 1 ? [element('p:by', {}, [color(4)])] : []),
					...(parts & 2 ? [element('p:from', {}, [color(20)])] : []),
					...(parts & 4 ? [element('p:to', {}, [color(36)])] : []),
				]);
			}
			case TN.motion:
				return element('p:animMotion', { origin: 'layout', path: textAt(own, 1), pathEditMode: 'relative', ptsTypes: (props && textAt(props, POINT_TYPES)) ?? '' }, [common]);
			case TN.rotate:
				return element('p:animRot', { by: Math.round(words(childOf(own, TN.rotateAtom), 5).getFloat32(4, true) * 60000) }, [common]);
			case TN.scale: {
				const view = words(childOf(own, TN.scaleAtom), 8);
				const parts = view.getUint32(0, true);
				const pair = (name: string, at: number): XmlElement => element(name, { x: fraction(view, at), y: fraction(view, at + 4) });
				return element('p:animScale', {}, [common, ...(parts & 1 ? [pair('p:by', 4)] : []), ...(parts & 2 ? [pair('p:from', 12)] : []), ...(parts & 4 ? [pair('p:to', 20)] : [])]);
			}
			default:
				return unknown();
		}
	}
	#value(node: PptNode | undefined): XmlElement {
		const value = valueOf(node);
		if (typeof value === 'string' && /^#[\da-f]{6}$/i.test(value)) return element('p:clrVal', {}, [element('a:srgbClr', { val: value.slice(1).toUpperCase() })]);
		if (typeof value === 'string') return element('p:strVal', { val: value });
		return typeof value === 'number' ? element(node!.data![0] === 1 ? 'p:intVal' : 'p:fltVal', { val: node!.data![0] === 1 ? value : short(value) }) : unknown();
	}
}

/**
 * Give the steps of every sequence the kind that PowerPoint adds when it loads
 * them. It compares its checksum with the tree in this form.
 */
export function loadedForm(root: PptNode, set: (node: PptNode, kind: number) => void): void {
	for (const sequence of childrenOf(root, TN.node)) {
		if (!childOf(sequence, TN.sequence)) continue;
		for (const step of childrenOf(sequence, TN.node)) {
			if (nodeVariant(step, VAR.nodeType) === undefined) set(step, 6);
			for (const group of childrenOf(step, TN.node)) {
				const [first] = childrenOf(group, TN.node);
				if (nodeVariant(group, VAR.nodeType) === undefined) set(group, first && nodeVariant(first, VAR.nodeType) === NODE_TYPE.after ? 8 : 7);
			}
		}
	}
}
