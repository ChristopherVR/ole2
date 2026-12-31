/**
 * Own short descriptions of a few layouts, the first quick style and the colours
 * of one accent. New SmartArt only names these, because PowerPoint brings its own
 * definitions, so that the picture for other programs needs a stand-in.
 *
 * They are written from measured places and colours. PowerPoint never sees them.
 *
 * @module ppt/diagram/stock
 */

import { element, type XmlElement } from '../ooxml/xml.js';
import type { AxisStep, Condition, Constraint, Item, LayoutDefinition, Loop, NodeSpec, Rule, Selector } from './definition.js';

const STEP: AxisStep = { axis: 'ch', type: 'node', start: 1, count: 0, step: 1, hideLast: true };
const steps = (...list: readonly (readonly [axis: string, type?: string, count?: number, more?: Partial<AxisStep>])[]): AxisStep[] => list.map(([axis, type = 'all', count = 0, more]) => ({ ...STEP, axis, type, count, ...more }));

const selector = (relation: string | undefined, name = '', points = 'all'): Selector => ({ relation: relation === 'ch' || relation === 'des' ? relation : 'self', name, points });
/** Constraints such as `h@ch:node = w@ch:node * 0.6`; `==` keeps values equal and `<=` limits them. */
function constraints(text: string): Item {
	const list = text.split(';').map((line): Constraint => {
		const [, type = '', to, name, points, sign, value, , of, source, sourcePoints, factor] = /^\s*(\w+)(?:@(\w+)(?::(\w+))?(?:\/(\w+))?)?\s*(==|<=|=)\s*(-?[\d.]+$|([a-zA-Z]+))?(?:@(\w+)(?::(\w+))?(?:\/(\w+))?)?(?:\s*\*\s*(-?[\d.]+))?\s*$/.exec(line)!;
		const fixed = value !== undefined && /^-?[\d.]/.test(value);
		return {
			type, target: selector(to, name, points), refType: fixed ? undefined : value, source: selector(of, source, sourcePoints),
			factor: Number(factor ?? 1), value: fixed ? Number(value) : 0, operator: sign === '==' ? 'equ' : sign === '<=' ? 'lte' : 'none',
		};
	});
	return { kind: 'constraints', list };
}
const rules = (...list: readonly (readonly [type: string, value: number, factor?: number, target?: string])[]): Item =>
	({ kind: 'rules', list: list.map(([type, value, factor = NaN, target]): Rule => ({ type, target: target?.startsWith('des:') ? selector('des', target.slice(4)) : selector(target && 'ch', target), value, factor, max: NaN })) });
const algorithm = (type: string, params: Readonly<Record<string, string>> = {}): Item => ({ kind: 'algorithm', algorithm: { type, params: new Map(Object.entries(params)) } });
const shape = (type: string, more: { hidden?: boolean; zOrder?: number; adjust?: number } = {}): Item =>
	({ kind: 'shape', shape: { type, rotation: 0, zOrder: more.zOrder ?? 0, hidden: more.hidden ?? false, picture: false, adjustments: new Map(more.adjust === undefined ? [] : [[1, more.adjust]]), format: [] } });
const content = (axis: string, type = 'all'): Item => ({ kind: 'content', steps: steps([axis, type]) });
const node = (name: string, label: string, ...body: readonly Item[]): NodeSpec => ({ kind: 'node', name, label, topFirst: false, moveWith: '', body });
const each = (list: readonly AxisStep[], ...body: readonly Item[]): Loop => ({ kind: 'forEach', ref: '', steps: list, body });
const choose = (test: Omit<Condition, 'argument'>, yes: readonly Item[], no: readonly Item[]): Item => ({ kind: 'choose', options: [{ test: { ...test, argument: '' }, body: yes }, { test: undefined, body: no }] });
const margins = (share: number): string => ['l', 't', 'r', 'b'].map((side) => `${side}Marg = primFontSz * ${share}`).join(';');
const NODES = steps(['ch', 'node']);
const NEXT = steps(['followSib', 'sibTrans', 1]);
const SMALL = rules(['primFontSz', 5]);
const definition = (root: NodeSpec, loops: readonly (readonly [string, Loop])[] = []): LayoutDefinition => ({ root, loops: new Map(loops), levels: new Map() });

/** Text that an arrow would show. */
const arrowText = (turn: string): NodeSpec => node('connectorText', '', algorithm('tx', { autoTxRot: turn }), shape('conn', { hidden: true }), content('self'), constraints(margins(0)), SMALL);

const blocks = (): LayoutDefinition => definition(node('diagram', '',
	algorithm('snake', { off: 'ctr' }),
	constraints('w@ch:node = w; h@ch:node = w@ch:node * 0.6; w@ch:sibTrans = w@ch:node * 0.1; sp = w@ch:sibTrans; primFontSz@ch:node == 65'),
	each(NODES,
		node('node', 'node1', algorithm('tx'), shape('rect'), content('desOrSelf', 'node'), constraints(margins(0.3)), SMALL),
		each(NEXT, node('sibTrans', '', algorithm('sp')))),
));
const list = (): LayoutDefinition => definition(node('list', '',
	algorithm('lin', { linDir: 'fromT' }),
	constraints('w@ch:item = w; h@ch:item = primFontSz@ch:item * 0.52; w@ch:below = w; h@ch:below = primFontSz@ch:item * 0.46; h@ch:item == 0; primFontSz@ch:item == 65; primFontSz@ch:below == primFontSz@ch:item; h@ch:gap = primFontSz@ch:item * 0.08'),
	rules(['primFontSz', 5, NaN, 'item']),
	each(NODES,
		node('item', 'node1', algorithm('tx', { parTxLTRAlign: 'l' }), shape('roundRect'), content('self'), constraints(margins(0.3)), rules(['h', Infinity])),
		choose({ steps: NODES, func: 'cnt', operator: 'gte', value: '1' },
			[node('below', 'revTx', algorithm('tx', { stBulletLvl: '1', lnSpAfChP: '20' }), shape('rect'), content('des', 'node'), constraints('tMarg = primFontSz * 0.1; bMarg = primFontSz * 0.1; lMarg = w * 0.09'), rules(['h', Infinity]))],
			[each(NEXT, node('gap', '', algorithm('sp')))])),
));
const process = (): LayoutDefinition => definition(node('process', '',
	algorithm('lin'),
	constraints('w@ch/node = w; h@ch/node == 0; primFontSz@ch/node == 65; w@ch/sibTrans == w@ch/node * 0.4; h@ch/sibTrans == 0; primFontSz@des:connectorText == 55; primFontSz@des:connectorText <= primFontSz@ch/node * 0.8'),
	each(NODES,
		node('node', '', algorithm('tx'), shape('roundRect', { adjust: 0.1 }), content('desOrSelf', 'node'), constraints(`h = w * 0.6; ${margins(0.3)}`), rules(['primFontSz', 18], ['h', NaN, 1.5], ['primFontSz', 5], ['h', Infinity])),
		each(NEXT, node('sibTrans', '', algorithm('conn', { begPts: 'auto', endPts: 'auto' }), shape('conn'), content('self'), constraints('h = w * 0.62; connDist = 0; begPad = connDist * 0.25; endPad = connDist * 0.22'), arrowText('grav')))),
));
const steep = (): LayoutDefinition => definition(node('process', '',
	algorithm('lin', { linDir: 'fromT' }),
	constraints('h@ch/node = h; h@ch/sibTrans = h@ch/node * 0.5; w@ch/node == 0; primFontSz@ch/node == 65; primFontSz@des:connectorText == 55; primFontSz@des:connectorText <= primFontSz@ch/node * 0.8'),
	each(NODES,
		node('node', '',
			choose({ steps: steps(['root'], ['des', 'node']), func: 'maxDepth', operator: 'gt', value: '1' }, [algorithm('tx', { parTxLTRAlign: 'l', txAnchorVertCh: 'mid' })], [algorithm('tx')]),
			shape('roundRect', { adjust: 0.1 }), content('desOrSelf', 'node'), constraints(`w = h * 1.8; ${margins(0.3)}`), rules(['primFontSz', 18], ['w', NaN, 4], ['primFontSz', 5])),
		each(NEXT, node('sibTrans', '', algorithm('conn', { begPts: 'auto', endPts: 'auto' }), shape('conn'), content('self'), constraints('w = h * 0.9; connDist = 0; wArH = w * 0.5; hArH = w; stemThick = w * 0.6; begPad = connDist * 0.125; endPad = connDist * 0.125'), arrowText('upr')))),
));
const ring = (): LayoutDefinition => definition(node('cycle', '',
	choose({ steps: NODES, func: 'cnt', operator: 'gt', value: '2' }, [algorithm('cycle', { stAng: '0', spanAng: '360' })], [algorithm('cycle', { stAng: '-90', spanAng: '360' })]),
	constraints('w@ch/node = w; w@ch/sibTrans == w@ch/node * 0.25; sibSp = w@ch/node * 0.5; primFontSz@ch/node == 65; primFontSz@des:connectorText == 55; primFontSz@des:connectorText <= primFontSz@ch/node * 0.8'),
	each(NODES,
		node('node', '', algorithm('tx', { txAnchorVertCh: 'mid' }), shape('ellipse'), content('desOrSelf', 'node'), constraints(`h = w; ${margins(0.1)}`), SMALL),
		choose({ steps: steps(['par', 'doc'], ['ch', 'node']), func: 'cnt', operator: 'gt', value: '1' }, [each(steps(['followSib', 'sibTrans', 1, { hideLast: false }]),
			node('sibTrans', '',
				choose({ steps: steps(['par', 'doc'], ['ch', 'node']), func: 'cnt', operator: 'lt', value: '3' }, [algorithm('conn', { begPts: 'radial', endPts: 'radial' })], [algorithm('conn', { begPts: 'auto', endPts: 'auto' })]),
				shape('conn'), content('self'), constraints('h = w * 1.35; connDist = 0; w@ch = connDist * 0.45; h@ch = h'), arrowText('grav')))], [])),
));
/** A row of arrows that lie in each other; the first one has a straight back. */
const arrows = (): LayoutDefinition => definition(node('row', '',
	algorithm('lin'),
	constraints('w@ch:node = w; h@ch:node == 0; w@ch:gap = w@ch:node * -0.2; primFontSz@ch:node == 65'),
	each(NODES,
		node('node', 'node1', algorithm('tx'), content('self'),
			choose({ steps: steps(['self', 'node']), func: 'pos', operator: 'equ', value: '1' },
				[shape('homePlate'), constraints('lMarg = primFontSz * 0.42')], [shape('chevron'), constraints('lMarg = primFontSz * 0.315')]),
			constraints('h = w * 0.4; rMarg = primFontSz * 0.105; tMarg = primFontSz * 0.21; bMarg = primFontSz * 0.21'), SMALL),
		each(NEXT, node('gap', '', algorithm('sp')))),
));
const sum = (): LayoutDefinition => {
	const sign = (type: string): Loop => each(NEXT,
		node('before', '', algorithm('sp')),
		node('sign', 'sibTrans2D1', algorithm('tx'), shape(type), content('self'), constraints(`h = w; ${margins(0)}`), SMALL),
		node('after', '', algorithm('sp')));
	return definition(node('sum', '',
		algorithm('lin', { fallback: '2D' }),
		constraints('w@ch:node = w; w@ch:sign = w@ch:node * 0.58; w@ch:before = w@ch:node * 0.0812; w@ch:after = w@ch:node * 0.0812; primFontSz@ch:node == 65; primFontSz@ch:sign = 55'),
		each(NODES,
			node('node', 'node1', algorithm('tx', { txAnchorVertCh: 'mid' }), shape('ellipse'), content('desOrSelf', 'node'),
				constraints(`h = w; ${margins(0.1)}`), SMALL),
			choose({ steps: steps(['followSib', 'node']), func: 'cnt', operator: 'equ', value: '1' }, [sign('mathEqual')], [sign('mathPlus')]))));
};
/** A tree that grows to the right. */
function sideways(): LayoutDefinition {
	const box = (label: string): NodeSpec => node('box', label, algorithm('tx'), shape('roundRect', { adjust: 0.1 }), content('self'), constraints(margins(0.05)), SMALL);
	const row = (): NodeSpec => node('row', '', algorithm('hierChild', { linDir: 'fromT', chAlign: 'l' }), { kind: 'forEach', ref: 'branch', steps: [], body: [] });
	const branch: Loop = each(NODES,
		each(steps(['precedSib', 'parTrans', 1, { start: -1 }]), node('line', '',
			algorithm('conn', { dim: '1D', begPts: 'midR', endPts: 'midL', endSty: 'noArr' }), shape('conn'), content('self'), constraints('begPad = 0; endPad = 0'),
			node('lineText', '', algorithm('tx', { autoTxRot: 'grav' }), shape('conn', { hidden: true }), content('self'), constraints('lMarg = primFontSz * 0.2; rMarg = primFontSz * 0.2; tMarg = 0; bMarg = 0'), SMALL))),
		node('branch', '', algorithm('hierRoot', { hierAlign: 'lCtrCh' }), box(''), row()));
	return definition(node('tree', '',
		algorithm('hierChild', { linDir: 'fromT', chAlign: 'l' }),
		constraints('w@des:box = w; h@des:box = w@des:box * 0.5; h@des:line = w@des:box * 0.017; w@des:line = w@des:box * 0.4; primFontSz@des:box == 65; primFontSz@des:lineText == 55; primFontSz@des:lineText <= primFontSz@des:box * 0.8; sp@des:top = w@des:box * 0.4; sp@des:branch = w@des:box * 0.4; sibSp = w@des:box * 0.075; sibSp@des:row = w@des:box * 0.075'),
		each(NODES, node('top', '', algorithm('hierRoot', { hierAlign: 'lCtrCh' }), box('node0'), node('row', '', algorithm('hierChild', { linDir: 'fromT', chAlign: 'l' }), branch))),
	), [['branch', branch]]);
}
const pyramid = (isUp: boolean): LayoutDefinition => definition(node('pyramid', '',
	algorithm('pyra', { pyraLvlNode: 'level', ...(isUp ? {} : { linDir: 'fromT' }) }),
	constraints('primFontSz@des:words == 65'),
	each(NODES, node('step', '',
		algorithm('composite'),
		// The text of all steps but the smallest one keeps clear of the slopes.
		choose({ steps: steps([isUp ? 'precedSib' : 'followSib', 'node']), func: 'cnt', operator: 'equ', value: '0' }, [constraints('w@ch:words = w@ch:level')], [constraints('w@ch:words = w@ch:level * 0.65')]),
		constraints('h@ch:words = h@ch:level; ctrX@ch:words = ctrX@ch:level; ctrY@ch:words = ctrY@ch:level'),
		node('level', 'node1', algorithm('sp'), shape('trapezoid'), content('self')),
		{ ...node('words', 'node1', algorithm('tx'), shape('rect', { hidden: true }), content('self'), constraints(margins(0.1)), SMALL), moveWith: 'level' })),
));
function chart(): LayoutDefinition {
	const leaves: Omit<Condition, 'argument'> = { steps: steps(['des']), func: 'maxDepth', operator: 'lte', value: '1' };
	const box = (label: string): NodeSpec => node('box', '', algorithm('composite'),
		constraints('l@ch:text = 0; t@ch:text = 0; w@ch:text = w; h@ch:text = h; l@ch:stem = 0; t@ch:stem = 0; w@ch:stem = w@ch:text * 0.2; h@ch:stem = h@ch:text'),
		node('text', label, algorithm('tx'), shape('rect'), content('self', 'node'), constraints(`primFontSz = 65; ${margins(0.05)}`), SMALL),
		node('stem', '', algorithm('sp'), shape('rect', { hidden: true })));
	const line = (params: Readonly<Record<string, string>>): Item => algorithm('conn', { connRout: 'bend', dim: '1D', endSty: 'noArr', begPts: 'bCtr', ...params });
	const straight = line({ endPts: 'tCtr', bendPt: 'end' });
	const aside = line({ endPts: 'midL midR' });
	const connector = node('line', '',
		choose({ steps: steps(['self']), func: 'depth', operator: 'lte', value: '2' }, [straight],
			[choose({ ...leaves, steps: steps(['par'], ['des']) }, [choose({ steps: steps(['par'], ['ch', 'asst']), func: 'cnt', operator: 'equ', value: '0' }, [choose({ steps: steps(['par', 'asst']), func: 'cnt', operator: 'equ', value: '0' }, [line({ endPts: 'midL midR', srcNode: 'stem' })], [aside])], [aside])], [straight])]),
		shape('conn', { zOrder: -99999 }), content('self'), constraints('begPad = 0; endPad = 0'));
	const level = constraints('alignOff = 0; bendDist@des/parTrans = sp * 0.5');
	const goOn = (ref: string): Loop => ({ kind: 'forEach', ref, steps: [], body: [] });
	/** A node, those below it and its assistants. Nodes without others below them hang under a share of it, a larger one where there are assistants. */
	const hang = (share: number): Item => constraints(`alignOff = ${share}`);
	const part = (isAide: boolean): NodeSpec => node('branch', '',
		choose(leaves, [
			algorithm('hierRoot', { hierAlign: 'tL' }),
			choose({ steps: steps(['ch', 'asst']), func: 'cnt', operator: 'equ', value: '0' }, [hang(isAide ? 0.65 : 0.25)], [hang(0.65)]),
		], [algorithm('hierRoot'), level]),
		box(''),
		node('row', '', choose(leaves, [algorithm('hierChild', { chAlign: 'l', linDir: 'fromT' })], [algorithm('hierChild')]), goOn('branch')),
		aides(goOn('aide')));
	const aides = (loop: Loop): NodeSpec => node('aides', '', algorithm('hierChild', { chAlign: 'l', linDir: 'fromL', secChAlign: 't', secLinDir: 'fromT' }), loop);
	const before = steps(['precedSib', 'parTrans', 1, { start: -1 }]);
	const branch: Loop = each(steps(['ch', 'nonAsst']), each(before, connector), part(false));
	const aide: Loop = each(steps(['ch', 'asst']),
		each(before, node('aideLine', '', aside, shape('conn', { zOrder: -99999 }), content('self'), constraints('begPad = 0; endPad = 0'))),
		part(true));
	return definition(node('chart', '',
		algorithm('hierChild', { linDir: 'fromL' }),
		constraints('w@des:box = w * 10; h@des:box = w@des:box * 0.5; primFontSz@des/node == 0; sp@des == 0; sp@des:top = w@des:box * 0.21; sp@des:branch = w@des:box * 0.21; sibSp = w@des:box * 0.21; sibSp@des:row = w@des:box * 0.21; sibSp@des:aides = w@des:box * 0.21; secSibSp@des:aides = w@des:box * 0.21'),
		each(NODES, node('top', '', algorithm('hierRoot'), level, box('node0'), node('row', '', algorithm('hierChild'), branch), aides(aide))),
	), [['branch', branch], ['aide', aide]]);
}
/** Blocks side by side in front of a wide arrow. They are as wide as their texts need. */
const onArrow = (): LayoutDefinition => definition(node('all', '',
	algorithm('composite'),
	constraints('w@ch:back = w * 0.85; h@ch:back = h; ctrX@ch:back = w * 0.5; ctrY@ch:back = h * 0.5; w@ch:row = w; h@ch:row = h * 0.4; ctrX@ch:row = w * 0.5; ctrY@ch:row = h * 0.5'),
	node('back', 'bgShp', algorithm('sp'), shape('rightArrow')),
	node('row', '', algorithm('lin'),
		constraints('userA@ch:node = w; w@ch:node == 0; h@ch:node = h; w@ch:gap = w * 0.05; primFontSz@ch:node == 65'),
		each(NODES,
			node('node', 'node1', algorithm('tx'), shape('roundRect'), content('desOrSelf', 'node'), constraints(`userA = 0; w = userA * 0.3; ${margins(0.3)}`), rules(['w', NaN, 1], ['primFontSz', 5])),
			each(NEXT, node('gap', '', algorithm('sp'))))),
));
/** Four blocks on the sides of a square that stands on a corner. */
const quarters = (): LayoutDefinition => {
	const places = [[0.29, 0.29], [0.71, 0.29], [0.29, 0.71], [0.71, 0.71]] as const;
	return definition(node('all', '',
		algorithm('composite', { ar: '1' }),
		constraints(['w@ch:back = w; h@ch:back = h; primFontSz@des/node == 65', ...places.map(([x, y], i) => `w@ch:part${i} = w * 0.39; h@ch:part${i} = h * 0.39; ctrX@ch:part${i} = w * ${x}; ctrY@ch:part${i} = h * ${y}`)].join(';')),
		choose({ steps: NODES, func: 'cnt', operator: 'gte', value: '1' }, [
			node('back', 'bgShp', algorithm('sp'), shape('diamond')),
			...places.map((_, i) => node(`part${i}`, 'node1', algorithm('tx'), shape('roundRect'), { kind: 'content', steps: steps(['ch', 'node', 1, { start: i + 1 }], ['desOrSelf', 'node']) } as Item, constraints(margins(0.3)), SMALL)),
		], []),
	));
};
/** Circles around the one of the first node, joined with it by lines. */
const wheel = (): LayoutDefinition => {
	const inside = constraints(`h = w; ${margins(0.05)}`);
	return definition(node('all', '',
		choose({ steps: steps(['ch', 'node', 1], ['ch', 'node']), func: 'cnt', operator: 'lte', value: '1' }, [algorithm('cycle', { stAng: '90', spanAng: '360', ctrShpMap: 'fNode' })], [algorithm('cycle', { stAng: '0', spanAng: '360', ctrShpMap: 'fNode' })]),
		constraints('w@ch:middle = w; w@ch:node == w@ch:middle; sp = w@ch:node * 0.3; sibSp = w@ch:node * 0.3; primFontSz@ch:middle = 65; primFontSz@des:node == 65; primFontSz@des:lineText = 55; primFontSz@des:lineText <= primFontSz@ch:middle * 0.8'),
		each(steps(['ch', 'node', 1]),
			node('middle', 'node0', algorithm('tx'), shape('ellipse'), content('self'), inside, SMALL),
			each(steps(['ch']),
				each(steps(['self', 'parTrans']), node('line', 'parChTrans1D2',
					algorithm('conn', { dim: '1D', begPts: 'auto', endPts: 'auto', begSty: 'noArr', endSty: 'noArr' }), shape('conn'), content('self'),
					constraints('connDist = 0; userA@ch = connDist; w = 1; h = 5; begPad = 0; endPad = 0'),
					node('lineText', '', algorithm('tx', { autoTxRot: 'grav' }), shape('rect', { hidden: true }), content('self'), constraints('userA = 0; w = userA * 0.05; h = userA * 0.05; lMarg = 1; rMarg = 1; tMarg = 0; bMarg = 0'), rules(['w', NaN, 0.8], ['h', NaN, 1], ['primFontSz', 5])))),
				each(steps(['self', 'node']), node('node', 'node1', algorithm('tx', { txAnchorVertCh: 'mid' }), shape('ellipse'), content('desOrSelf', 'node'), inside, SMALL)))),
	));
};
/** Texts around a circle with bent arrows between them. */
const turning = (): LayoutDefinition => {
	const several = { steps: steps(['par', 'doc'], ['ch', 'node']), func: 'cnt', operator: 'gt', value: '1' };
	return definition(node('all', '',
		algorithm('cycle', { stAng: '0', spanAng: '360' }),
		constraints('diam = 1; w@ch:node = w; w@ch/sibTrans = w@ch:node * 0.5; h@ch/sibTrans == 0; diam@ch/sibTrans == diam; sibSp = w@ch:node * 0.15; w@ch:room = sibSp * 2.8; primFontSz@ch:node == 65'),
		rules(['diam', Infinity]),
		each(NODES,
			choose(several, [node('room', '', algorithm('sp'), constraints('h = w'))], []),
			node('node', 'revTx', algorithm('tx', { txAnchorVertCh: 'mid' }), shape('rect'), content('desOrSelf', 'node'), constraints(`h = w; ${margins(0.1)}`), SMALL),
			choose(several, [each(steps(['followSib', 'sibTrans', 1, { hideLast: false }]), node('turn', 'node1', algorithm('conn', { connRout: 'curve', begPts: 'radial', endPts: 'radial' }), shape('conn'), content('self'), constraints('h = w * 0.65; begPad = 0; endPad = 0')))], [])),
	));
};
/** Heads side by side, each with its list right below it: boxes, or arrows that lie in each other. */
const columns = (isArrow: boolean): LayoutDefinition => {
	const [gap, side] = isArrow ? ['h@ch:head * 1.125', 'w@ch:head * 0.8'] : ['h@ch:head', 'w@ch:head'];
	const [headMargins, listMargins] = isArrow
		? ['tMarg = primFontSz * 0.105; bMarg = primFontSz * 0.105; rMarg = primFontSz * 0.105; lMarg = primFontSz * 0.315', margins(0)]
		: ['tMarg = primFontSz * 0.32; bMarg = primFontSz * 0.32', 'tMarg = primFontSz * 0.42; lMarg = primFontSz * 0.42; bMarg = primFontSz * 0.63'];
	const row = (full: boolean): readonly Item[] => (full ? [
		constraints(`h@ch:column = h; w@ch:column = w; w@des:head = 0; h@des:head == 0; w@des:list = 0; h@des:list == 0; primFontSz@des:head = 65; secFontSz@des:list == primFontSz@des:head; h@des:head = primFontSz@des:head * ${isArrow ? 1.5 : 0.8}; h@des:list = primFontSz@des:head * ${isArrow ? 0.5 : 1.22}; ${isArrow ? 'w@ch:gap == -6' : 'w@ch:gap == w@ch:column * 0.14'}`),
		rules(['w', 0, NaN, 'column'], ['primFontSz', 5, NaN, 'des:head']),
		each(NODES,
			node('column', '', algorithm('composite'),
				constraints(`l@ch:head = 0; w@ch:head = w; t@ch:head = 0; l@ch:list = 0; w@ch:list = ${side}; t@ch:list = ${gap}`),
				rules(['h', Infinity]),
				node('head', isArrow ? 'node1' : 'alignNode1', algorithm('tx'), shape(isArrow ? 'chevron' : 'rect'), content('self'), constraints(`h <= w * 0.4; h = 0; ${headMargins}`), rules(['h', Infinity])),
				node('list', isArrow ? 'revTx' : 'alignAccFollowNode1', algorithm('tx', { stBulletLvl: '1' }),
					...(isArrow ? [choose({ steps: NODES, func: 'cnt', operator: 'gte', value: '1' }, [shape('rect')], [shape('rect', { hidden: true })])] : [shape('rect')]),
					content('des', 'node'), constraints(`secFontSz = 65; primFontSz = secFontSz; h = 0; ${listMargins}`), rules(['h', Infinity]))),
			each(NEXT, node('gap', '', algorithm('sp')))),
	] : [
		constraints('w@ch:head = w; h@des:head == 0; primFontSz@des:head == 65; w@ch:gap = w@ch:head * -0.1'),
		each(NODES,
			node('head', 'node1', algorithm('tx'), shape('chevron'), content('self'), constraints(`h == w * 0.4; ${headMargins}`), SMALL),
			each(NEXT, node('gap', '', algorithm('sp')))),
	]);
	return definition(node('all', '', algorithm('lin'),
		...(isArrow ? [choose({ steps: steps(['des', 'node']), func: 'maxDepth', operator: 'gte', value: '2' }, row(true), row(false))] : row(true))));
};
/** Rows of arrows that lie in each other: a node and those of the second level. */
const trains = (): LayoutDefinition => {
	const inside = constraints('primFontSz = 65; lMarg = primFontSz * 0.1; rMarg = 0; tMarg = primFontSz * 0.05; bMarg = primFontSz * 0.05');
	return definition(node('all', '',
		algorithm('lin', { linDir: 'fromT', vertAlign: 'mid', nodeHorzAlign: 'l', nodeVertAlign: 't', fallback: '2D' }),
		constraints('w@des:first = w; h@des:first == w@des:first * 0.4; w@des:next = w@des:first * 0.83; h@des:next == w@des:next * 0.4; w@des:firstGap == w@des:first * -0.13; w@des:nextGap == w@des:next * -0.14; h@ch:gap == h@des:first * 0.14; primFontSz@des:next == 0; primFontSz@des:first == 0'),
		each(NODES,
			node('row', '', algorithm('lin', { nodeHorzAlign: 'l', nodeVertAlign: 'mid', fallback: '2D' }),
				node('first', 'node1', algorithm('tx'), shape('chevron'), content('self'), inside, SMALL),
				each(steps(['ch', 'parTrans', 1]), node('firstGap', '', algorithm('sp'))),
				each(NODES,
					node('next', 'alignAccFollowNode1', algorithm('tx'), shape('chevron'), content('desOrSelf', 'node'), inside, SMALL),
					each(NEXT, node('nextGap', '', algorithm('sp'))))),
			choose({ steps: steps(['self', 'node']), func: 'revPos', operator: 'gte', value: '2' }, [node('gap', '', algorithm('sp'))], [])),
	));
};
/** A tree that grows down. Each node is a card in front of a coloured one. */
function cards(): LayoutDefinition {
	const level = constraints('bendDist@des/parTrans = sp * 0.5');
	const card = (back: string, front: string): NodeSpec => node('card', '', algorithm('composite'),
		constraints('w@ch:back = w * 0.9; h@ch:back = w@ch:back * 0.635; t@ch:back = 0; l@ch:back = 0; w@ch:front = w * 0.9; h@ch:front = w@ch:front * 0.635; t@ch:front = w * 0.095; l@ch:front = w * 0.1'),
		{ ...node('back', back, algorithm('sp'), shape('roundRect', { adjust: 0.1 })), moveWith: 'front' },
		node('front', front, algorithm('tx'), shape('roundRect', { adjust: 0.1 }), content('self'), constraints(margins(0.3)), SMALL));
	const part = (depth: number, rest: Loop): Loop => each(steps(['ch']),
		each(steps(['self', 'parTrans', 1]), node('line', '',
			algorithm('conn', { dim: '1D', endSty: 'noArr', connRout: 'bend', bendPt: 'end', begPts: 'bCtr', endPts: 'tCtr', srcNode: 'back', dstNode: 'back' }), shape('conn', { zOrder: -99999 }), content('self'), constraints('begPad = 0; endPad = 0'))),
		each(steps(['self', 'node']), node('branch', '', algorithm('hierRoot'), level, card(`node${depth}`, `fgAcc${depth}`), node('row', '', algorithm('hierChild', { linDir: 'fromL' }), rest))));
	const last = part(4, { kind: 'forEach', ref: 'branch', steps: [], body: [] });
	return definition(node('tree', '',
		algorithm('hierChild', { linDir: 'fromL' }),
		constraints('primFontSz@des/node == 65; w@des:card = w; h@des:card = w@des:card * 0.667; sibSp = w@des:card * 0.1; sibSp@des:row = w@des:card * 0.1; sp@des:top = h@des:card * 0.25; sp@des:branch = h@des:card * 0.25'),
		each(NODES, node('top', '', algorithm('hierRoot'), level, card('node0', 'fgAcc0'), node('row', '', algorithm('hierChild', { linDir: 'fromL' }), part(2, part(3, last))))),
	), [['branch', last]]);
}
const BASE = 'urn:microsoft.com/office/officeart/2005/8/';
const LAYOUTS: Readonly<Record<string, () => LayoutDefinition>> = { default: blocks, vList2: list, process1: process, process2: steep, cycle2: ring, orgChart1: chart, hChevron3: arrows, equation1: sum, hierarchy2: sideways, pyramid1: () => pyramid(true), pyramid3: () => pyramid(false), hProcess9: onArrow, matrix3: quarters, radial1: wheel, cycle1: turning, hList1: () => columns(false), chevron1: () => columns(true), lProcess3: trains, hierarchy1: cards };
/** Those that show the nodes of the first level only. */
const FLAT: ReadonlySet<string> = new Set(['hChevron3', 'pyramid1', 'pyramid3']);
export const isFlat = (id: string): boolean => id.startsWith(`${BASE}layout/`) && FLAT.has(id.slice(BASE.length + 7));
/** Own description of a built-in layout; undefined for one that has none. */
export const stockLayout = (id: string): LayoutDefinition | undefined => (id.startsWith(`${BASE}layout/`) && Object.hasOwn(LAYOUTS, id.slice(BASE.length + 7)) ? LAYOUTS[id.slice(BASE.length + 7)]!() : undefined);

const MAIN = ['node0', 'node1', 'node2', 'node3', 'node4'];
const AIDES = ['asst1', 'asst2', 'asst3'];
/** Cards in front of the nodes. */
const FRONTS = ['fgAcc0', 'fgAcc2', 'fgAcc3', 'fgAcc4'];
const LINES = ['parChTrans1D1', 'parChTrans1D2', 'parChTrans1D3', 'parChTrans1D4'];
/** Numbers of the line, fill and effect of the theme for shapes, for arrows and for plain lines, and the colour of the text. */
const STYLES: Readonly<Record<string, readonly [shape: string, arrow: string, line: number, text: string]>> = {
	simple1: ['210', '010', 2, 'lt1'], simple2: ['311', '011', 2, 'lt1'], simple3: ['021', '021', 2, 'dk1'], simple4: ['032', '032', 1, 'lt1'], simple5: ['033', '033', 2, 'lt1'],
};
/** The same numbers for shapes in columns, by the number of the style. */
const ALIGNED: Readonly<Record<string, readonly string[]>> = { 1: ['2', '1', '0'], 2: ['2', '1', '1'], 3: ['1', '2', '1'], 4: ['1', '3', '2'], 5: ['1', '3', '3'] };
/** The plain quick styles, for the labels that the layouts here use. */
export function stockStyle(id: string): XmlElement | undefined {
	const known = id.startsWith(`${BASE}quickstyle/`) && Object.hasOwn(STYLES, id.slice(BASE.length + 11)) ? STYLES[id.slice(BASE.length + 11)] : undefined;
	if (!known) return undefined;
	const [shapes, arrows, lines, text] = known;
	// The third style has an edge that catches the light.
	const depth = id.endsWith('simple3') ? [element('dgm:scene3d', {}, [element('a:camera', { prst: 'orthographicFront' }), element('a:lightRig', { rig: 'flat', dir: 't' })]), element('dgm:sp3d', { prstMaterial: 'dkEdge' }, [element('a:bevelT', { w: 8200, h: 38100 })])] : [];
	const label = (name: string, [line, fill, effect]: readonly string[], color?: string): XmlElement => {
		const reference = (kind: string, idx: string | undefined): XmlElement => element(kind, { idx });
		return element('dgm:styleLbl', { name }, [...(MAIN.includes(name) || AIDES.includes(name) ? depth : []), element('dgm:style', {}, [reference('a:lnRef', line), reference('a:fillRef', fill), reference('a:effectRef', effect), element('a:fontRef', { idx: 'minor' }, color ? [element('a:schemeClr', { val: color })] : [])])]);
	};
	return element('dgm:styleDef', {}, [...[...MAIN, ...AIDES].map((name) => label(name, [...shapes], text)), label('sibTrans2D1', [...arrows], text), ...LINES.map((name) => label(name, [`${lines}`, '0', '0'])), label('revTx', ['0', '0', '0']), label('bgShp', ['0', '1', ['4', '5'].includes(id.slice(-1)) ? '2' : id.endsWith('3') ? '1' : '0']), label('alignNode1', ALIGNED[id.slice(-1)]!, text), ...['alignAccFollowNode1', ...FRONTS].map((name) => label(name, [Number(id.slice(-1)) < 3 ? '2' : '1', '1', id.endsWith('5') ? '2' : '0']))]);
}

/** Colours of node0 to node4, of the arrows, and of the lines of a tree; `x` is the colour of the set. A leading `cycle` or `span` says how a list goes on. */
interface Palette {
	readonly nodes: readonly string[];
	/** Assistants of the first three levels, when they are not as the nodes from the third on. */
	readonly aides?: readonly string[];
	/** Outline of the first of them. */
	readonly aideLine?: string;
	/** Outline of the nodes. */
	readonly outline?: string;
	readonly text?: string;
	readonly arrows: string;
	/** Outline of the arrows, when it is another. */
	readonly arrowLine?: string;
	readonly lines: readonly string[];
}
const PALETTES: Readonly<Record<number, Palette>> = {
	1: { nodes: ['lt1'], outline: 'x/shade80', text: 'dk1', arrows: 'x/tint60', lines: ['x/shade60', 'x/shade60', 'x/shade80', 'x/shade80'] },
	2: { nodes: ['x'], arrows: 'x/tint60', lines: ['x/shade60', 'x/shade60', 'x/shade80', 'x/shade80'] },
	3: { nodes: ['x/shade80', 'span x/shade80 x/tint70', 'x/tint99', 'x/tint80', 'x/tint70'], aides: ['x/shade80', 'x/tint99', 'x/tint80'], arrows: 'span x/shade90 x/tint70', lines: ['x/shade80', 'x/tint99', 'x/tint80', 'x/tint70'] },
	4: { nodes: ['x/shade60', 'cycle x/shade50 x/tint55', 'x/shade80', 'x/tint99', 'x/tint70'], aides: ['x/shade80', 'x/tint90', 'x/tint70'], arrows: 'cycle x/shade90 x/tint50', lines: ['x/shade80', 'x/tint90', 'x/tint70', 'x/tint50'] },
	5: { nodes: ['cycle x/alpha80', 'span x/alpha90 x/alpha50', 'x/alpha70', 'x/alpha50', 'x/alpha30'], aides: ['x/alpha90', 'x/alpha90', 'x/alpha70'], arrows: 'span x/shade90 x/tint50', lines: ['x/shade80', 'x/tint90', 'x/tint70', 'x/tint50'] },
};
const pair = (n: number): Palette => ({ aideLine: 'lt1/shade80', nodes: [`accent${n - 1}`, `span accent${n} accent${n + 1}`, `accent${n + 1}`, `accent${n + 2}`, `accent${n + 3}`].map((name) => name.replace(/[7-9]$/, (over) => `${Number(over) - 6}`)), arrows: `span accent${n} accent${n + 1}`, arrowLine: 'lt1', lines: [0, 1, 2, 3].map((more) => `accent${((n + more - 1) % 6) + 1}`) });
const MANY = 'accent2 accent3 accent4 accent5 accent6';
function paletteOf(name: string): { palette: Palette; own: string } | undefined {
	const accent = /^accent([0-6])_([1-5])$/.exec(name);
	if (accent?.[1] === '0') {
		if (accent[2] === '3') return { palette: { ...PALETTES[2]!, outline: 'lt2' }, own: 'dk2' };
		const own = accent[2] === '1' ? 'dk1' : 'dk2';
		return Number(accent[2]) < 3 ? { palette: { ...PALETTES[1]!, text: own }, own } : undefined;
	}
	// One set differs from the others in a number.
	if (name === 'accent2_4') return { palette: { ...PALETTES[4]!, nodes: PALETTES[4]!.nodes.map((color) => color.replace('tint55', 'tint45')) }, own: 'accent2' };
	if (accent) return { palette: PALETTES[Number(accent[2])]!, own: `accent${accent[1]}` };
	if (name === 'colorful1') return { palette: { nodes: ['accent1', MANY, 'accent2', 'accent3', 'accent4'], arrows: MANY, arrowLine: 'cycle lt1', lines: ['accent1', 'accent2', 'accent3', 'accent4'] }, own: '' };
	const colorful = /^colorful([2-5])$/.exec(name);
	return colorful ? { palette: pair(Number(colorful[1])), own: '' } : undefined;
}
/** The colours of a built-in set, for the labels that the layouts here use. */
export function stockColors(id: string): XmlElement | undefined {
	const found = id.startsWith(`${BASE}colors/`) ? paletteOf(id.slice(BASE.length + 7)) : undefined;
	if (!found) return undefined;
	const { palette, own } = found;
	const name = id.slice(BASE.length + 7);
	const list = (kind: string, text: string): XmlElement => {
		const [first, ...rest] = text.split(' ');
		const how = first === 'span' || first === 'cycle' ? first : undefined;
		return element(kind, { meth: how ?? 'repeat' }, (how ? rest : [first!, ...rest]).map((color) => {
			const [name, ...changes] = color.split('/');
			return element('a:schemeClr', { val: name === 'x' ? own : name }, changes.map((change) => {
				const [, by, value] = /^([a-z]+)(\d+)$/.exec(change)!;
				return element(`a:${by}`, { val: Number(value) * 1000 });
			}));
		}));
	};
	const label = (name: string, fill: string, line: string, text = 'lt1'): XmlElement => element('dgm:styleLbl', { name }, [list('dgm:fillClrLst', fill), list('dgm:linClrLst', line), text ? list('dgm:txFillClrLst', text) : element('dgm:txFillClrLst')]);
	const text = palette.text ?? '';
	/** Colours behind the nodes and of the lists below them. */
	const [pale, pastel] = [`tint${/^accent[1-6]_4$/.test(name) ? 55 : 40}`, own ? 'x' : palette.nodes[1]!];
	const back = pastel.split(' ').find((color) => color !== 'span')!;
	const isPlain = !!own && palette.nodes[0] === 'lt1';
	const shade = pastel.split(' ').map((color) => (color === 'span' ? color : own ? `${isPlain ? 'lt1' : color}/alpha90/${pale}` : `${color}/${pale}/alpha90`)).join(' ');
	const front = [`${isPlain ? `x/alpha90/${pale}` : `${name === 'accent0_3' ? 'lt2' : 'lt1'}/alpha90`}`, isPlain ? text : 'dk1'] as const;
	const edges = [0, 2, 3, 4].map((i, k) => (!own ? palette.nodes[i]! : palette.nodes.length === 1 ? 'x' : palette.lines[k]!));
	return element('dgm:colorsDef', {}, [
		...MAIN.map((name, i) => label(name, palette.nodes[i] ?? palette.nodes[0]!, palette.outline ?? 'lt1', text)),
		...AIDES.map((name, i) => label(name, palette.aides?.[i] ?? palette.nodes[i + 2] ?? palette.nodes[0]!, (i ? undefined : palette.aideLine) ?? palette.outline ?? 'lt1', text)),
		label('sibTrans2D1', palette.arrows, palette.arrowLine ?? palette.arrows, text),
		...LINES.map((name, i) => label(name, own || 'accent1', palette.lines[i]!, 'tx1')),
		label('bgShp', `${back}/${pale}`, own && (isPlain || palette.nodes.length === 1) ? 'x' : 'dk1', 'dk1'),
		label('alignNode1', palette.nodes[1] ?? palette.nodes[0]!, isPlain ? palette.outline! : palette.nodes[1] ?? palette.nodes[0]!, text),
		label('alignAccFollowNode1', shade, isPlain ? 'x/alpha90' : shade, isPlain ? text : 'dk1'),
		...FRONTS.map((name, i) => label(name, front[0], edges[i]!, front[1])),
		label('revTx', 'lt1/alpha0', 'dk1/alpha0', 'tx1'),
	]);
}
