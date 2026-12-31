/**
 * Carries a layout definition out for the nodes of a graphic: a tree of
 * presentation nodes, each with its algorithm, shape, content and constraints.
 *
 * @module ppt/diagram/expand
 */

import { follow, holds, type Budget, type Point } from './data.js';
import { Unlaid, type Algorithm, type Constraint, type Item, type LayoutDefinition, type NodeSpec, type Rule, type ShapeSpec } from './definition.js';

export interface PresNode {
	readonly name: string;
	readonly point: Point;
	readonly parent: PresNode | undefined;
	readonly children: PresNode[];
	readonly spec: NodeSpec;
	algorithm: Algorithm;
	shape: ShapeSpec;
	/** Points whose texts the shape shows. */
	content: readonly Point[];
	readonly constraints: Constraint[];
	readonly rules: Rule[];
	variables: ReadonlyMap<string, string>;
	/** Label that style and colours go by; empty for a node without a shape. */
	label: string;
	/** Label that the shape would have without one in the layout. */
	standard: string;
	/** Formats of the paragraphs by level that the layout states itself. */
	readonly levels: LayoutDefinition['levels'];
}
const NO_SHAPE: ShapeSpec = { type: 'none', rotation: 0, zOrder: 0, hidden: false, picture: false, adjustments: new Map(), format: [] };
const NO_ALGORITHM: Algorithm = { type: 'composite', params: new Map() };
const MAX_DEPTH = 150;

export function expand({ root, loops, levels }: LayoutDefinition, start: Point, budget: Budget, given: ReadonlyMap<string, ReadonlyMap<string, string>>): PresNode {
	const build = (spec: NodeSpec, point: Point, parent: PresNode | undefined, depth: number): PresNode => {
		budget.spend(20);
		const node: PresNode = { name: spec.name, point, parent, children: [], spec, algorithm: NO_ALGORITHM, shape: NO_SHAPE, content: [], constraints: [], rules: [], variables: new Map(), label: '', standard: '', levels };
		parent?.children.push(node);
		run(spec.body, point, node, depth + 1);
		node.label = labelOf(node, true);
		node.standard = labelOf(node, false);
		return node;
	};
	const variable = (node: PresNode) => (name: string): string => {
		for (let up: PresNode | undefined = node; up; up = up.parent) {
			const value = given.get(`${up.point.id} ${up.name}`)?.get(name) ?? up.variables.get(name);
			if (value !== undefined) return value;
		}
		return name === 'dir' ? 'norm' : name === 'hierBranch' ? 'std' : '';
	};
	const run = (items: readonly Item[], point: Point, node: PresNode, depth: number): void => {
		if (depth > MAX_DEPTH) throw new Unlaid('Layout definition is nested too deeply');
		for (const item of items) {
			budget.spend();
			switch (item.kind) {
				case 'node':
					build(item, point, node, depth);
					break;
				case 'forEach': {
					const loop = item.ref ? loops.get(item.ref) : item;
					if (!loop) throw new Unlaid(`Layout repeats the unknown loop ${item.ref}`);
					for (const next of follow(point, loop.steps, budget)) run(loop.body, next, node, depth + 1);
					break;
				}
				case 'choose': {
					const option = item.options.find(({ test }) => !test || holds(test, point, variable(node), budget));
					if (option) run(option.body, point, node, depth + 1);
					break;
				}
				case 'algorithm':
					node.algorithm = item.algorithm;
					break;
				case 'shape':
					node.shape = item.shape;
					break;
				case 'content':
					node.content = item.steps.length ? follow(point, item.steps, budget) : [];
					break;
				case 'constraints':
					node.constraints.push(...item.list);
					break;
				case 'rules':
					node.rules.push(...item.list);
					break;
				case 'variables':
					node.variables = new Map([...node.variables, ...item.values]);
			}
		}
	};
	return build(root, start, undefined, 0);
}

/** A shape without a label of its own takes one from what it shows, or else from what it stands for. */
function labelOf({ spec, shape, point, content, algorithm, parent }: PresNode, named: boolean): string {
	if (shape.type === 'none') return '';
	if (named && spec.label) return spec.label;
	const connector = parent?.algorithm.type === 'conn' ? parent : undefined;
	if (named && connector?.spec.label) return connector.spec.label;
	const subject = content[0] ?? point;
	const depth = Math.min(4, Math.max(1, subject.depth));
	const flat = (algorithm.type === 'conn' ? algorithm : connector?.algorithm)?.params.get('dim') === '1D' ? '1D' : '2D';
	if (subject.type === 'sibTrans') return `sibTrans${flat}${depth}`;
	if (subject.type === 'parTrans') return `parChTrans${flat}${depth}`;
	return subject.type === 'asst' ? `asst${Math.max(1, depth - 1)}` : `node${depth}`;
}
