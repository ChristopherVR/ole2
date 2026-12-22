/**
 * `FILTERXML`: a small XML reader and XPath 1.0 evaluator for the formula
 * calculator. Documents with a DTD are refused, as in Excel.
 *
 * @module legacy-excel-calc-xml
 */
import { XlsUncalculated } from './legacy-excel-calc-values.js';

interface XmlNode {
	kind: 'root' | 'element' | 'attribute' | 'text' | 'comment' | 'instruction';
	/** Name as written, with its prefix. */
	name: string;
	uri: string;
	value: string;
	children: XmlNode[];
	attributes: XmlNode[];
	parent?: XmlNode;
	order: number;
}

const NAME = /[\p{L}_][\p{L}\p{N}\p{M}._·-]*(?::[\p{L}_][\p{L}\p{N}\p{M}._·-]*)?/uy;
const NAMED: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
const MAX_DEPTH = 256;

class XmlFault extends Error {}
const fault = (): never => {
	throw new XmlFault();
};

function decode(text: string): string {
	return text.replace(/&([^;&]{0,12})(;?)/g, (_, name: string, end: string) => {
		if (!end) return fault();
		const code = /^#(?:x([0-9a-f]+)|(\d+))$/i.exec(name);
		if (!code) return NAMED[name] ?? fault();
		const point = code[1] ? Number.parseInt(code[1], 16) : Number(code[2]);
		const valid = point === 9 || point === 10 || point === 13 || (point >= 32 && point <= 0x10ffff && (point < 0xd800 || point > 0xdfff));
		return valid ? String.fromCodePoint(point) : fault();
	});
}

function readXml(source: string): { root: XmlNode; size: number } {
	const text = source.replace(/\r\n?/g, '\n');
	let at = 0;
	let order = 0;
	const node = (kind: XmlNode['kind'], name: string, value: string, parent?: XmlNode): XmlNode => ({
		kind, name, value, uri: '', children: [], attributes: [], order: order++, ...(parent ? { parent } : {}),
	});
	const root = node('root', '', '');
	const spaces: Map<string, string>[] = [new Map([['', ''], ['xml', 'http://www.w3.org/XML/1998/namespace']])];
	let open = root;
	const until = (end: string): string => {
		const stop = text.indexOf(end, at);
		if (stop < 0) return fault();
		const part = text.slice(at, stop);
		at = stop + end.length;
		return part;
	};
	const name = (): string => {
		NAME.lastIndex = at;
		const found = NAME.exec(text)?.[0] ?? fault();
		at += found.length;
		return found;
	};
	const space = (): boolean => {
		const start = at;
		while (/\s/.test(text[at] ?? '')) at++;
		return at > start;
	};
	const uriOf = (full: string, attribute: boolean): string => {
		const colon = full.indexOf(':');
		if (colon < 0 && attribute) return '';
		return spaces.at(-1)!.get(colon < 0 ? '' : full.slice(0, colon)) ?? fault();
	};
	const addText = (value: string, literal: boolean): void => {
		if (!value) return;
		if (open === root) {
			if (literal || /\S/.test(value)) fault();
			return;
		}
		const last = open.children.at(-1);
		if (last?.kind === 'text') last.value += value;
		else open.children.push(node('text', '', value, open));
	};
	if (/^<\?xml\s/.test(text)) {
		at = 2;
		until('?>');
	}
	while (at < text.length) {
		if (text[at] !== '<') {
			const next = text.indexOf('<', at);
			const part = text.slice(at, next < 0 ? text.length : next);
			if (part.includes(']]>')) fault();
			addText(decode(part), false);
			at += part.length;
			continue;
		}
		if (text.startsWith('<!--', at)) {
			at += 4;
			const value = until('-->');
			if (value.includes('--') || value.endsWith('-')) fault();
			open.children.push(node('comment', '', value, open));
		} else if (text.startsWith('<![CDATA[', at)) {
			at += 9;
			addText(until(']]>'), true);
		} else if (text.startsWith('<?', at)) {
			at += 2;
			const target = name();
			if (/^xml$/i.test(target)) fault();
			open.children.push(node('instruction', target, until('?>').trim(), open));
		} else if (text.startsWith('</', at)) {
			at += 2;
			if (open === root || name() !== open.name) fault();
			space();
			if (text[at++] !== '>') fault();
			open = open.parent!;
			spaces.pop();
		} else {
			at++;
			if (open === root && root.children.some((child) => child.kind === 'element')) fault();
			if (spaces.length > MAX_DEPTH) fault();
			const element = node('element', name(), '', open);
			const scope = new Map(spaces.at(-1)!);
			const seen = new Set<string>();
			while (space() && !/[/>]/.test(text[at] ?? '')) {
				const key = name();
				space();
				if (text[at++] !== '=' || seen.has(key)) fault();
				seen.add(key);
				space();
				const quote = text[at++] ?? '';
				if (quote !== '"' && quote !== "'") fault();
				const raw = until(quote);
				if (raw.includes('<')) fault();
				const value = decode(raw.replace(/[\t\n]/g, ' '));
				if (key === 'xmlns') scope.set('', value);
				else if (key.startsWith('xmlns:')) scope.set(key.slice(6), value || fault());
				else element.attributes.push(node('attribute', key, value, element));
			}
			spaces.push(scope);
			element.uri = uriOf(element.name, false);
			for (const attribute of element.attributes) attribute.uri = uriOf(attribute.name, true);
			open.children.push(element);
			if (text[at] === '/') {
				at++;
				spaces.pop();
			} else open = element;
			if (text[at++] !== '>') fault();
		}
	}
	if (open !== root || !root.children.some((child) => child.kind === 'element')) fault();
	return { root, size: order };
}

type XPathValue = XmlNode[] | string | number | boolean;
interface Scope {
	node: XmlNode;
	position: number;
	size: number;
}
type Expression = (scope: Scope) => XPathValue;

const content = (node: XmlNode): string =>
	node.kind === 'root' || node.kind === 'element'
		? node.children.map((child) => (child.kind === 'comment' || child.kind === 'instruction' ? '' : content(child))).join('')
		: node.value;
const string = (value: XPathValue): string => {
	if (Array.isArray(value)) return value[0] ? content(value[0]) : '';
	return typeof value === 'number' ? (Object.is(value, -0) ? '0' : String(value)) : String(value);
};
const number = (value: XPathValue): number => {
	if (typeof value === 'number') return value;
	if (typeof value === 'boolean') return value ? 1 : 0;
	const text = string(value).trim();
	return /^-?(\d+(\.\d*)?|\.\d+)$/.test(text) ? Number(text) : Number.NaN;
};
const boolean = (value: XPathValue): boolean =>
	Array.isArray(value) || typeof value === 'string' ? value.length > 0 : typeof value === 'number' ? value === value && value !== 0 : value;
const local = (name: string): string => name.slice(name.indexOf(':') + 1);

const FUNCTIONS: Record<string, { min: number; max: number; run: (scope: Scope, args: XPathValue[]) => XPathValue }> = {
	last: { min: 0, max: 0, run: (s) => s.size },
	position: { min: 0, max: 0, run: (s) => s.position },
	count: { min: 1, max: 1, run: (_, [a]) => (Array.isArray(a) ? a.length : fault()) },
	name: { min: 0, max: 1, run: (s, [a]) => (a === undefined ? s.node.name : Array.isArray(a) ? (a[0]?.name ?? '') : fault()) },
	'local-name': { min: 0, max: 1, run: (s, [a]) => local(a === undefined ? s.node.name : Array.isArray(a) ? (a[0]?.name ?? '') : fault()) },
	'namespace-uri': { min: 0, max: 1, run: (s, [a]) => (a === undefined ? s.node.uri : Array.isArray(a) ? (a[0]?.uri ?? '') : fault()) },
	string: { min: 0, max: 1, run: (s, [a]) => string(a ?? [s.node]) },
	concat: { min: 2, max: 255, run: (_, args) => args.map(string).join('') },
	'starts-with': { min: 2, max: 2, run: (_, [a, b]) => string(a!).startsWith(string(b!)) },
	contains: { min: 2, max: 2, run: (_, [a, b]) => string(a!).includes(string(b!)) },
	'substring-before': { min: 2, max: 2, run: (_, [a, b]) => { const at = string(a!).indexOf(string(b!)); return at < 0 ? '' : string(a!).slice(0, at); } },
	'substring-after': { min: 2, max: 2, run: (_, [a, b]) => { const at = string(a!).indexOf(string(b!)); return at < 0 ? '' : string(a!).slice(at + string(b!).length); } },
	substring: {
		min: 2, max: 3,
		run: (_, [a, b, c]) => {
			const start = Math.round(number(b!));
			const end = c === undefined ? Number.POSITIVE_INFINITY : start + Math.round(number(c));
			return [...string(a!)].filter((__, i) => i + 1 >= start && i + 1 < end).join('');
		},
	},
	'string-length': { min: 0, max: 1, run: (s, [a]) => [...string(a ?? [s.node])].length },
	'normalize-space': { min: 0, max: 1, run: (s, [a]) => string(a ?? [s.node]).trim().replace(/\s+/g, ' ') },
	translate: {
		min: 3, max: 3,
		run: (_, [a, b, c]) => {
			const [from, to] = [[...string(b!)], [...string(c!)]];
			return [...string(a!)].map((char) => { const at = from.indexOf(char); return at < 0 ? char : (to[at] ?? ''); }).join('');
		},
	},
	boolean: { min: 1, max: 1, run: (_, [a]) => boolean(a!) },
	not: { min: 1, max: 1, run: (_, [a]) => !boolean(a!) },
	true: { min: 0, max: 0, run: () => true },
	false: { min: 0, max: 0, run: () => false },
	number: { min: 0, max: 1, run: (s, [a]) => number(a ?? [s.node]) },
	sum: { min: 1, max: 1, run: (_, [a]) => (Array.isArray(a) ? a.reduce((total, node) => total + number([node]), 0) : fault()) },
	floor: { min: 1, max: 1, run: (_, [a]) => Math.floor(number(a!)) },
	ceiling: { min: 1, max: 1, run: (_, [a]) => Math.ceil(number(a!)) },
	round: { min: 1, max: 1, run: (_, [a]) => Math.round(number(a!)) },
};

const TOKEN = /\s*(?:(\/\/|::|\.\.|!=|<=|>=|[/@()[\],|+=<>*.$-])|("[^"]*"|'[^']*')|(\d+(?:\.\d*)?|\.\d+)|([\p{L}_][\p{L}\p{N}\p{M}._·-]*(?::(?!:)(?:[\p{L}_][\p{L}\p{N}\p{M}._·-]*|\*))?))/uy;
const OPERATORS = new Set(['and', 'or', 'div', 'mod']);

class XPath {
	readonly #tokens: string[] = [];
	#at = 0;
	#depth = 0;
	#work: number;

	constructor(
		text: string,
		readonly size: number,
	) {
		this.#work = 5_000_000;
		TOKEN.lastIndex = 0;
		const source = text.trimEnd();
		while (TOKEN.lastIndex < source.length) {
			const found = TOKEN.exec(source);
			if (!found) return fault();
			// A digit can follow a name's dot, so numbers such as `.5` are only read after an operator.
			this.#tokens.push(found[1] ?? found[2] ?? found[3] ?? found[4]!);
		}
	}

	parse(): Expression {
		const expression = this.#or();
		return this.#at === this.#tokens.length ? expression : fault();
	}
	#peek(offset = 0): string {
		return this.#tokens[this.#at + offset] ?? '';
	}
	#take(token: string): boolean {
		if (this.#peek() !== token) return false;
		this.#at++;
		return true;
	}
	#need(token: string): void {
		if (!this.#take(token)) fault();
	}
	#spend(amount: number): void {
		this.#work -= amount + 1;
		if (this.#work < 0) fault();
	}
	#chain(next: () => Expression, operators: Record<string, (a: XPathValue, b: XPathValue) => XPathValue>): Expression {
		let left = next();
		for (;;) {
			const token = this.#peek();
			const operator = Object.hasOwn(operators, token) ? operators[token]! : undefined;
			if (!operator) return left;
			this.#at++;
			const [a, b] = [left, next()];
			left = (scope) => operator(a(scope), b(scope));
		}
	}
	#or(): Expression {
		if (++this.#depth > 100) fault();
		const and = (): Expression => this.#chain(() => this.#equality(), { and: (a, b) => boolean(a) && boolean(b) });
		const result = this.#chain(and, { or: (a, b) => boolean(a) || boolean(b) });
		this.#depth--;
		return result;
	}
	#equality(): Expression {
		const same = (a: XPathValue, b: XPathValue, equal: boolean): boolean => {
			if (typeof a === 'boolean' || typeof b === 'boolean') return (boolean(a) === boolean(b)) === equal;
			const [left, right] = [Array.isArray(a) ? a.map(content) : [a], Array.isArray(b) ? b.map(content) : [b]];
			this.#spend(left.length * right.length);
			const numeric = typeof a === 'number' || typeof b === 'number';
			return left.some((x) => right.some((y) => (numeric ? number(x) === number(y) : string(x) === string(y)) === equal));
		};
		return this.#chain(() => this.#relation(), { '=': (a, b) => same(a, b, true), '!=': (a, b) => same(a, b, false) });
	}
	#relation(): Expression {
		const compare = (test: (x: number, y: number) => boolean) => (a: XPathValue, b: XPathValue): boolean => {
			const list = (value: XPathValue): number[] => (Array.isArray(value) ? value.map((node) => number([node])) : [number(value)]);
			const [left, right] = [list(a), list(b)];
			this.#spend(left.length * right.length);
			return left.some((x) => right.some((y) => test(x, y)));
		};
		return this.#chain(() => this.#sum(), {
			'<': compare((x, y) => x < y),
			'>': compare((x, y) => x > y),
			'<=': compare((x, y) => x <= y),
			'>=': compare((x, y) => x >= y),
		});
	}
	#sum(): Expression {
		const product = (): Expression =>
			this.#chain(() => this.#unary(), {
				'*': (a, b) => number(a) * number(b),
				div: (a, b) => number(a) / number(b),
				mod: (a, b) => number(a) % number(b),
			});
		return this.#chain(product, { '+': (a, b) => number(a) + number(b), '-': (a, b) => number(a) - number(b) });
	}
	#unary(): Expression {
		let negative = false;
		let any = false;
		while (this.#take('-')) {
			negative = !negative;
			any = true;
		}
		const inner = this.#chain(() => this.#path(), {
			'|': (a, b) => (Array.isArray(a) && Array.isArray(b) ? inOrder([...a, ...b]) : fault()),
		});
		return any ? (scope) => (negative ? -number(inner(scope)) : number(inner(scope))) : inner;
	}
	#path(): Expression {
		const token = this.#peek();
		const isCall = this.#peek(1) === '(' && Object.hasOwn(FUNCTIONS, token);
		if (token === '(' || isCall || /^["'\d]/.test(token) || /^\.\d/.test(token)) {
			let value = this.#primary(isCall);
			if (this.#peek() === '[') {
				const tests = this.#predicates();
				const inner = value;
				value = (scope) => {
					const nodes = inner(scope);
					return Array.isArray(nodes) ? this.#keep(nodes, tests) : fault();
				};
			}
			if (this.#peek() !== '/' && this.#peek() !== '//') return value;
			const steps = this.#steps();
			return (scope) => {
				const nodes = value(scope);
				return Array.isArray(nodes) ? steps(nodes) : fault();
			};
		}
		if (token === '/' || token === '//') {
			const next = this.#peek(1);
			if (token === '/' && !/^[\p{L}_@.*]/u.test(next)) {
				this.#at++;
				return (scope) => [rootOf(scope.node)];
			}
			const steps = this.#steps();
			return (scope) => steps([rootOf(scope.node)]);
		}
		const first = this.#step();
		const steps = this.#peek() === '/' || this.#peek() === '//' ? this.#steps() : undefined;
		return (scope) => {
			const nodes = first([scope.node]);
			return steps ? steps(nodes) : nodes;
		};
	}
	#primary(isCall: boolean): Expression {
		const token = this.#tokens[this.#at++]!;
		if (token === '(') {
			const inner = this.#or();
			this.#need(')');
			return inner;
		}
		if (!isCall) {
			const value = /^["']/.test(token) ? token.slice(1, -1) : Number(token);
			return () => value;
		}
		this.#at++;
		const args: Expression[] = [];
		if (!this.#take(')')) {
			do args.push(this.#or());
			while (this.#take(','));
			this.#need(')');
		}
		const { min, max, run } = FUNCTIONS[token]!;
		if (args.length < min || args.length > max) fault();
		return (scope) => run(scope, args.map((arg) => arg(scope)));
	}
	#steps(): (nodes: XmlNode[]) => XmlNode[] {
		const list: ((nodes: XmlNode[]) => XmlNode[])[] = [];
		for (;;) {
			if (this.#take('//')) list.push((nodes) => this.#walk(nodes, 'descendant-or-self', () => true, []));
			else if (!this.#take('/')) break;
			list.push(this.#step());
		}
		return (nodes) => list.reduce((from, step) => step(from), nodes);
	}
	#step(): (nodes: XmlNode[]) => XmlNode[] {
		if (this.#take('.')) return (nodes) => nodes;
		if (this.#take('..')) return (nodes) => this.#walk(nodes, 'parent', () => true, []);
		let axis = 'child';
		if (this.#take('@')) axis = 'attribute';
		else if (this.#peek(1) === '::') {
			axis = this.#peek();
			this.#at += 2;
			if (axis === 'namespace') throw new XlsUncalculated('xpath-namespace-axis');
			if (!Object.hasOwn(AXES, axis)) fault();
		}
		const token = this.#tokens[this.#at++] ?? fault();
		const main = axis === 'attribute' ? 'attribute' : 'element';
		let test: (node: XmlNode) => boolean;
		if (this.#peek() === '(' && /^(text|node|comment|processing-instruction)$/.test(token)) {
			this.#at++;
			const target = token === 'processing-instruction' && this.#peek() !== ')' ? this.#tokens[this.#at++]!.slice(1, -1) : undefined;
			this.#need(')');
			const kind = token === 'processing-instruction' ? 'instruction' : token;
			test = (node) => kind === 'node' || (node.kind === kind && (target === undefined || node.name === target));
		} else if (token === '*') test = (node) => node.kind === main;
		else if (token.endsWith(':*')) test = (node) => node.kind === main && node.name.startsWith(token.slice(0, -1));
		else if (/^[\p{L}_]/u.test(token) && (!OPERATORS.has(token) || this.#at > 0))
			test = (node) => node.kind === main && node.name === token;
		else return fault();
		const tests = this.#predicates();
		return (nodes) => this.#walk(nodes, axis, test, tests);
	}
	#predicates(): Expression[] {
		const tests: Expression[] = [];
		while (this.#take('[')) {
			tests.push(this.#or());
			this.#need(']');
		}
		return tests;
	}
	#keep(nodes: XmlNode[], tests: readonly Expression[]): XmlNode[] {
		let list = nodes;
		for (const test of tests) {
			this.#spend(list.length);
			const size = list.length;
			list = list.filter((node, i) => {
				const value = test({ node, position: i + 1, size });
				return typeof value === 'number' ? value === i + 1 : boolean(value);
			});
		}
		return list;
	}
	#walk(nodes: readonly XmlNode[], axis: string, test: (node: XmlNode) => boolean, tests: readonly Expression[]): XmlNode[] {
		const out: XmlNode[] = [];
		for (const node of nodes) {
			const found: XmlNode[] = [];
			for (const item of AXES[axis]!(node)) {
				this.#spend(0);
				if (test(item)) found.push(item);
			}
			for (const item of this.#keep(found, tests)) out.push(item);
		}
		return inOrder(out);
	}
}

const inOrder = (nodes: XmlNode[]): XmlNode[] => [...new Set(nodes)].sort((a, b) => a.order - b.order);
const rootOf = (node: XmlNode): XmlNode => (node.parent ? rootOf(node.parent) : node);
function* descendants(node: XmlNode): Generator<XmlNode> {
	for (const child of node.children) {
		yield child;
		yield* descendants(child);
	}
}
function* ancestors(node: XmlNode): Generator<XmlNode> {
	for (let up = node.parent; up; up = up.parent) yield up;
}
const siblings = (node: XmlNode, after: boolean): XmlNode[] => {
	if (!node.parent || node.kind === 'attribute') return [];
	const list = node.parent.children;
	const at = list.indexOf(node);
	return after ? list.slice(at + 1) : list.slice(0, at).reverse();
};
const AXES: Record<string, (node: XmlNode) => Iterable<XmlNode>> = {
	child: (node) => node.children,
	descendant: descendants,
	'descendant-or-self': function* (node) {
		yield node;
		yield* descendants(node);
	},
	self: (node) => [node],
	parent: (node) => (node.parent ? [node.parent] : []),
	attribute: (node) => node.attributes,
	ancestor: ancestors,
	'ancestor-or-self': function* (node) {
		yield node;
		yield* ancestors(node);
	},
	'following-sibling': (node) => siblings(node, true),
	'preceding-sibling': (node) => siblings(node, false),
	following: function* (node) {
		for (let at: XmlNode | undefined = node; at; at = at.parent)
			for (const next of siblings(at, true)) {
				yield next;
				yield* descendants(next);
			}
	},
	preceding: function* (node) {
		for (let at: XmlNode | undefined = node; at; at = at.parent)
			for (const next of siblings(at, false)) {
				yield* [...descendants(next)].reverse();
				yield next;
			}
	},
};

/**
 * Texts of the elements and attributes an XPath selects, or undefined where the
 * document, the path or its result is not valid. Text of child elements is left
 * out, as Excel does.
 */
export function filterXml(xml: string, path: string): (string | undefined)[] | undefined {
	try {
		const { root, size } = readXml(xml);
		const value = new XPath(path, size).parse()({ node: root, position: 1, size: 1 });
		if (!Array.isArray(value) || !value.length) return undefined;
		return value.map((node) => {
			if (node.kind === 'attribute') return node.value;
			if (node.kind !== 'element') return undefined;
			return node.children.map((child) => (child.kind === 'text' ? child.value : '')).join('');
		});
	} catch (error) {
		if (error instanceof XmlFault) return undefined;
		throw error;
	}
}
