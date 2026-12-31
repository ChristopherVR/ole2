/**
 * Elements of an SVG document with the style that its attributes and its
 * style sheets give them.
 *
 * @module svg/document
 */

import { isElement, parseXml, unescapeXml, XmlError, type XmlElement } from '../ppt/ooxml/xml.js';
import { length } from './values.js';

export type Refuse = (what: string) => never;
export type Style = Readonly<Record<string, string>>;
export interface SvgElement {
	/** Name without prefix; empty for elements of other vocabularies. */
	readonly name: string;
	readonly attributes: ReadonlyMap<string, string>;
	readonly children: readonly (SvgElement | string)[];
	readonly parent?: SvgElement;
}

const NAMESPACE = 'http://www.w3.org/2000/svg';
const INHERITED = 'fill fill-rule fill-opacity stroke stroke-width stroke-linecap stroke-linejoin stroke-miterlimit stroke-dasharray stroke-dashoffset stroke-opacity color font-family font-size font-weight font-style font-variant text-anchor text-decoration text-decoration-line text-transform visibility clip-rule marker-start marker-mid marker-end letter-spacing word-spacing white-space paint-order direction dominant-baseline writing-mode text-orientation color-interpolation'.split(' ');
const OWN = 'opacity display clip-path mask filter overflow stop-color stop-opacity transform transform-origin vector-effect baseline-shift alignment-baseline mix-blend-mode x y width height cx cy r rx ry d isolation'.split(' ');
const PRESENTATION = new Set([...INHERITED, ...OWN]);
const INHERITS = new Set(INHERITED);
const SIZES: Readonly<Record<string, number>> = { 'xx-small': 9, 'x-small': 10, small: 13, medium: 16, large: 18, 'x-large': 24, 'xx-large': 32 };
const GEOMETRY = new Set('x y width height cx cy r rx ry'.split(' '));
const RELATIVE = /\d(s?v(?:w|h|i|b|min|max)|[ld]v(?:w|h|i|b|min|max)|r?lh|r?ic|r?cap|r?ch|cq\w+)\b/i;
const MAX_SELECTOR = 1000, MAX_RULES = 5000, MAX_MATCHES = 5_000_000;

/** Document types are dropped; the short names they may define are filled in. */
function withoutDoctype(source: string, refuse: Refuse): string {
	const start = source.search(/<!DOCTYPE/i);
	if (start < 0 || /<(?![?!])/.test(source.slice(0, start))) return source;
	let end = start, depth = 0, quote = '';
	for (; end < source.length; end++) {
		const c = source[end]!;
		if (quote) { if (c === quote) quote = ''; }
		else if (c === '"' || c === "'") quote = c;
		else if (c === '[') depth++;
		else if (c === ']') depth--;
		else if (c === '>' && depth <= 0) break;
	}
	const type = source.slice(start, end), rest = source.slice(0, start) + source.slice(end + 1), values = new Map([...type.matchAll(/<!ENTITY\s+([\w.-]+)\s+(?:"([^"]*)"|'([^']*)')\s*>/g)].map(([, name, a, b]) => [name!, (a ?? b)!]));
	if (!values.size) return rest;
	// The five names that XML has itself keep their meaning.
	for (const name of ['amp', 'lt', 'gt', 'quot', 'apos']) values.delete(name);
	let size = rest.length;
	const filled = (text: string, depth: number): string => text.replace(/&([\w.-]+);/g, (all, name: string) => {
		const value = values.get(name);
		if (value === undefined) return all;
		if (depth > 20 || (size += value.length) > 64 * 1024 * 1024) refuse('too much text from entities');
		return filled(value, depth + 1);
	});
	return filled(rest, 0);
}

export function parseSvg(source: string, refuse: Refuse): SvgElement {
	const convert = ({ head, name, children }: XmlElement, parent: SvgElement | undefined, spaces: ReadonlyMap<string, string>): SvgElement => {
		const attributes = new Map<string, string>(), own = new Map(spaces);
		for (const [, key, a, b] of head.slice(name.length).matchAll(/([\w.:-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
			const value = unescapeXml((a ?? b)!);
			if (key === 'xmlns') own.set('', value);
			else if (key!.startsWith('xmlns:')) own.set(key!.slice(6), value);
			else if (/^(xlink:)?href$/.test(key!)) { if (key === 'href' || !attributes.has('href')) attributes.set('href', value); }
			else attributes.set(key!, value);
		}
		const [, prefix = '', local = ''] = /^(?:(.*):)?(.*)$/.exec(name)!, space = own.get(prefix);
		const element: { name: string; attributes: Map<string, string>; children: (SvgElement | string)[]; parent?: SvgElement } = { name: space === NAMESPACE || (space === undefined && !prefix) ? local : '', attributes, children: [], ...(parent && { parent }) };
		for (const child of children) {
			if (isElement(child)) element.children.push(convert(child, element, own));
			else if (child.startsWith('<![CDATA[')) element.children.push(child.slice(9, -3));
			else if (!child.startsWith('<')) element.children.push(unescapeXml(child));
		}
		return element;
	};
	let tree: SvgElement;
	try {
		tree = convert(parseXml(withoutDoctype(source.replace(/^\ufeff/, ''), refuse)).root, undefined, new Map());
	} catch (error) {
		if (error instanceof XmlError) return refuse(`damaged XML (${error.message})`);
		throw error;
	}
	return tree.name === 'svg' ? tree : refuse('another root element than svg');
}

/** Whether an element is for English readers and needs no extensions; pictures are converted for those. */
export const applies = ({ attributes }: SvgElement): boolean => !attributes.get('requiredExtensions') && /^(|.*\ben\b.*)$/i.test(attributes.get('systemLanguage') ?? '');

type Test = (element: SvgElement) => boolean;
/** How an element belongs to the one that the part before describes. */
type Link = ' ' | '>' | '+' | '~';
interface Rule { readonly tests: readonly { readonly test: Test; readonly link: Link }[]; readonly weight: number; readonly order: number; readonly set: Declarations }
type Declarations = readonly { readonly name: string; readonly value: string; readonly important: boolean }[];

function declarations(text: string): Declarations {
	// Semicolons and colons can be inside quotes and brackets, as in data addresses.
	const parts = text.replace(/\/\*[\s\S]*?(?:\*\/|$)/g, '').match(/(?:"[^"]*"|'[^']*'|\([^()]*(?:\([^()]*\)[^()]*)*\)|[^;"'(]|["'(])+/g) ?? [];
	return parts.flatMap((part) => {
		const at = part.indexOf(':'), name = part.slice(0, at).trim();
		if (at < 1 || !/^[\w-]+$/.test(name)) return [];
		const value = part.slice(at + 1).trim(), plain = value.replace(/!\s*important$/i, '').trimEnd();
		return [{ name: name.startsWith('--') ? name : name.toLowerCase(), value: plain, important: plain !== value }];
	});
}

interface Siblings { readonly all: readonly SvgElement[]; readonly places: ReadonlyMap<SvgElement, { readonly child: number; readonly type: number }>; readonly types: ReadonlyMap<string, number> }
const known = new WeakMap<SvgElement, Siblings>();
/** Elements next to one another, this one included, and their places. */
function siblings(element: SvgElement): Siblings {
	const { parent } = element, found = parent && known.get(parent);
	if (found) return found;
	const all = parent ? parent.children.filter((child): child is SvgElement => typeof child !== 'string') : [element], types = new Map<string, number>();
	const places = new Map(all.map((item, child) => { const type = types.get(item.name) ?? 0; types.set(item.name, type + 1); return [item, { child, type }]; })), list = { all, places, types };
	if (parent) known.set(parent, list);
	return list;
}
/** `odd`, `even`, `3` or `2n+1` as a test for a place that counts from 1. */
function counts(text: string): ((place: number) => boolean) | undefined {
	const plain = text.trim().toLowerCase().replace(/\s*([+-])\s*/g, '$1'), match = /^(?:([+-]?\d*)n)?([+-]?\d+)?$/.exec(plain === 'odd' ? '2n+1' : plain === 'even' ? '2n' : plain);
	if (!match || (match[1] === undefined && match[2] === undefined)) return undefined;
	const step = match[1] === undefined ? 0 : /^[+-]?$/.test(match[1]) ? Number(`${match[1]}1`) : Number(match[1]), first = Number(match[2] ?? 0);
	return (place) => (step ? (place - first) / step >= 0 && (place - first) % step === 0 : place === first);
}
/** Tests for the place of an element among its siblings; undefined for another word. */
function placeOf(state: string, value: string | undefined): Test | undefined {
	const match = /^:(first|last|only|nth|nth-last)-(child|of-type)$/.exec(state);
	if (!match) return undefined;
	const [, way, kind] = match, fits = /^nth/.test(way!) ? counts(value ?? '') : (place: number): boolean => place === 1;
	if (!fits) return undefined;
	return (element) => {
		const { all, places, types } = siblings(element), own = places.get(element)!, [at, count] = kind === 'child' ? [own.child, all.length] : [own.type, types.get(element.name)!];
		return way === 'only' ? count === 1 : fits(/last/.test(way!) ? count - at : at + 1);
	};
}
const ATTRIBUTE: Readonly<Record<string, (own: string, value: string) => boolean>> = {
	'': (own, value) => own === value, '~': (own, value) => own.split(/\s+/).includes(value), '|': (own, value) => own === value || own.startsWith(`${value}-`),
	'^': (own, value) => value !== '' && own.startsWith(value), $: (own, value) => value !== '' && own.endsWith(value), '*': (own, value) => value !== '' && own.includes(value),
};
/** Names, classes, ids, attributes and places of one element; undefined for what never matches a still picture. */
function compound(part: string, refuse: () => never): { test: Test; weight: number } | undefined {
	const checks: Test[] = [];
	let weight = 0;
	for (let rest = part; rest; ) {
		const match = /^(?:\*|([\w-]+)|\.([\w-]+)|#([\w-]+)|\[\s*([\w:-]+)\s*(?:([~|^$*]?)=\s*(?:"([^"]*)"|'([^']*)'|([^"'\]\s]*))\s*)?\]|(::?[\w-]+)(?:\(([^()]*)\))?)/.exec(rest);
		if (!match) return refuse();
		const [all, name, group, id, key, how, quoted, single, bare, state, inside] = match, value = quoted ?? single ?? bare;
		rest = rest.slice(all.length);
		if (name) checks.push((element) => element.name === name);
		else if (group) checks.push((element) => (element.attributes.get('class') ?? '').split(/\s+/).includes(group));
		else if (id) checks.push((element) => element.attributes.get('id') === id);
		else if (key) checks.push((element) => { const own = element.attributes.get(key); return own !== undefined && (value === undefined || ATTRIBUTE[how ?? '']!(own, value)); });
		else if (state === ':root') checks.push((element) => !element.parent);
		else if (state === ':not' && inside?.trim() && !/[\s>+~,]/.test(inside.trim().replace(/\[[^\]]*\]/g, ''))) {
			const other = compound(inside.trim(), refuse);
			if (other) checks.push((element) => !other.test(element));
			weight += (other?.weight ?? 100) - 100;
		} else if (state) {
			if (/^::|^:(hover|active|focus.*|visited|target|link|any-link)$/.test(state)) return undefined;
			checks.push(placeOf(state, inside) ?? refuse());
		}
		weight += id ? 10000 : name ? 1 : all === '*' ? 0 : 100;
	}
	return { test: (element) => checks.every((check) => check(element)), weight };
}
/** A selector; undefined for those that never match a still picture. */
function selector(text: string, refuse: Refuse): Pick<Rule, 'tests' | 'weight'> | undefined {
	const tests: { test: Test; link: Link }[] = [], plain = text.trim(), stop = (): never => refuse(`the style selector "${plain.slice(0, 60)}"`);
	let weight = 0, link: Link = ' ';
	if (plain.length > MAX_SELECTOR) stop();
	// Signs inside of brackets join nothing.
	for (const part of plain.match(/[>+~]|(?:\[[^\]]*\]|\([^)]*\)|[^\s>+~[(])+/g) ?? []) {
		if (part === '>' || part === '+' || part === '~') { if (link !== ' ' || !tests.length) stop(); link = part; continue; }
		const found = compound(part, stop);
		if (!found) return undefined;
		tests.push({ test: found.test, link });
		weight += found.weight;
		link = ' ';
	}
	return link === ' ' && tests.length ? { tests, weight } : stop();
}

function rulesOf(sheet: string, refuse: Refuse, out: Rule[]): void {
	const text = sheet.replace(/\/\*[\s\S]*?(?:\*\/|$)/g, '').replace(/<!--|-->/g, '').replace(/@(?:import|charset|namespace)[^;]*;/gi, '');
	for (let at = 0; ; ) {
		const open = text.indexOf('{', at);
		if (open < 0) return;
		let close = open + 1;
		for (let depth = 1; close < text.length && depth; close++) depth += text[close] === '{' ? 1 : text[close] === '}' ? -1 : 0;
		const head = text.slice(at, open).trim(), body = text.slice(open + 1, close - (text[close - 1] === '}' ? 1 : 0));
		at = close;
		if (head.startsWith('@')) {
			// Of the styles for media, those for any screen hold.
			if (/^@media\s+(?:only\s+)?(?:all|screen)\s*$/i.test(head) || /^@layer\b/i.test(head)) rulesOf(body, refuse, out);
			continue;
		}
		const set = declarations(body);
		for (const part of set.length ? head.split(/,(?![^[(]*[\])])/) : []) {
			const found = selector(part, refuse);
			if (found) out.push({ ...found, set, order: out.length });
			if (out.length > MAX_RULES) refuse('more than 5,000 style rules');
		}
	}
}

/** Works out the style of every element, each from that of its parent. */
export class Styles {
	readonly #rules: Rule[] = [];
	readonly #ids = new Map<string, SvgElement>();
	readonly #declared = new Map<SvgElement, ReadonlyMap<string, string>>();
	#matches = 0;
	constructor(readonly root: SvgElement, private readonly refuse: Refuse) {
		const visit = (element: SvgElement): void => {
			const id = element.attributes.get('id');
			if (id && !this.#ids.has(id)) this.#ids.set(id, element);
			if (element.name === 'style' && /^(text\/css)?$/i.test(element.attributes.get('type')?.trim() ?? '')) rulesOf(element.children.filter((child) => typeof child === 'string').join(''), refuse, this.#rules);
			for (const child of element.children) if (typeof child !== 'string') visit(child);
		};
		visit(root);
		this.#rules.sort((a, b) => a.weight - b.weight || a.order - b.order);
	}
	byId(address: string | undefined): SvgElement | undefined {
		const id = /^\s*#(.+?)\s*$/.exec(address ?? '')?.[1];
		if (id === undefined) return undefined;
		let plain = id;
		try { plain = decodeURIComponent(id); } catch { /* A percent sign of the name itself. */ }
		return this.#ids.get(id) ?? this.#ids.get(plain);
	}
	#fits({ tests }: Rule, element: SvgElement): boolean {
		/** `element` fits the part after `at`. */
		const from = (at: number, element: SvgElement): boolean => {
			if (at < 0) return true;
			const { link } = tests[at + 1]!, beside = link === '+' || link === '~', near = beside ? siblings(element) : undefined;
			let place = near?.places.get(element)?.child ?? 0;
			for (let node = near ? near.all[--place] : element.parent; node; node = near ? near.all[--place] : node.parent) {
				if (++this.#matches > MAX_MATCHES) this.refuse('too many style rules for its elements');
				if (tests[at]!.test(node) && from(at - 1, node)) return true;
				if (link === '>' || link === '+') return false;
			}
			return false;
		};
		if (++this.#matches > MAX_MATCHES) this.refuse('too many style rules for its elements');
		return tests[tests.length - 1]!.test(element) && from(tests.length - 2, element);
	}
	/** Size of the font of the whole document, which `rem` counts in. */
	#base(): number {
		return Number(this.of(this.root, {})['font-size'] ?? 16);
	}
	#own(element: SvgElement): ReadonlyMap<string, string> {
		let own = this.#declared.get(element);
		if (own) return own;
		const out = new Map<string, string>(), late: [string, string][] = [];
		for (const [name, value] of element.attributes) if (PRESENTATION.has(name)) out.set(name, value);
		const add = (list: Declarations): void => {
			for (const { name, value, important } of list) {
				// The value stays where it is in the order, so that short forms are resolved right.
				out.delete(name);
				out.set(name, value);
				if (important) late.push([name, value]);
			}
		};
		for (const rule of this.#rules) if (this.#fits(rule, element)) add(rule.set);
		add(declarations(element.attributes.get('style') ?? ''));
		for (const [name, value] of late) { out.delete(name); out.set(name, value); }
		this.#declared.set(element, (own = out));
		return own;
	}
	of(element: SvgElement, parent: Style): Style {
		const own = this.#own(element), style: Record<string, string> = {};
		for (const [name, value] of Object.entries(parent)) if (INHERITS.has(name) || name.startsWith('--')) style[name] = value;
		for (const [name, value] of own) if (name.startsWith('--')) style[name] = value;
		const resolved = (text: string): string | undefined => {
			let value = text;
			for (let i = 0; value.includes('var('); i++) {
				if (i > 50 || value.length > 100000) return undefined;
				let missing = false;
				value = value.replace(/var\(\s*(--[\w-]+)\s*(?:,((?:[^()]|\([^()]*\))*))?\)/, (_, name: string, other?: string) => style[name] ?? other?.trim() ?? ((missing = true), ''));
				if (missing) return undefined;
			}
			return value.trim();
		};
		const put = (name: string, value: string): void => {
			if (/^(inherit|unset|revert|initial)$/i.test(value)) {
				const take = /^inherit$/i.test(value) || (!/^initial$/i.test(value) && INHERITS.has(name));
				if (take && parent[name] !== undefined) style[name] = parent[name]!;
				else delete style[name];
			} else style[name] = value;
		};
		for (const [name, raw] of own) {
			const value = name.startsWith('--') ? undefined : resolved(raw);
			if (value === undefined) continue;
			if (name === 'marker') for (const place of ['start', 'mid', 'end']) put(`marker-${place}`, value);
			else if (name === 'font') {
				const match = /^(.*?)\s*((?:\d*\.)?\d+(?:e-?\d+)?[a-z%]*|xx-small|x-small|small|medium|large|x-large|xx-large)(?:\s*\/\s*\S+)?\s+([^/]+)$/i.exec(value);
				if (!match) continue;
				style['font-style'] = /italic|oblique/i.test(match[1]!) ? 'italic' : 'normal';
				style['font-weight'] = /\b(bold|bolder|lighter|[1-9]\d\d)\b/i.exec(match[1]!)?.[1] ?? 'normal';
				style['font-size'] = match[2]!;
				style['font-family'] = match[3]!;
			} else if (/^text-decoration/.test(name) && parent[name] && !/^(inherit|unset|revert|initial)$/i.test(value)) {
				// Lines of the elements around stay; `none` adds no other.
				style[name] = /^none$/i.test(value) ? parent[name]! : `${parent[name]} ${value}`;
			} else {
				if (RELATIVE.test(value) && (GEOMETRY.has(name) || /-(width|size|dasharray|dashoffset|spacing)$/.test(name))) this.refuse(`a length in ${RELATIVE.exec(value)![1]}`);
				put(name, element.parent && value.includes('rem') ? value.replace(/([\d.]+)rem\b/gi, (_, size: string) => `${Number(size) * this.#base()}px`) : value);
			}
		}
		const above = Number(parent['font-size'] ?? 16), size = style['font-size'];
		if (size === undefined || size !== parent['font-size']) {
			const value = SIZES[size?.toLowerCase() ?? 'medium'] ?? (size?.toLowerCase() === 'larger' ? above * 1.2 : size?.toLowerCase() === 'smaller' ? above / 1.2 : length(size, { font: above, percent: above }));
			style['font-size'] = String(value !== undefined && value >= 0 ? value : above);
		}
		if (/^(bolder|lighter)$/i.test(style['font-weight'] ?? '')) {
			const old = parent['font-weight'], base = old === 'bold' ? 700 : Number(old) || 400;
			style['font-weight'] = String(/^b/i.test(style['font-weight']!) ? (base < 400 ? 400 : base < 600 ? 700 : 900) : base < 600 ? 100 : base < 800 ? 400 : 700);
		}
		if (/^currentcolor$/i.test(style.color ?? '')) { if (parent.color) style.color = parent.color; else delete style.color; }
		return style;
	}
}
