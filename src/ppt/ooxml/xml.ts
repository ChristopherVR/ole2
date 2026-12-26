/**
 * XML of the OOXML copies: a bounded reader whose tree keeps the source text of
 * every tag, so that writing it back changes only what was edited.
 *
 * @module ppt/ooxml/xml
 */

const MAX_NODES = 500000;
const MAX_DEPTH = 200;

export class XmlError extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'XmlError';
	}
}

/** One element. Everything else (text, comments, declarations) is kept as source text. */
export interface XmlElement {
	/** Name with its prefix, such as 'a:off'. */
	name: string;
	/** Source between '<' and '>' without a closing slash: the name and attributes. */
	head: string;
	children: Array<XmlElement | string>;
	/** Written as `<name/>`. */
	empty: boolean;
}

export const isElement = (node: XmlElement | string): node is XmlElement => typeof node !== 'string';

/** Everything before the root element, the root, and everything after it. */
export interface XmlDocument {
	before: string;
	root: XmlElement;
	after: string;
}

const NAME = /^[A-Za-z_][\w.-]*(?::[A-Za-z_][\w.-]*)?/;
const ATTRIBUTES = /^(?:\s+[A-Za-z_][\w.:-]*\s*=\s*(?:"[^"<]*"|'[^'<]*'))*\s*$/;

export function parseXml(source: string): XmlDocument {
	const fail = (message: string): never => {
		throw new XmlError(message);
	};
	const stack: XmlElement[] = [];
	let root: XmlElement | undefined;
	let before = '';
	let after = '';
	let nodes = 0;
	const text = (value: string): void => {
		if (!value) return;
		const owner = stack[stack.length - 1];
		if (owner) owner.children.push(value);
		else if (/\S/.test(value) && !value.startsWith('<')) fail('Text outside the root element');
		else if (root) after += value;
		else before += value;
	};
	for (let at = 0; at < source.length; ) {
		if (++nodes > MAX_NODES) fail('XML node budget exceeded');
		const open = source.indexOf('<', at);
		if (open !== at) {
			text(source.slice(at, open < 0 ? undefined : open));
			if (open < 0) break;
			at = open;
			continue;
		}
		const special = source.startsWith('<!--', at) ? '-->' : source.startsWith('<?', at) ? '?>' : source.startsWith('<![CDATA[', at) ? ']]>' : undefined;
		if (special) {
			const end = source.indexOf(special, at + 2);
			if (end < 0) fail('Unfinished XML');
			text(source.slice(at, end + special.length));
			at = end + special.length;
			continue;
		}
		// Document types can define entities, which no Office part does.
		if (source.startsWith('<!', at)) fail('XML document types are not supported');
		const end = tagEnd(source, at);
		if (end < 0) fail('Unfinished XML');
		if (source[at + 1] === '/') {
			const owner = stack.pop();
			if (!owner || source.slice(at + 2, end).trimEnd() !== owner.name) fail('Mismatched XML tags');
			at = end + 1;
			continue;
		}
		const empty = source[end - 1] === '/';
		const head = source.slice(at + 1, empty ? end - 1 : end);
		const name = NAME.exec(head)?.[0];
		if (!name || !ATTRIBUTES.test(head.slice(name.length))) fail('Invalid XML tag');
		const element: XmlElement = { name: name!, head, children: [], empty };
		const owner = stack[stack.length - 1];
		if (owner) owner.children.push(element);
		else if (root) fail('More than one root element');
		else root = element;
		if (!empty) stack.push(element);
		if (stack.length > MAX_DEPTH) fail('XML nesting exceeds the limit');
		at = end + 1;
	}
	if (stack.length || !root) fail('Unfinished XML');
	return { before, root: root!, after };
}
/** Position of the '>' that ends a tag; quoted values can hold one too. */
function tagEnd(source: string, at: number): number {
	let quote = '';
	for (let i = at + 1; i < source.length; i++) {
		const c = source[i]!;
		if (quote) {
			if (c === quote) quote = '';
		} else if (c === '"' || c === "'") quote = c;
		else if (c === '>') return i;
		else if (c === '<') return -1;
	}
	return -1;
}

export function writeXml({ before, root, after }: XmlDocument): string {
	const parts: string[] = [before];
	const write = (node: XmlElement | string): void => {
		if (!isElement(node)) {
			parts.push(node);
			return;
		}
		if (node.empty && !node.children.length) {
			parts.push(`<${node.head}/>`);
			return;
		}
		parts.push(`<${node.head}>`);
		node.children.forEach(write);
		parts.push(`</${node.name}>`);
	};
	write(root);
	parts.push(after);
	return parts.join('');
}

const NAMED: Readonly<Record<string, string>> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };
export const unescapeXml = (text: string): string =>
	text.replace(/&(?:#x([\da-f]+)|#(\d+)|(\w+));/gi, (all, hex: string, decimal: string, name: string) => {
		if (name) return NAMED[name] ?? all;
		const code = hex ? parseInt(hex, 16) : Number(decimal);
		return code <= 0x10ffff ? String.fromCodePoint(code) : all;
	});
export const escapeXml = (text: string): string =>
	text.replace(/[&<>"\t\n\r]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] ?? `&#${c.charCodeAt(0)};`);

const attributePattern = (name: string): RegExp => new RegExp(`(\\s${name.replace(/[.:-]/g, '\\$&')}\\s*=\\s*)("[^"]*"|'[^']*')`);
export function attribute(node: XmlElement, name: string): string | undefined {
	const found = attributePattern(name).exec(node.head)?.[2];
	return found === undefined ? undefined : unescapeXml(found.slice(1, -1));
}
/** Set one attribute; `undefined` removes it. The others stay as they are written. */
export function setAttribute(node: XmlElement, name: string, value: string | number | undefined): void {
	const pattern = attributePattern(name);
	const text = value === undefined ? '' : `"${escapeXml(String(value))}"`;
	if (pattern.test(node.head)) node.head = node.head.replace(pattern, (_all, lead: string) => (value === undefined ? '' : lead + text));
	else if (value !== undefined) node.head = `${node.head.trimEnd()} ${name}=${text}`;
}

export const elements = (node: XmlElement): XmlElement[] => node.children.filter(isElement);
export const child = (node: XmlElement | undefined, name: string): XmlElement | undefined => node?.children.find((item): item is XmlElement => isElement(item) && item.name === name);
export const childrenNamed = (node: XmlElement, name: string): XmlElement[] => elements(node).filter((item) => item.name === name);
export function element(name: string, attributes: Readonly<Record<string, string | number | undefined>> = {}, children: Array<XmlElement | string> = []): XmlElement {
	const node: XmlElement = { name, head: name, children, empty: !children.length };
	for (const [key, value] of Object.entries(attributes)) if (value !== undefined) setAttribute(node, key, value);
	return node;
}
export const cloneElement = (node: XmlElement): XmlElement => ({ ...node, children: node.children.map((item) => (isElement(item) ? cloneElement(item) : item)) });
export function removeChildren(node: XmlElement, names: readonly string[]): void {
	node.children = node.children.filter((item) => !isElement(item) || !names.includes(item.name));
}
/** Put a child at the place that the schema's `order` of names gives it, replacing one of the same name. */
export function placeChild(node: XmlElement, item: XmlElement, order: readonly string[]): void {
	const same = node.children.findIndex((old) => isElement(old) && old.name === item.name);
	if (same >= 0) {
		node.children[same] = item;
		return;
	}
	const rank = order.indexOf(item.name);
	const at = node.children.findIndex((old) => isElement(old) && order.indexOf(old.name) > rank);
	node.children.splice(at < 0 ? node.children.length : at, 0, item);
}
/** Text of an element without markup. */
export const textOf = (node: XmlElement): string => node.children.map((item) => (isElement(item) ? textOf(item) : unescapeXml(item))).join('');
