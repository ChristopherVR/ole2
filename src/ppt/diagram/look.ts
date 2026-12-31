/**
 * How the quick style and the colours of SmartArt make its shapes look
 * (ECMA-376 part 1, 21.4.4 and 21.4.5). A shape goes by its style label and by
 * its position among the shapes with the same one.
 *
 * @module ppt/diagram/look
 */

import { attribute, child, childrenNamed, cloneElement, element, elements, isElement, setAttribute, type XmlElement } from '../ooxml/xml.js';
import { colorOf, hslOf, type Theme } from '../render/theme.js';
import { Unlaid } from './definition.js';

export interface Look {
	readonly fill: XmlElement;
	readonly line: XmlElement;
	readonly effects: XmlElement;
	/** Camera, light and body of a shape that is not flat. */
	readonly depth: readonly XmlElement[];
	/** Depth of the text itself. */
	readonly text: readonly XmlElement[];
	/** Theme references without the one for the text. */
	readonly style: XmlElement;
	/** Font and colour of the text (`a:fontRef`). */
	readonly ink: XmlElement;
}
const SHEET = 'a:schemeClr';
const none = (): XmlElement => element('a:noFill');

/** SmartArt does not turn gradients with its shapes. */
function level(fill: XmlElement): XmlElement {
	if (fill.name === 'a:gradFill') setAttribute(fill, 'rotWithShape', 0);
	return fill;
}
/** Put a colour in where a list of the theme leaves the choice to the shape. */
function inked(node: XmlElement, color: XmlElement | undefined): XmlElement {
	if (color && node.name === SHEET && attribute(node, 'val') === 'phClr') return { ...cloneElement(color), empty: false, children: [...cloneElement(color).children, ...cloneElement(node).children] };
	return { ...node, children: node.children.map((item) => (isElement(item) ? inked(item, color) : item)) };
}

export class Looks {
	readonly #styles = new Map<string, XmlElement>();
	readonly #colors = new Map<string, XmlElement>();
	constructor(style: XmlElement, colors: XmlElement, readonly theme: Theme) {
		for (const [root, map] of [[style, this.#styles], [colors, this.#colors]] as const) for (const label of childrenNamed(root, 'dgm:styleLbl')) map.set(attribute(label, 'name') ?? '', label);
	}
	/** Colour of a list for one of `count` shapes; undefined for a list without one. */
	#color(label: string, list: string, index: number, count: number): XmlElement | undefined {
		const node = child(this.#colors.get(label), list);
		const all = node ? elements(node) : [];
		if (!all.length) return undefined;
		const method = attribute(node!, 'meth') ?? 'span';
		if (all.length === 1) return shifted(all[0]!);
		if (method === 'repeat') return shifted(all[index % all.length]!);
		// The colours are spread over the shapes; in a cycle they come back to the first one.
		const last = all.length - 1;
		const way = method === 'cycle' ? (index / count) * 2 * last : (index / Math.max(1, count - 1)) * last;
		const at = way > last ? 2 * last - way : way;
		const from = Math.min(Math.floor(at), last - 1);
		const [a, b] = [this.#hsl(all[from]!), this.#hsl(all[from + 1]!)];
		return shifted(all[from]!, a.map((value, i) => (b[i]! - value) * (at - from)));
	}
	#hsl(color: XmlElement): readonly number[] {
		const known = colorOf(element('a:solidFill', {}, [color]), this.theme);
		if (!known) throw new Unlaid('SmartArt has a colour that is not known here');
		return [...hslOf(known), known[3]];
	}
	/** Colours of a format that a layout gives a shape: its first accent is the one that the label has. */
	format(item: XmlElement, label: string, fill: XmlElement): XmlElement {
		const first = elements(child(this.#colors.get(label), 'dgm:fillClrLst') ?? item)[0];
		const own = child(fill, SHEET);
		const change = (node: XmlElement): XmlElement => {
			if (node.name !== SHEET || attribute(node, 'val') !== 'accent1') return { ...node, children: node.children.map((next) => (isElement(next) ? change(next) : next)) };
			if (!elements(node).length) return cloneElement(own ?? node);
			const result = cloneElement(node);
			if (first?.name === SHEET) setAttribute(result, 'val', attribute(first, 'val'));
			return result;
		};
		return change(item);
	}
	/** Look of the shape with a number among the `count` shapes that have the label. `standard` is the label to take when the style does not know it. */
	of(label: string, standard: string, index: number, count: number): Look {
		// Some styles of PowerPoint leave labels out.
		const style = this.#styles.get(label) ?? this.#styles.get(standard);
		if (!style || !this.#colors.has(label)) throw new Unlaid(`The style or the colours of the SmartArt say nothing about shapes of the kind ${label}`);
		const references = child(style, 'dgm:style');
		const color = (list: string): XmlElement | undefined => this.#color(label, list, index, count);
		const { fills, lines, effects } = this.theme;
		const pick = (name: string, list: readonly XmlElement[]): XmlElement | undefined => {
			const reference = child(references, name);
			const place = Number((reference && attribute(reference, 'idx')) ?? 0);
			if (!place) return undefined;
			return list[place - 1] ?? (() => { throw new Unlaid('The theme has no such style'); })();
		};
		const [fill, line, effect] = [pick('a:fillRef', fills), pick('a:lnRef', lines), pick('a:effectRef', effects)];
		const list = child(effect, 'a:effectLst');
		const [scene, body] = [child(style, 'dgm:scene3d'), child(style, 'dgm:sp3d')];
		const isFlat = !body || (!body.children.length && !/\s/.test(body.head.trim()));
		const font = child(references, 'a:fontRef');
		const letters = color('dgm:txFillClrLst');
		return {
			fill: fill ? level(inked(fill, color('dgm:fillClrLst'))) : none(),
			line: line ? inked(line, color('dgm:linClrLst')) : element('a:ln', {}, [none()]),
			effects: list ? inked(list, color('dgm:effectClrLst') ?? color('dgm:fillClrLst')) : element('a:effectLst'),
			depth: [plain(scene) ? undefined : renamed(scene, 'a:scene3d'), plain(scene) && isFlat ? undefined : renamed(body, 'a:sp3d')].filter((item) => item !== undefined),
			text: elements(child(style, 'dgm:txPr') ?? style).filter(({ name }) => name === 'a:sp3d').map(cloneElement),
			style: element('dsp:style', {}, ['a:lnRef', 'a:fillRef', 'a:effectRef'].map((name) => element(name, { idx: attribute(child(references, name) ?? references!, 'idx') ?? 0 }, [element('a:scrgbClr', { r: 0, g: 0, b: 0 })]))),
			ink: element('a:fontRef', { idx: (font && attribute(font, 'idx')) ?? 'minor' }, letters ? [letters] : font ? elements(font).map(cloneElement) : []),
		};
	}
}
const plain = (scene: XmlElement | undefined): boolean => {
	const camera = child(scene, 'a:camera');
	const light = child(scene, 'a:lightRig');
	const turned = [camera, light].some((node) => node && elements(node).length);
	return !turned && [undefined, 'orthographicFront'].includes(camera && attribute(camera, 'prst')) && [undefined, 'threePt'].includes(light && attribute(light, 'rig'));
};
function renamed(node: XmlElement | undefined, name: string): XmlElement | undefined {
	return node && { ...cloneElement(node), name, head: node.head.replace(node.name, name) };
}
/** A colour with offsets of its hue in turns, its saturation, its lightness and its opacity. */
function shifted(color: XmlElement, [hue = 0, saturation = 0, lightness = 0, alpha = 0]: readonly number[] = []): XmlElement {
	const offsets = [['a:hueOff', hue * 21600000], ['a:satOff', saturation * 100000], ['a:lumOff', lightness * 100000], ['a:alphaOff', alpha * 100000]] as const;
	const copy = cloneElement(color);
	return { ...copy, empty: false, children: [...copy.children, ...offsets.map(([name, value]) => element(name, { val: Math.round(value) || 0 }))] };
}
