/**
 * Text and text formatting of DrawingML (ECMA-376 part 1, 21.1.2) in OOXML copies.
 *
 * @module ppt/ooxml/text-xml
 */

import { refuse } from '../edit/text-body.js';
import type { PptAlignment, PptBulletChange, PptCharacterChange, PptParagraphChange, PptSpacing } from '../edit/text-format.js';
import { colorXml, solidXml } from './drawing-xml.js';
import { child, childrenNamed, cloneElement, element, elements, isElement, placeChild, removeChildren, setAttribute, textOf, escapeXml, type XmlElement } from './xml.js';

const RUN_ORDER = ['a:ln', 'a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill', 'a:effectLst', 'a:effectDag', 'a:highlight', 'a:uLnTx', 'a:uLn', 'a:uFillTx', 'a:uFill', 'a:latin', 'a:ea', 'a:cs', 'a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst'];
const RUN_FILLS = RUN_ORDER.slice(1, 7);
const BULLET_COLOR = ['a:buClrTx', 'a:buClr'];
const BULLET_SIZE = ['a:buSzTx', 'a:buSzPct', 'a:buSzPts'];
const BULLET_FONT = ['a:buFontTx', 'a:buFont'];
const BULLET_KIND = ['a:buNone', 'a:buAutoNum', 'a:buChar', 'a:buBlip'];
const PARAGRAPH_ORDER = ['a:lnSpc', 'a:spcBef', 'a:spcAft', ...BULLET_COLOR, ...BULLET_SIZE, ...BULLET_FONT, ...BULLET_KIND, 'a:tabLst', 'a:defRPr', 'a:extLst'];
const ALIGNMENTS: Readonly<Record<PptAlignment, string>> = { left: 'l', center: 'ctr', right: 'r', justify: 'just', distributed: 'dist', thaiDistributed: 'thaiDist', justifyLow: 'justLow' };

/** Paragraphs end with a carriage return and line breaks are vertical tabs, as in the binary text. */
export const readTextXml = (body: XmlElement): string =>
	childrenNamed(body, 'a:p')
		.map((paragraph) => elements(paragraph).map((item) => (item.name === 'a:br' ? '\v' : item.name === 'a:r' || item.name === 'a:fld' ? childrenNamed(item, 'a:t').map(textOf).join('') : '')).join(''))
		.join('\r');

/** Replace the text. A paragraph keeps its format, and takes that of its first characters. */
export function writeTextXml(body: XmlElement, text: string): void {
	const old = childrenNamed(body, 'a:p');
	if (!old.length) refuse('OOXML copy has no paragraph');
	if (/[\0-\x08\x0c\x0e-\x1f\ufffe\uffff]/.test(text)) refuse('OOXML copy cannot hold control characters');
	const paragraphs = text.split('\r').map((line, index) => {
		const source = old[Math.min(index, old.length - 1)]!;
		const first = elements(source).find((item) => ['a:r', 'a:fld', 'a:br'].includes(item.name));
		const end = child(source, 'a:endParaRPr');
		const properties = child(first, 'a:rPr') ?? end;
		const format = (name: string): XmlElement[] => {
			if (!properties) return [];
			const next = { ...cloneElement(properties), name };
			next.head = name + properties.head.slice(properties.name.length);
			removeChildren(next, ['a:hlinkClick', 'a:hlinkMouseOver']);
			return [next];
		};
		const runs = line.split('\v').flatMap((part, i) => [
			...(i ? [element('a:br', {}, format('a:rPr'))] : []),
			...(part ? [element('a:r', {}, [...format('a:rPr'), element('a:t', {}, [escapeXml(part)])])] : []),
		]);
		const settings = child(source, 'a:pPr');
		return { ...source, empty: false, children: [...(settings ? [cloneElement(settings)] : []), ...runs, ...(end ? [cloneElement(end)] : runs.length ? [] : format('a:endParaRPr'))] };
	});
	const at = body.children.indexOf(old[0]!);
	body.children = body.children.filter((item) => !isElement(item) || item.name !== 'a:p');
	body.children.splice(at, 0, ...paragraphs);
}

/** Put an element in the place of any of its alternatives; undefined only removes them. */
function choose(owner: XmlElement, alternatives: readonly string[], next: XmlElement | undefined, order: readonly string[]): void {
	removeChildren(owner, alternatives);
	if (next) placeChild(owner, next, order);
}
const flag = (value: boolean | null): number | undefined => (value === null ? undefined : value ? 1 : 0);

/** Apply a character change to a:rPr or a:defRPr. */
export function writeCharacterXml(owner: XmlElement, change: PptCharacterChange): void {
	if (change.shadow || change.emboss) refuse('An OOXML copy cannot take the shadow or relief of old text');
	if (change.bold !== undefined) setAttribute(owner, 'b', flag(change.bold));
	if (change.italic !== undefined) setAttribute(owner, 'i', flag(change.italic));
	if (change.underline !== undefined) setAttribute(owner, 'u', change.underline === null ? undefined : change.underline ? 'sng' : 'none');
	if (change.fontSizePoints !== undefined) setAttribute(owner, 'sz', change.fontSizePoints === null ? undefined : Math.round(change.fontSizePoints * 100));
	if (change.baselinePercent !== undefined) setAttribute(owner, 'baseline', change.baselinePercent === null ? undefined : change.baselinePercent * 1000);
	if (change.color !== undefined) choose(owner, RUN_FILLS, change.color ? solidXml(change.color) : undefined, RUN_ORDER);
	for (const [name, font] of [['a:latin', change.fontName], ['a:ea', change.eastAsianFontName], ['a:sym', change.symbolFontName]] as const)
		if (font !== undefined) choose(owner, [name], font === null ? undefined : element(name, { typeface: font }), RUN_ORDER);
}
const spacing = (name: string, value: PptSpacing): XmlElement =>
	element(name, {}, ['percent' in value ? element('a:spcPct', { val: Math.round(value.percent * 1000) }) : element('a:spcPts', { val: Math.round(value.points * 100) })]);

function writeBullet(owner: XmlElement, change: PptBulletChange | null): void {
	const { visible, character, fontName, size, color, numbering } = change ?? { visible: null, character: null, fontName: null, size: null, color: null };
	if (numbering) refuse('An OOXML copy cannot take automatic numbering');
	if (color !== undefined) choose(owner, BULLET_COLOR, color ? element('a:buClr', {}, [colorXml(color)]) : undefined, PARAGRAPH_ORDER);
	if (size !== undefined)
		choose(owner, BULLET_SIZE, size ? ('percent' in size ? element('a:buSzPct', { val: Math.round(size.percent * 1000) }) : element('a:buSzPts', { val: Math.round(size.points * 100) })) : undefined, PARAGRAPH_ORDER);
	if (fontName !== undefined) choose(owner, BULLET_FONT, fontName ? element('a:buFont', { typeface: fontName }) : undefined, PARAGRAPH_ORDER);
	if (visible === false) choose(owner, BULLET_KIND, element('a:buNone'), PARAGRAPH_ORDER);
	else if (character) choose(owner, BULLET_KIND, element('a:buChar', { char: character }), PARAGRAPH_ORDER);
	else if (visible === null || character === null) choose(owner, BULLET_KIND, undefined, PARAGRAPH_ORDER);
	// Without a character of its own it is the inherited one that shows again.
	else if (visible) removeChildren(owner, ['a:buNone']);
}
/** Apply a paragraph change to a:pPr or a:lvlNpPr. */
export function writeParagraphXml(owner: XmlElement, change: PptParagraphChange): void {
	const { level, alignment, bullet, lineSpacing, spaceBefore, spaceAfter, leftMarginPoints, firstLinePoints } = change;
	if (level !== undefined) setAttribute(owner, 'lvl', level || undefined);
	if (alignment !== undefined) setAttribute(owner, 'algn', alignment === null ? undefined : ALIGNMENTS[alignment]);
	for (const [name, value] of [['a:lnSpc', lineSpacing], ['a:spcBef', spaceBefore], ['a:spcAft', spaceAfter]] as const)
		if (value !== undefined) choose(owner, [name], value ? spacing(name, value) : undefined, PARAGRAPH_ORDER);
	if (bullet !== undefined) writeBullet(owner, bullet);
	if (leftMarginPoints !== undefined || firstLinePoints !== undefined) writeIndents(owner, leftMarginPoints, firstLinePoints);
}
/** The first line is stated relative to the left margin here, and absolutely in the binary format. */
function writeIndents(owner: XmlElement, left: number | null | undefined, first: number | null | undefined): void {
	const stored = (name: string): number => Number(/^-?\d+$/.exec(new RegExp(`\\s${name}="([^"]*)"`).exec(owner.head)?.[1] ?? '')?.[0] ?? 0);
	const margin = left === undefined ? stored('marL') : (left ?? 0) * 12700;
	const start = first === undefined ? stored('marL') + stored('indent') : (first ?? 0) * 12700;
	if (left === null) setAttribute(owner, 'marL', undefined);
	else setAttribute(owner, 'marL', Math.round(margin));
	setAttribute(owner, 'indent', first === null ? undefined : Math.round(start - margin));
}
