/**
 * Formats that some of the later built-in layouts add in extensions of their
 * definition. PowerPoint loses these extensions when it saves a PPT file, and then
 * has the formats only on the shapes and texts that are there already.
 *
 * @module ppt/diagram/extras
 */

import { element, type XmlElement } from '../ooxml/xml.js';

interface Extra {
	/** What the texts of the first level have. */
	readonly text?: 'bold' | 'boldAccent' | 'spaced';
	/** Shapes, by their names, that have a light form of the accent colour. */
	readonly light?: readonly string[];
}
const BARS = ['rectBar', 'chevronArrow'];
const LINE = ['connLine'];
const EXTRAS: Readonly<Record<string, Extra>> = {
	'2024/layout/IconCircleLabelList': { text: 'spaced' },
	'2024/layout/BulletTimeline': { text: 'bold', light: BARS },
	'2024/layout/BulletTimelineInverted': { text: 'bold', light: BARS },
	'2024/layout/AlternatingCircleProcess': { text: 'bold' },
	'2024/layout/MeetTheTeam': { text: 'bold' },
	'2024/layout/MeetTheTeamCard': { text: 'bold' },
	'2024/layout/MeetTheTeamCardVertical': { text: 'bold' },
	'2024/layout/MeetTheTeamOval': { text: 'bold' },
	'2026/layout/NumberedDotsHorizontal': { text: 'bold' },
	'2026/layout/NumberedDotsVertical': { text: 'bold' },
	'2026/layout/SmallDotsHorizontal': { text: 'boldAccent', light: LINE },
	'2026/layout/SmallDotsVertical': { text: 'boldAccent', light: LINE },
	'2026/layout/TextCardSideLineNumbered': { text: 'bold' },
	'2026/layout/TextCardSideLineIcon': { text: 'bold' },
	'2026/layout/TextCardSideLineQuote': { text: 'boldAccent' },
	'2026/layout/TextCardSideLineWideImage': { text: 'bold' },
	'2026/layout/TextCardShortLine': { text: 'bold' },
	'2026/layout/TextCardShortLineNumber': { text: 'bold' },
	'2026/layout/TextCardShortLineQuote': { text: 'boldAccent' },
	'2026/layout/TextCardShortLineWide': { text: 'bold' },
};
const OFFICE = 'urn:microsoft.com/office/officeart/';
/** An id can end in the number of the copy that a file has of the definition. */
const extra = (id: string): Extra | undefined => {
	const name = id.startsWith(OFFICE) ? id.slice(OFFICE.length).replace(/#\d+$/, '') : '';
	return Object.hasOwn(EXTRAS, name) ? EXTRAS[name] : undefined;
};
const accent = (changes: XmlElement[] = []): XmlElement => element('a:schemeClr', { val: 'accent1' }, changes);

/** Paragraph formats of a built-in layout by level. */
export function extraLevels(id: string): Map<number, XmlElement> {
	const text = extra(id)?.text;
	if (!text) return new Map();
	const format = text === 'spaced' ? element('a:lnSpc', {}, [element('a:spcPct', { val: 100000 })]) : element('a:defRPr', { b: 1 }, text === 'boldAccent' ? [element('a:solidFill', {}, [accent()])] : []);
	return new Map([[1, element('a:lvl1pPr', {}, [format])]]);
}
/** Format of a shape of a built-in layout by its name. */
export function extraFormat(id: string, name: string): XmlElement[] {
	if (!extra(id)?.light?.includes(name)) return [];
	const light = (): XmlElement => accent([element('a:tint', { val: 76000 })]);
	return [element('a:gradFill', { rotWithShape: 0 }, [element('a:gsLst', {}, [0, 100000].map((pos) => element('a:gs', { pos }, [light()]))), element('a:lin', { ang: 0, scaled: 0 })])];
}
