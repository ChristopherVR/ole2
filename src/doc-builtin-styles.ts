/**
 * The built-in styles of Word by style identifier ([MS-DOC] 2.9.260 StdfBase,
 * `sti`), with a plain look of this package's own for each. A style that
 * carries its identifier is the one Word uses for notes, links, tables of
 * contents and the like.
 *
 * @module doc-builtin-styles
 */
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import type { DocListLevelFormatChange } from './doc-edit-lists.js';
import type { DocTableStyleChange } from './doc-edit-table-styles.js';
import { decodeTableStyle } from './doc-table-style-codec.js';
import type { TableStyleLists } from './doc-table-style-codec.js';
import { TABLE_STYLE_FAMILIES, TABLE_STYLE_PARTS } from './doc-table-style-data.js';

export interface BuiltInStyle {
	readonly name: string;
	readonly sti: number;
	readonly type: 'paragraph' | 'character' | 'table' | 'list';
	/** Style it is based on. Normal, Default Paragraph Font or Table Normal when left out, none for `null`. */
	readonly basedOn?: string | null;
	/** Style of the paragraph after it. The style itself when left out. */
	readonly next?: string;
	readonly paragraph?: Omit<DocParagraphFormatChange, 'styleId'>;
	readonly character?: DocCharacterFormatChange;
	readonly table?: DocTableStyleChange;
	/** Property lists of a table style as Word writes them. */
	readonly stored?: TableStyleLists;
	/** Levels of a list style. */
	readonly levels?: readonly DocListLevelFormatChange[];
	/** Hidden until it is used, although it has a place in the gallery. */
	readonly hidden?: boolean;
	/** The style numbers its paragraphs with a list of its own, indented by this many steps. */
	readonly list?: { readonly bullets: boolean; readonly step: number };
	/** Place in the style gallery; the others are hidden until they are used. */
	readonly priority?: number;
}

type Rest = Omit<BuiltInStyle, 'name' | 'sti' | 'type'>;

const STEP = 360;
const GREY = '595959', ACCENT = '1F4E79';
const FIXED: DocCharacterFormatChange = { font: 'Courier New', sizePt: 10 };
const line = { type: 1, widthPt: 0.5 };
const tabs = [{ positionTwips: 4680, alignment: 'center', leader: 'none' }, { positionTwips: 9360, alignment: 'right', leader: 'none' }] as const;

const p = (sti: number, name: string, paragraph: Rest['paragraph'] = {}, character: DocCharacterFormatChange = {}, rest: Rest = {}): BuiltInStyle =>
	({ sti, name, type: 'paragraph', paragraph, character, ...rest });
const c = (sti: number, name: string, character: DocCharacterFormatChange = {}, rest: Rest = {}): BuiltInStyle => ({ sti, name, type: 'character', character, ...rest });
const series = (count: number, make: (level: number) => BuiltInStyle) => Array.from({ length: count }, (_, i) => make(i));
/** `List`, `List 2`, …: the first of a series has no number. */
const nth = (name: string, i: number) => (i ? `${name} ${i + 1}` : name);
const toNormal: Rest = { next: 'Normal' };

export const BUILT_IN_STYLES: readonly BuiltInStyle[] = [
	...series(9, (i) => p(10 + i, `Index ${i + 1}`, { indentLeftTwips: 220 * (i + 1), firstLineTwips: -220 }, {}, toNormal)),
	...series(9, (i) => p(19 + i, `TOC ${i + 1}`, { indentLeftTwips: 220 * i, spaceAfterTwips: 100 }, {}, toNormal)),
	p(28, 'Normal Indent', { indentLeftTwips: 720 }),
	p(29, 'Footnote Text', { spaceAfterTwips: 0 }, { sizePt: 10 }),
	p(30, 'Comment Text', {}, { sizePt: 10 }),
	p(31, 'Header', { tabs }),
	p(32, 'Footer', { tabs }),
	p(33, 'Index Heading', {}, { bold: true }, { next: 'Index 1' }),
	p(34, 'Caption', { spaceAfterTwips: 200 }, { italic: true, sizePt: 9, color: ACCENT }, { next: 'Normal', priority: 35 }),
	p(35, 'Table of Figures', { spaceAfterTwips: 0 }, {}, toNormal),
	p(36, 'Envelope Address', { indentLeftTwips: 2880 }, { sizePt: 12 }),
	p(37, 'Envelope Return', {}, { sizePt: 10 }),
	c(38, 'Footnote Reference', { verticalAlign: 'superscript' }),
	c(39, 'Comment Reference', { sizePt: 8 }),
	c(40, 'Line Number'),
	c(41, 'Page Number'),
	c(42, 'Endnote Reference', { verticalAlign: 'superscript' }),
	p(43, 'Endnote Text', { spaceAfterTwips: 0 }, { sizePt: 10 }),
	p(44, 'Table of Authorities', { indentLeftTwips: 220, firstLineTwips: -220 }, {}, toNormal),
	p(45, 'Macro Text', {}, FIXED, { basedOn: null }),
	p(46, 'TOA Heading', { spaceBeforeTwips: 120 }, { bold: true, sizePt: 12 }, toNormal),
	p(47, 'List', { indentLeftTwips: STEP, firstLineTwips: -STEP, contextualSpacing: true }),
	p(48, 'List Bullet', { contextualSpacing: true }, {}, { list: { bullets: true, step: 0 } }),
	p(49, 'List Number', { contextualSpacing: true }, {}, { list: { bullets: false, step: 0 } }),
	...series(4, (i) => p(50 + i, `List ${i + 2}`, { indentLeftTwips: STEP * (i + 2), firstLineTwips: -STEP, contextualSpacing: true })),
	...series(4, (i) => p(54 + i, `List Bullet ${i + 2}`, { contextualSpacing: true }, {}, { list: { bullets: true, step: i + 1 } })),
	...series(4, (i) => p(58 + i, `List Number ${i + 2}`, { contextualSpacing: true }, {}, { list: { bullets: false, step: i + 1 } })),
	p(62, 'Title', { spaceAfterTwips: 80, contextualSpacing: true }, { sizePt: 28 }, { next: 'Normal', priority: 10 }),
	p(63, 'Closing', { indentLeftTwips: 4320 }),
	p(64, 'Signature', { indentLeftTwips: 4320 }),
	p(66, 'Body Text', { spaceAfterTwips: 120 }),
	p(67, 'Body Text Indent', { indentLeftTwips: STEP, spaceAfterTwips: 120 }),
	...series(5, (i) => p(68 + i, nth('List Continue', i), { indentLeftTwips: STEP * (i + 1), spaceAfterTwips: 120, contextualSpacing: true })),
	p(73, 'Message Header', { indentLeftTwips: 1080, firstLineTwips: -1080, borders: { top: line, left: line, bottom: line, right: line }, shading: { pattern: 0, background: 'D9D9D9' } }, { sizePt: 12 }),
	p(74, 'Subtitle', {}, { color: GREY, sizePt: 14 }, { next: 'Normal', priority: 11 }),
	p(75, 'Salutation', {}, {}, toNormal),
	p(76, 'Date', {}, {}, toNormal),
	p(77, 'Body Text First Indent', { firstLineTwips: STEP }, {}, { basedOn: 'Body Text' }),
	p(78, 'Body Text First Indent 2', { firstLineTwips: STEP }, {}, { basedOn: 'Body Text Indent' }),
	p(79, 'Note Heading', {}, {}, toNormal),
	p(80, 'Body Text 2', { spaceAfterTwips: 120, lineSpacing: { value: 480, rule: 'auto' } }),
	p(81, 'Body Text 3', { spaceAfterTwips: 120 }, { sizePt: 8 }),
	p(82, 'Body Text Indent 2', { indentLeftTwips: STEP, spaceAfterTwips: 120, lineSpacing: { value: 480, rule: 'auto' } }),
	p(83, 'Body Text Indent 3', { indentLeftTwips: STEP, spaceAfterTwips: 120 }, { sizePt: 8 }),
	p(84, 'Block Text', { indentLeftTwips: 1152, indentRightTwips: 1152 }, { italic: true, color: ACCENT }),
	c(85, 'Hyperlink', { color: '0563C1', underline: 'single' }),
	c(86, 'FollowedHyperlink', { color: '954F72', underline: 'single' }),
	c(87, 'Strong', { bold: true }, { priority: 22 }),
	c(88, 'Emphasis', { italic: true }, { priority: 20 }),
	p(89, 'Document Map', {}, { font: 'Tahoma', sizePt: 8 }),
	p(90, 'Plain Text', { spaceAfterTwips: 0 }, FIXED),
	p(91, 'E-mail Signature'),
	p(94, 'Normal (Web)', {}, { font: 'Times New Roman', sizePt: 12 }),
	c(95, 'HTML Acronym'),
	p(96, 'HTML Address', { spaceAfterTwips: 0 }, { italic: true }),
	c(97, 'HTML Cite', { italic: true }),
	c(98, 'HTML Code', FIXED),
	c(99, 'HTML Definition', { italic: true }),
	c(100, 'HTML Keyboard', FIXED),
	p(101, 'HTML Preformatted', { spaceAfterTwips: 0 }, FIXED),
	c(102, 'HTML Sample', { font: 'Courier New', sizePt: 12 }),
	c(103, 'HTML Typewriter', FIXED),
	c(104, 'HTML Variable', { italic: true }),
	p(106, 'Comment Subject', {}, { bold: true }, { basedOn: 'Comment Text', next: 'Comment Text' }),
	p(153, 'Balloon Text', { spaceAfterTwips: 0 }, { font: 'Tahoma', sizePt: 8 }),
	{ sti: 154, name: 'Table Grid', type: 'table', priority: 39, table: { borders: { top: line, left: line, bottom: line, right: line, insideH: line, insideV: line } } },
	c(156, 'Placeholder Text', { color: GREY }),
	p(157, 'No Spacing', { spaceAfterTwips: 0, spaceBeforeTwips: 0 }, {}, { priority: 1 }),
	p(178, 'Revision', { spaceAfterTwips: 0 }),
	p(179, 'List Paragraph', { indentLeftTwips: 720, contextualSpacing: true }, {}, { priority: 34 }),
	p(180, 'Quote', { alignment: 'center', spaceBeforeTwips: 160 }, { italic: true, color: GREY }, { next: 'Normal', priority: 29 }),
	p(181, 'Intense Quote', { alignment: 'center', spaceBeforeTwips: 280, spaceAfterTwips: 280, indentLeftTwips: 864, indentRightTwips: 864, borders: { top: line, bottom: line } },
		{ italic: true, color: ACCENT }, { next: 'Normal', priority: 30 }),
	c(260, 'Subtle Emphasis', { italic: true, color: GREY }, { priority: 19 }),
	c(261, 'Intense Emphasis', { italic: true, color: ACCENT }, { priority: 21 }),
	c(262, 'Subtle Reference', { smallCaps: true, color: GREY }, { priority: 31 }),
	c(263, 'Intense Reference', { bold: true, smallCaps: true, color: ACCENT }, { priority: 32 }),
	c(264, 'Book Title', { bold: true, italic: true }, { priority: 33 }),
	p(265, 'Bibliography', {}, {}, toNormal),
	p(266, 'TOC Heading', { outlineLevel: 'body' }, {}, { basedOn: 'Heading 1', next: 'Normal', priority: 39 }),
];

const BY_NAME = new Map(BUILT_IN_STYLES.map((s) => [s.name.toLowerCase(), s]));

type LevelRow = readonly [format: number, text: string, left: number, first: number, right?: 1];
const outline = (sti: number, name: string, rows: readonly LevelRow[], legal = -1): BuiltInStyle => ({
	sti, name, type: 'list', levels: rows.map(([numberFormat, text, indentLeftTwips, firstLineTwips, right], i) => ({
		numberFormat, text, paragraph: { indentLeftTwips, firstLineTwips }, ...(right && { alignment: 'right' as const }), ...(i === legal && { legal: true }),
	})),
});
const FORMATS = [0, 4, 2];
/** The three numbered outlines of Word. */
const LIST_STYLES: readonly BuiltInStyle[] = [
	outline(108, '1 / a / i', Array.from({ length: 9 }, (_, i) => [FORMATS[i % 3]!, i < 3 ? `%${i + 1})` : i < 6 ? `(%${i + 1})` : `%${i + 1}.`, STEP * (i + 1), -STEP])),
	outline(109, '1 / 1.1 / 1.1.1', [[360, 360], [792, 432], [1224, 504], [1728, 648], [2232, 792], [2736, 936], [3240, 1080], [3744, 1224], [4320, 1440]]
		.map(([left, hanging], i) => [0, Array.from({ length: i + 1 }, (_, k) => `%${k + 1}.`).join(''), left!, -hanging!])),
	outline(110, 'Article / Section', [
		[1, 'Article %1.', 0, 0], [22, 'Section %1.%2', 0, 0], [4, '(%3)', 720, -432], [2, '(%4)', 864, -144, 1], [0, '%5)', 1008, -432], [4, '%6)', 1152, -432], [2, '%7)', 1296, -288, 1], [4, '%8.', 1440, -432], [2, '%9.', 1584, -144, 1],
	], 1),
];

const TABLES = new Map(TABLE_STYLE_FAMILIES.flatMap((family) => family.ids.flatMap((sti, variant) =>
	(sti ? [[(variant ? `${family.name} - Accent ${variant}` : family.name).toLowerCase(), { family, sti, variant }] as const] : []))));

/** Names of the built-in table and list styles that are only added on demand. */
export const FURTHER_STYLES: readonly string[] = [...TABLES.values()].map(({ family, variant }) => (variant ? `${family.name} - Accent ${variant}` : family.name)).concat(LIST_STYLES.map((s) => s.name));

/** The built-in style of that name; names compare without case. */
export function builtInStyle(name: string): BuiltInStyle | undefined {
	// Office Open XML and the gallery leave out the dash of the coloured table styles.
	const key = name.toLowerCase().replace(/ (?:- )?accent (\d)$/u, ' - accent $1');
	const own = BY_NAME.get(key) ?? LIST_STYLES.find((s) => s.name.toLowerCase() === key);
	const found = own ? undefined : TABLES.get(key);
	if (!found) return own;
	const { family, sti, variant } = found;
	return {
		sti, name: variant ? `${family.name} - Accent ${variant}` : family.name, type: 'table', priority: family.priority, hidden: !family.shown,
		stored: decodeTableStyle(family, family.ids.length > 1 ? variant : 0, TABLE_STYLE_PARTS),
	};
}
