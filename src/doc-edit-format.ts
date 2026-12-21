/**
 * Encode formatting changes as property modifiers ([MS-DOC] 2.6.1, 2.6.2).
 * Opcodes that store the same property in an older or relative form are
 * removed together with the one that is written.
 *
 * @module doc-edit-format
 */
import { applyCharSprm } from './doc-char-props.js';
import type { DocCharProps, DocFontNames } from './doc-char-props.js';
import type { DocBorderInput, DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import { refuse } from './doc-edit-error.js';
import { prl, prl16 } from './doc-edit-prl.js';
import type { PrlEdit } from './doc-edit-prl.js';
import type { DocParaProps, DocTabStop } from './doc-para-props.js';

const invalid = (): never => refuse('invalid-formatting');

export function integer(value: unknown, min: number, max: number): number {
	if (typeof value !== 'number' || !Number.isInteger(value) || value < min || value > max) return invalid();
	return value;
}

export function flag(value: unknown): number {
	if (typeof value !== 'boolean') return invalid();
	return value ? 1 : 0;
}

/** COLORREF bytes for `RRGGBB` or `auto`. */
export function colorRef(value: unknown): number[] {
	if (value === undefined || value === 'auto') return [0, 0, 0, 0xff];
	if (typeof value !== 'string' || !/^[0-9a-f]{6}$/iu.test(value)) return invalid();
	return [0, 2, 4].map((at) => parseInt(value.slice(at, at + 2), 16)).concat(0);
}

/** Operand byte a reader decodes to `value`, found by decoding every candidate. */
function codeOf(opcode: number, key: keyof DocCharProps, value: unknown, max: number): number {
	for (let code = 0; code <= max; code++) {
		const props: DocCharProps = {};
		applyCharSprm(props, { opcode, operand: Uint8Array.of(code) });
		if (props[key] !== undefined && props[key] === value) return code;
	}
	return invalid();
}

const TOGGLES = {
	bold: 0x0835, italic: 0x0836, strike: 0x0837, outline: 0x0838, shadow: 0x0839, smallCaps: 0x083a, caps: 0x083b,
	hidden: 0x083c, doubleStrike: 0x2a53, imprint: 0x0854, emboss: 0x0858,
} as const;

const FONT_SLOTS = { ascii: 0x4a4f, eastAsia: 0x4a50, hAnsi: 0x4a51, cs: 0x4a5e } as const;

/** Lookups the encoder needs from the document. */
export interface CharacterFormatContext {
	/** Font index for a name, adding the font when needed. */
	fontIndex(name: string): number;
	isCharacterStyle(istd: number): boolean;
}

export function characterEdits(change: DocCharacterFormatChange, ctx: CharacterFormatContext): PrlEdit[] {
	if (change === null || typeof change !== 'object') return invalid();
	const out: PrlEdit[] = [];
	const set = (remove: number[], value: unknown, add: () => Uint8Array, front = false) => {
		if (value !== undefined) out.push({ remove, add: value === null ? undefined : add(), front });
	};
	for (const key of Object.keys(change)) {
		if (!(key in TOGGLES) && !OTHER_CHARACTER_KEYS.has(key)) invalid();
	}
	set([0x4a30], change.styleId, () => {
		const istd = integer(change.styleId, 0, 0xffe);
		if (!ctx.isCharacterStyle(istd)) invalid();
		return prl16(0x4a30, istd);
	}, true); // a style must be applied before the exceptions that refine it
	for (const [key, opcode] of Object.entries(TOGGLES) as [keyof typeof TOGGLES, number][])
		set([opcode], change[key], () => prl(opcode, flag(change[key])));
	set([0x2a3e], change.underline, () => prl(0x2a3e, codeOf(0x2a3e, 'underline', change.underline, 0x2b)));
	set([0x6877], change.underlineColor, () => prl(0x6877, ...colorRef(change.underlineColor)));
	set([0x2a48], change.verticalAlign, () => prl(0x2a48, change.verticalAlign === 'baseline' ? 0 : codeOf(0x2a48, 'verticalAlign', change.verticalAlign, 2)));
	set([0x4a43], change.sizePt, () => {
		if (typeof change.sizePt !== 'number') return invalid();
		return prl16(0x4a43, integer(change.sizePt * 2, 2, 3276));
	});
	set([0x6870, 0x2a42], change.color, () => prl(0x6870, ...colorRef(change.color)));
	set([0x2a0c], change.highlight, () => prl(0x2a0c, change.highlight === 'none' ? 0 : codeOf(0x2a0c, 'highlight', change.highlight, 16)));
	set([0x8840], change.spacingTwips, () => prl16(0x8840, integer(change.spacingTwips, -31680, 31680)));
	set([0x4845], change.positionPt, () => {
		if (typeof change.positionPt !== 'number') return invalid();
		return prl16(0x4845, integer(change.positionPt * 2, -3168, 3168));
	});
	set([0x4852], change.scalePercent, () => prl16(0x4852, integer(change.scalePercent, 1, 600)));
	set([0x484b], change.kerningPt, () => {
		if (typeof change.kerningPt !== 'number') return invalid();
		return prl16(0x484b, integer(change.kerningPt * 2, 0, 3276));
	});
	if (change.font === null) out.push({ remove: Object.values(FONT_SLOTS) });
	else if (change.font !== undefined) {
		const names: DocFontNames = typeof change.font === 'string' ? { ascii: change.font, hAnsi: change.font } : change.font;
		if (typeof names !== 'object' || Object.keys(names).some((k) => !(k in FONT_SLOTS))) invalid();
		for (const [slot, opcode] of Object.entries(FONT_SLOTS) as [keyof DocFontNames, number][]) {
			const name = names[slot];
			if (name !== undefined) out.push({ remove: [opcode], add: prl16(opcode, ctx.fontIndex(name)) });
		}
	}
	return out;
}

const OTHER_CHARACTER_KEYS = new Set([
	'styleId', 'underline', 'underlineColor', 'verticalAlign', 'sizePt', 'color', 'highlight', 'spacingTwips', 'positionPt',
	'scalePercent', 'kerningPt', 'font',
]);

/** Brc: colour, width in eighths of a point, line type, distance from text and effects. */
export function borderOperand(b: DocBorderInput): number[] {
	return [
		...colorRef(b.color), integer(Math.round(b.widthPt * 8), 0, 255), integer(b.type, 0, 0xe3),
		integer(b.spacePt ?? 0, 0, 31) | (b.shadow ? 0x20 : 0) | (b.frame ? 0x40 : 0), 0,
	];
}

const PARAGRAPH_FLAGS = {
	keepTogether: 0x2405, keepWithNext: 0x2406, pageBreakBefore: 0x2407, noLineNumbers: 0x240c, noAutoHyphen: 0x242a,
	widowControl: 0x2431, bidi: 0x2441, contextualSpacing: 0x246d,
} as const;

const JUSTIFICATION = ['left', 'center', 'right', 'justify', 'distribute'];

const EDGES = {
	top: [0xc64e, 0x6424], left: [0xc64f, 0x6425], bottom: [0xc650, 0x6426], right: [0xc651, 0x6427],
	between: [0xc652, 0x6428], bar: [0xc653, 0x6629],
} as const;

const OTHER_PARAGRAPH_KEYS = new Set([
	'styleId', 'alignment', 'indentLeftTwips', 'indentRightTwips', 'firstLineTwips', 'spaceBeforeTwips', 'spaceAfterTwips',
	'lineSpacing', 'outlineLevel', 'ilfo', 'ilvl', 'borders', 'shading', 'tabs',
]);

export interface ParagraphFormatContext {
	isParagraphStyle(istd: number): boolean;
	/** Number of list instances in the document. */
	readonly listCount: number;
	/** The paragraph's formatting from its (new) style alone. */
	readonly style: Readonly<DocParaProps>;
}

const TAB_ALIGN = ['left', 'center', 'right', 'decimal', 'bar'];
const TAB_LEADER = ['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'];
const word = (v: number) => [v & 255, (v >> 8) & 255];

/** sprmPChgTabsPapx that turns the style's tab stops into exactly `tabs`. */
function tabEdit(tabs: readonly DocTabStop[], inherited: readonly DocTabStop[]): Uint8Array {
	if (!Array.isArray(tabs) || tabs.length > 64) return invalid();
	const sorted = [...tabs].sort((a, b) => a.positionTwips - b.positionTwips);
	const positions = sorted.map((t) => integer(t.positionTwips, -31680, 31680));
	if (new Set(positions).size !== positions.length) invalid();
	const removed = inherited.map((t) => t.positionTwips).filter((p) => !positions.includes(p)).sort((a, b) => a - b);
	const kinds = sorted.map((t) => {
		const alignment = TAB_ALIGN.indexOf(t.alignment);
		const leader = TAB_LEADER.indexOf(t.leader);
		return alignment < 0 || leader < 0 ? invalid() : alignment | (leader << 3);
	});
	const operand = [removed.length, ...removed.flatMap(word), positions.length, ...positions.flatMap(word), ...kinds];
	if (operand.length > 254) invalid();
	return prl(0xc60d, operand.length, ...operand);
}

export function paragraphEdits(change: DocParagraphFormatChange, ctx: ParagraphFormatContext): PrlEdit[] {
	if (change === null || typeof change !== 'object') return invalid();
	for (const key of Object.keys(change)) {
		if (!(key in PARAGRAPH_FLAGS) && !OTHER_PARAGRAPH_KEYS.has(key)) invalid();
	}
	if (change.styleId !== undefined && !ctx.isParagraphStyle(integer(change.styleId, 0, 0xffe))) invalid();
	const out: PrlEdit[] = [];
	const set = (remove: number[], value: unknown, add: () => Uint8Array | undefined) => {
		if (value !== undefined) out.push({ remove, add: value === null ? undefined : add() });
	};
	for (const [key, opcode] of Object.entries(PARAGRAPH_FLAGS) as [keyof typeof PARAGRAPH_FLAGS, number][])
		set([opcode], change[key], () => prl(opcode, flag(change[key])));
	set([0x2461, 0x2403], change.alignment, () => {
		const code = JUSTIFICATION.indexOf(change.alignment!);
		return code < 0 ? invalid() : prl(0x2461, code);
	});
	// Indents and spacing also have relative (nest) and character-unit forms that would override the twips value.
	set([0x845e, 0x840f, 0x465f, 0x4610, 0x4456], change.indentLeftTwips, () => prl16(0x845e, integer(change.indentLeftTwips, -31680, 31680)));
	set([0x845d, 0x840e, 0x4455], change.indentRightTwips, () => prl16(0x845d, integer(change.indentRightTwips, -31680, 31680)));
	set([0x8460, 0x8411, 0x4457], change.firstLineTwips, () => prl16(0x8460, integer(change.firstLineTwips, -31680, 31680)));
	for (const [value, twips, auto, lines, inherited] of [
		[change.spaceBeforeTwips, 0xa413, 0x245b, 0x4458, ctx.style.spaceBeforeAuto],
		[change.spaceAfterTwips, 0xa414, 0x245c, 0x4459, ctx.style.spaceAfterAuto],
	] as const) {
		set([twips, auto, lines], value, () => {
			const spacing = prl16(twips, integer(value, 0, 31680));
			return inherited ? Uint8Array.from([...spacing, ...prl(auto, 0)]) : spacing;
		});
	}
	set([0x6412], change.lineSpacing, () => {
		const { value, rule } = change.lineSpacing!;
		if (rule === 'auto') return prl(0x6412, ...word(integer(value, 1, 31680)), 1, 0);
		if (rule !== 'exact' && rule !== 'atLeast') return invalid();
		return prl(0x6412, ...word(integer(value, 1, 31680) * (rule === 'exact' ? -1 : 1)), 0, 0);
	});
	set([0x2640], change.outlineLevel, () => prl(0x2640, change.outlineLevel === 'body' ? 9 : integer(change.outlineLevel, 0, 8)));
	set([0x460b], change.ilfo, () => prl16(0x460b, integer(change.ilfo, 0, ctx.listCount)));
	set([0x260a], change.ilvl, () => prl(0x260a, integer(change.ilvl, 0, 8)));
	set([0xc60d, 0xc615], change.tabs, () => tabEdit(change.tabs!, ctx.style.tabs ?? []));
	set([0xc64d, 0x442d], change.shading, () => {
		const s = change.shading!;
		return prl(0xc64d, 10, ...colorRef(s.foreground), ...colorRef(s.background), ...word(integer(s.pattern, 0, 62)));
	});
	if (change.borders === null) out.push({ remove: Object.values(EDGES).flat() });
	else if (change.borders !== undefined) {
		if (typeof change.borders !== 'object' || Object.keys(change.borders).some((k) => !(k in EDGES))) invalid();
		for (const [edge, opcodes] of Object.entries(EDGES) as [keyof typeof EDGES, readonly [number, number]][]) {
			const b = change.borders[edge];
			set([...opcodes], b, () => prl(opcodes[0], 8, ...borderOperand(b!)));
		}
	}
	return out;
}
