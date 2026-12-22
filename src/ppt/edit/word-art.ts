/**
 * WordArt: text drawn as the geometry of a shape ([MS-ODRAW] 2.3.22). The
 * shape type chooses the outline that the letters follow.
 *
 * @module ppt/edit/word-art
 */

import type { PptNode } from './record-node.js';
import { getProp, getTextProp, PROP, setProps, setTextProp } from './shape-props.js';
import { FSP, fspOf, shapeFlags, type Rect } from './shape-tree.js';
import { insertShape } from './shape-insert.js';
import type { EditSession } from './session.js';
import { refuse } from './text-body.js';

const TEXT = { text: 192, align: 194, size: 195, spacing: 196, font: 197, flags: 255 } as const;
const BOLD = 0x20;
const ITALIC = 0x10;
const STRETCH = 0x400;
const PRESENT = 0x4000;
const FIRST = 136;
const STYLES = (
	'plain stop triangle triangleInverted chevron chevronInverted ringInside ringOutside archUpCurve archDownCurve circleCurve buttonCurve ' +
	'archUpPour archDownPour circlePour buttonPour curveUp curveDown cascadeUp cascadeDown wave1 wave2 wave3 wave4 inflate deflate ' +
	'inflateBottom deflateBottom inflateTop deflateTop deflateInflate deflateInflateDeflate fadeRight fadeLeft fadeUp fadeDown slantUp slantDown canUp canDown'
).split(' ');
/** Outlines that WordArt can follow, for `slide.addWordArt`. */
export const pptWordArtStyles = (): string[] => [...STYLES];
const ALIGNMENTS = ['stretch', 'center', 'left', 'right', 'letterJustify', 'wordJustify'] as const;
export type PptWordArtAlignment = (typeof ALIGNMENTS)[number];

export interface PptWordArt {
	readonly text: string;
	/** Outline, one of `pptWordArtStyles()`; undefined for the obsolete text shapes. */
	readonly style?: string;
	readonly fontName?: string;
	/** Points. Most outlines stretch the letters to the frame, so it mainly sets proportions. */
	readonly fontSize: number;
	readonly bold: boolean;
	readonly italic: boolean;
	readonly alignment: PptWordArtAlignment;
	/** Distance between letters as a multiple of the usual one. */
	readonly spacing: number;
}
export type PptWordArtChange = { readonly [K in keyof PptWordArt]?: PptWordArt[K] };

export const isWordArt = (shape: PptNode): boolean => {
	const type = fspOf(shape).instance;
	return !(shapeFlags(shape) & FSP.group) && ((type >= FIRST && type < FIRST + STYLES.length) || (type >= 24 && type <= 31)) && getTextProp(shape, TEXT.text) !== undefined;
};
export function readWordArt(shape: PptNode): PptWordArt | undefined {
	if (!isWordArt(shape)) return undefined;
	const style = STYLES[fspOf(shape).instance - FIRST];
	const fontName = getTextProp(shape, TEXT.font);
	const flags = getProp(shape, TEXT.flags) ?? 0;
	const on = (bit: number): boolean => ((flags >>> 16) & flags & bit) !== 0;
	return Object.freeze({
		// PowerPoint ends the last paragraph as well.
		text: getTextProp(shape, TEXT.text)!.replace(/\r\n?|\n/g, '\r').replace(/\r$/, ''),
		...(style ? { style } : {}),
		...(fontName ? { fontName } : {}),
		fontSize: (getProp(shape, TEXT.size) ?? 36 * 65536) / 65536,
		bold: on(BOLD),
		italic: on(ITALIC),
		alignment: ALIGNMENTS[getProp(shape, TEXT.align) ?? 1] ?? 'center',
		spacing: (getProp(shape, TEXT.spacing) ?? 65536) / 65536,
	});
}
export function writeWordArt(shape: PptNode, change: PptWordArtChange): void {
	const { text, style, fontName, fontSize, bold, italic, alignment, spacing } = change;
	const props = new Map<number, number | undefined>();
	if (style !== undefined) {
		const index = STYLES.indexOf(style);
		if (index < 0) refuse('Unknown WordArt style');
		const fsp = fspOf(shape);
		// Adjustments belong to the old outline.
		if (fsp.instance !== FIRST + index) for (let i = 0; i < 10; i++) props.set(PROP.adjustment + i, undefined);
		fsp.instance = FIRST + index;
	}
	if (fontSize !== undefined) {
		if (!Number.isFinite(fontSize) || fontSize < 1 || fontSize > 4000) refuse('WordArt font size must be between 1 and 4000 points');
		props.set(TEXT.size, Math.round(fontSize * 65536));
	}
	if (spacing !== undefined) {
		if (!Number.isFinite(spacing) || spacing < 0 || spacing > 5) refuse('WordArt spacing must be between 0 and 5');
		props.set(TEXT.spacing, Math.round(spacing * 65536));
	}
	if (alignment !== undefined) {
		const index = ALIGNMENTS.indexOf(alignment);
		if (index < 0) refuse('Unknown WordArt alignment');
		props.set(TEXT.align, index);
	}
	let flags = getProp(shape, TEXT.flags) ?? 0;
	for (const [bit, value] of [[BOLD, bold], [ITALIC, italic]] as const) {
		if (value === undefined) continue;
		if (typeof value !== 'boolean') refuse('Bold and italic must be true or false');
		flags = (value ? flags | bit : flags & ~bit) | (bit << 16);
	}
	if (flags !== getProp(shape, TEXT.flags)) props.set(TEXT.flags, flags);
	setProps(shape, props);
	if (text !== undefined) {
		if (typeof text !== 'string' || !text || text.length > 8000 || /[\0-\x08\x0b\x0c\x0e-\x1f]/.test(text)) refuse('WordArt needs text without control characters');
		setTextProp(shape, TEXT.text, text.replace(/\r\n?|\n/g, '\r\n'));
	}
	if (fontName !== undefined) {
		if (typeof fontName !== 'string' || !fontName || fontName.length > 31 || /[\0-\x1f]/.test(fontName)) refuse('Font names have 1 to 31 characters');
		setTextProp(shape, TEXT.font, fontName);
	}
}
export function addWordArt(session: EditSession, sheetId: number, bounds: Rect, change: PptWordArtChange, name: string | undefined): { id: number; shape: PptNode } {
	const result = insertShape(session, sheetId, {
		type: FIRST,
		bounds,
		name: name ?? 'WordArt ',
		props: [
			[TEXT.flags, (((PRESENT | STRETCH) << 16) | PRESENT | STRETCH) >>> 0],
			[PROP.fillColor, 0x08000004],
			[PROP.fillFlags, 0x100010],
			[PROP.lineColor, 0x08000001],
			[PROP.lineWidth, 9525],
			[PROP.lineFlags, 0x80008],
		],
	});
	writeWordArt(result.shape, { fontName: 'Arial', fontSize: 36, ...change, text: change.text ?? refuse('WordArt needs text without control characters') });
	return result;
}
