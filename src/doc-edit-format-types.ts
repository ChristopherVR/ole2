/**
 * Formatting changes accepted by the editable DOC model. A property set to
 * `null` removes the direct exception, so the style's value applies again; a
 * property left out is unchanged.
 *
 * @module doc-edit-format-types
 */
import type { DocBorder } from './doc-brc.js';
import type { DocFontNames, DocUnderlineKind } from './doc-char-props.js';
import type { DocAlignment, DocBorders, DocLineSpacing, DocTabStop } from './doc-para-props.js';

/** A border line: `type` is a BrcType such as 1 (single) or 3 (double). */
export type DocBorderInput = Pick<DocBorder, 'type' | 'widthPt'> & Partial<DocBorder>;

/** `pattern` 0 with a `background` is a plain fill. Colours are `RRGGBB` or `auto`. */
export interface DocShadingInput {
	pattern: number;
	foreground?: string | undefined;
	background?: string | undefined;
}

/** Direct character formatting to set. */
export interface DocCharacterFormatChange {
	bold?: boolean | null;
	italic?: boolean | null;
	underline?: DocUnderlineKind | null;
	/** `RRGGBB` or `auto`. */
	underlineColor?: string | null;
	strike?: boolean | null;
	doubleStrike?: boolean | null;
	caps?: boolean | null;
	smallCaps?: boolean | null;
	hidden?: boolean | null;
	outline?: boolean | null;
	shadow?: boolean | null;
	emboss?: boolean | null;
	imprint?: boolean | null;
	verticalAlign?: 'superscript' | 'subscript' | 'baseline' | null;
	/** 1 to 1638 points in half-point steps. */
	sizePt?: number | null;
	/** `RRGGBB` or `auto`. */
	color?: string | null;
	/** A Word highlight name such as `yellow`, or `none`. */
	highlight?: string | null;
	/** One name for Latin text, or a name per script class. Fonts missing from the font table are added. */
	font?: string | DocFontNames | null;
	spacingTwips?: number | null;
	positionPt?: number | null;
	scalePercent?: number | null;
	kerningPt?: number | null;
	/** Character style (istd of an existing character style). */
	styleId?: number | null;
}

/** Direct paragraph formatting to set. */
export interface DocParagraphFormatChange {
	/** Paragraph style (istd of an existing paragraph style). Direct formatting is kept. */
	styleId?: number;
	alignment?: DocAlignment | null;
	indentLeftTwips?: number | null;
	indentRightTwips?: number | null;
	/** Negative values are a hanging indent. */
	firstLineTwips?: number | null;
	spaceBeforeTwips?: number | null;
	spaceAfterTwips?: number | null;
	lineSpacing?: DocLineSpacing | null;
	keepTogether?: boolean | null;
	keepWithNext?: boolean | null;
	pageBreakBefore?: boolean | null;
	widowControl?: boolean | null;
	noLineNumbers?: boolean | null;
	noAutoHyphen?: boolean | null;
	contextualSpacing?: boolean | null;
	bidi?: boolean | null;
	/** 0 to 8 for heading levels, `body` for body text. */
	outlineLevel?: number | 'body' | null;
	/** List instance: 1-based index into the document's list overrides, 0 for no list. */
	ilfo?: number | null;
	/** List level 0 to 8. */
	ilvl?: number | null;
	/** Edges to set; an edge set to `null` loses its direct border. */
	borders?: { [K in keyof DocBorders]?: DocBorderInput | null } | null;
	shading?: DocShadingInput | null;
	/** The complete list of tab stops the paragraph should have. */
	tabs?: readonly DocTabStop[] | null;
}
