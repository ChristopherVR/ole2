/**
 * Letters and paragraphs of texts in Design Gallery objects.
 *
 * @module pub/design-text
 */

import { lettersOf } from './design-colors.js';
import type { DesignText } from './design-types.js';
import type { PubShape } from './model.js';
import type { PubSession } from './session.js';

/** What the letters of a design are unless it says otherwise. */
export const LETTERS = { bold: false, italic: false, allCaps: false, smallCaps: false, color: { scheme: 0 }, trackingPercent: 100, kerningPoints: 0 } as const;
export const PARAGRAPH = { alignment: 'left', spaceBeforePoints: null, spaceAfterPoints: null, lineSpacing: null, firstLineIndentPoints: null, leftIndentPoints: null, list: null, tabs: null } as const;
const MARGIN = 2.85;
/** Height of a line in letter sizes, and the least size, as Publisher has them for lines it fits once. */
const [LINE, LEAST] = [1.105, 0.4];
const sized = (points: number, scale: number): number => Math.max(1, Math.round(points * scale * 10) / 10);

/** `scale` is how much the object is larger than in the gallery; letters that do not fill their frame keep their size. */
export function dressText(session: PubSession, shape: PubShape, look: DesignText, scale: number): void {
	const { font, align = 'left', margins: [left, top, right, bottom] = [MARGIN, MARGIN, MARGIN, MARGIN], fit = 'bestFit', paragraph, rest, anchor = 'top', vertical = false, once = false } = look;
	const text = shape.text!;
	const points = font.fontSizePoints ?? 10;
	const room = (shape.frame.height - top - bottom) / LINE / points;
	const grown = once ? Math.min(1, Math.max(LEAST, room)) : fit === 'none' ? 1 : scale;
	shape.setMargins({ left, top, right, bottom });
	shape.textFit = fit;
	shape.verticalAlignment = anchor;
	shape.verticalText = vertical;
	text.format({ ...LETTERS, ...lettersOf(session, font), fontSizePoints: sized(points, grown) });
	text.formatParagraphs({ ...PARAGRAPH, alignment: align, ...paragraph });
	const next = text.text.indexOf('\r') + 1;
	if (!rest || !next) return;
	const range = { start: next, end: text.text.length };
	text.format({ ...LETTERS, ...lettersOf(session, rest.font), ...(rest.font.fontSizePoints ? { fontSizePoints: sized(rest.font.fontSizePoints, grown) } : {}) }, range);
	text.formatParagraphs({ ...PARAGRAPH, ...rest.paragraph }, range);
}
