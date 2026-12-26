/**
 * Lines of text in several fonts, for the pictures of cells and shapes.
 *
 * @module object-picture/text-lines
 */

import { textWidth, type TextStyle } from '../chart-picture/emf-canvas.js';
import { fittingLength } from '../chart-picture/fitting.js';
import type { XlsFont } from '../legacy-excel-workbook-types.js';

export type Look = Pick<XlsFont, 'name' | 'size' | 'bold' | 'italic' | 'underline' | 'strike' | 'script'> & { rgb: string };
export interface Piece {
	text: string;
	look: Look;
}
const MAX_LINES = 200;

export const widthOf = (text: string, { size, bold, name, script }: Look): number => textWidth(text, script === 'none' ? size : size * 0.65, bold, name);

/** Lines of a text, split at its own breaks and, with `room`, between words. */
export function linesOf(pieces: readonly Piece[], room: number | undefined): Piece[][] {
	const lines: Piece[][] = [[]];
	let used = 0;
	const next = (): void => {
		lines.push([]);
		used = 0;
	};
	for (const { text, look } of pieces)
		for (const [i, part] of text.split(/\r\n|[\r\n]/).entries()) {
			if (i) next();
			if (room === undefined) {
				lines.at(-1)!.push({ text: part, look });
				continue;
			}
			for (const word of part.match(/\s*[^\s\u2e80-\uffff]+|\s*[\u2e80-\uffff]|\s+$/g) ?? []) {
				let own = word;
				if (used && used + widthOf(own, look) > room) {
					next();
					own = own.trimStart();
				}
				// A word wider than the room is cut.
				while (!used && own.length > 1 && lines.length < MAX_LINES) {
					const count = fittingLength(own.length, (length) => widthOf(own.slice(0, length), look) <= room);
					if (count === own.length) break;
					lines.at(-1)!.push({ text: own.slice(0, count), look });
					own = own.slice(count);
					next();
				}
				lines.at(-1)!.push({ text: own, look });
				used += widthOf(own, look);
			}
			if (lines.length > MAX_LINES) return lines.slice(0, MAX_LINES);
		}
	return lines;
}

export const style = (look: Look, shrink = 1): TextStyle => ({
	size: (look.script === 'none' ? look.size : look.size * 0.65) * shrink,
	bold: look.bold,
	italic: look.italic,
	underline: look.underline !== 'none',
	strikethrough: look.strike,
	face: look.name,
	rgb: look.rgb,
});

/** Pieces of a rich text. */
export function runs(text: string, list: readonly { readonly start: number; readonly font: number }[], look: (font: number | undefined) => Look): Piece[] {
	const cuts = [{ start: 0, font: undefined as number | undefined }, ...list.map(({ start, font }) => ({ start, font }))];
	return cuts.flatMap(({ start, font }, i) => {
		const part = text.slice(start, cuts[i + 1]?.start ?? text.length);
		return part ? [{ text: part, look: look(font) }] : [];
	});
}
