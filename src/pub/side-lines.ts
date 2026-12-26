/**
 * Rectangles and text boxes whose sides have lines of their own. Each side has
 * a group of properties in the third table, and the common line is off
 * ([MS-ODRAW] 2.3.9 to 2.3.13).
 *
 * @module pub/side-lines
 */

import { colorRef } from '../ppt/edit/shape-colors.js';
import { PROP } from '../ppt/edit/shape-props.js';
import type { ArtNode } from './escher.js';
import { refusePub } from './refusal.js';
import { checkChange, colorOf, EMU, flagOf, isNumber, points, propOf, setPrimary, setTertiary, withFlags, type Changes } from './shape-look.js';
import type { PptColor } from '../ppt/edit/text-format.js';

/** First property of each side: its colour. */
const SIDES = { left: 1344, top: 1408, right: 1472, bottom: 1536 } as const;
export type PubSide = keyof typeof SIDES;
export const PUB_SIDES = Object.keys(SIDES) as readonly PubSide[];
const WIDTH = 11;
const FLAGS = 63;
const SHOWN = 8;
const STATED = 0x480040;
const LINE_ON = 8;
const TEXT_COLOR = 0x08000000;
/** Width of a line that states none. */
const DEFAULT_WIDTH = 9525;
const MAX_WIDTH = 1584;

export interface PubSideLine {
	readonly widthPoints: number;
	readonly color?: PptColor;
}
/** A line for every side; `null` stands for a side without one. */
export type PubSideLines = Readonly<Record<PubSide, PubSideLine | null>>;

const stated = (shape: ArtNode, side: PubSide): boolean => propOf(shape, SIDES[side] + FLAGS, 0) >>> 16 !== 0;
/** Undefined for a shape that has one line around it, or none. */
export function readSideLines(shape: ArtNode, scheme: readonly string[]): PubSideLines | undefined {
	if (flagOf(shape, PROP.lineFlags, LINE_ON, true) || !PUB_SIDES.some((side) => stated(shape, side))) return undefined;
	const line = (side: PubSide): PubSideLine | null => {
		const first = SIDES[side];
		const width = propOf(shape, first + WIDTH, DEFAULT_WIDTH);
		if (!flagOf(shape, first + FLAGS, SHOWN) || !width) return null;
		return Object.freeze({ widthPoints: points(width), ...colorOf(shape, first, '000000', scheme) });
	};
	return Object.freeze({ left: line('left'), top: line('top'), right: line('right'), bottom: line('bottom') });
}
/** Give the sides their own lines, or go back to one line with `null`. */
export function writeSideLines(shape: ArtNode, lines: PubSideLines | null): void {
	const changes: Changes = new Map();
	if (lines === null) {
		for (const side of PUB_SIDES) for (const part of [WIDTH, FLAGS]) changes.set(SIDES[side] + part, undefined);
		return setTertiary(shape, changes);
	}
	checkChange(lines, PUB_SIDES, 'Lines of the sides');
	for (const side of PUB_SIDES) {
		const line = lines[side] ?? null;
		if (line !== null) checkChange(line, ['widthPoints', 'color'], 'A line');
		if (line && !isNumber(line.widthPoints, 0, MAX_WIDTH)) refusePub(`The width of a line must be 0 to ${MAX_WIDTH} points`);
		const first = SIDES[side];
		changes.set(first, line?.color ? colorRef(line.color) : TEXT_COLOR);
		changes.set(first + WIDTH, line ? Math.round(line.widthPoints * EMU) : 0);
		changes.set(first + FLAGS, STATED | (line?.widthPoints ? SHOWN : 0));
	}
	setTertiary(shape, changes);
	setPrimary(shape, new Map([[PROP.lineFlags, withFlags(shape, 'first', PROP.lineFlags, LINE_ON, 0)]]));
}
