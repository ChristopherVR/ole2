/**
 * Border art of the gallery that is nothing but lines: bands and dashes along the
 * edge. It is drawn here, under the names that Publisher has for it. Art with
 * pictures belongs to Microsoft and is not in this library.
 *
 * @module pub/design-line-art
 */

import { boxesPicture } from './border-picture.js';
import type { PubSession } from './session.js';
import { addBorderArt, borderArtNames, type PubBorderArtPictures } from './shape-effects.js';

type Band = readonly [outer: number, inner: number];
interface Lines {
	/** Lines along the edge, in hundredths of the width from the outside. */
	readonly bands: readonly Band[];
	/** Start and end of the dash in a side, which is `DASH` long. */
	readonly dash?: readonly [number, number];
}
const ART = {
	'Basic...Wide Inline': { bands: [[0, 1], [40, 100]] },
	'Basic...Wide Outline': { bands: [[0, 60], [99, 100]] },
	'Basic...Black Dashes': { bands: [[3, 52]], dash: [48, 192] },
} as const satisfies Readonly<Record<string, Lines>>;
export type LineArt = keyof typeof ART;
const WIDTH = 100;
const DASH = 240;

type Box = readonly [left: number, top: number, right: number, bottom: number];
/** Boxes of the upper side or the upper left corner, turned for another one. */
const turned = (boxes: readonly Box[], width: number, height: number, quarters: number): readonly Box[] =>
	quarters ? turned(boxes.map(([left, top, right, bottom]) => [height - bottom, left, height - top, right]), height, width, quarters - 1) : boxes;
function picturesOf({ bands, dash = [0, DASH] }: Lines): PubBorderArtPictures {
	const corner = bands.flatMap(([outer, inner]): Box[] => [[outer, outer, WIDTH, inner], [outer, outer, inner, WIDTH]]);
	const side = bands.map(([outer, inner]): Box => [dash[0], outer, dash[1], inner]);
	const cornerAt = (quarters: number): Uint8Array => boxesPicture(WIDTH, WIDTH, turned(corner, WIDTH, WIDTH, quarters));
	const sideAt = (quarters: number): Uint8Array => boxesPicture(quarters % 2 ? WIDTH : DASH, quarters % 2 ? DASH : WIDTH, turned(side, DASH, WIDTH, quarters));
	return { topLeft: cornerAt(0), top: sideAt(0), topRight: cornerAt(1), right: sideAt(1), bottomRight: cornerAt(2), bottom: sideAt(2), bottomLeft: cornerAt(3), left: sideAt(3) };
}
/** Have the art in the publication, unless it already is. */
export function ensureLineArt(session: PubSession, name: LineArt): void {
	if (!borderArtNames(session).includes(name)) addBorderArt(session, name, picturesOf(ART[name]));
}
