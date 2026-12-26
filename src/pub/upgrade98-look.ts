/**
 * Fills and colours of a Publisher 98 or 2000 file in the current format.
 *
 * @module pub/upgrade98-look
 */

import type { PptPatternName } from '../ppt/edit/fill-effects.js';
import { colorRef } from '../ppt/edit/shape-colors.js';
import { PROP, setProps } from '../ppt/edit/shape-props.js';
import type { ArtNode } from './escher.js';
import { setFill } from './fill.js';
import type { Pub98Color, Pub98Fill, Pub98Line } from './publisher98-types.js';
import type { PubSession } from './session.js';
import { setTertiary } from './shape-look.js';
import type { PubColor } from './text-format.js';

const FIRST_GRADIENT = 128;
/** Fill type, angle, focus and the four sides of the middle, by the number of the gradient. Publisher takes other numbers for the first one. */
const GRADIENTS: Readonly<Record<number, readonly [number, number, number, ...number[]]>> = {
	128: [6, 0, 100, 0x8000, 0x8000, 0x8000, 0x8000], 129: [5, 0, 100], 130: [5, 0, 100, 0x10000, 0, 0x10000, 0], 131: [5, 0, 100, 0x10000, 0x10000, 0x10000, 0x10000],
	132: [5, 0, 100, 0, 0x10000, 0, 0x10000], 134: [7, 0xff790000, 100], 135: [7, 0xffd30000, 0], 136: [7, 0xff790000, 0], 137: [7, 0xffd30000, 100],
	138: [7, 0, 100], 139: [7, 0, 0], 140: [7, 0xffa60000, 100], 141: [7, 0xffa60000, 0], 142: [7, 0, -50], 143: [7, 0xffa60000, 50], 144: [7, 0xffd30000, -50], 145: [7, 0xff790000, -50], 146: [7, 0xffd30000, 0], 147: [7, 0xff790000, 100],
};
/** The patterns of the old formats as Publisher opens them. It saves several of its own under one old number. */
const PATTERNS: Readonly<Record<number, PptPatternName>> = {
	9: 'smallCheckerBoard', 10: 'smallGrid', 11: 'percent30', 12: 'lightDownwardDiagonal', 13: 'lightUpwardDiagonal', 14: 'lightVertical', 15: 'darkDownwardDiagonal',
	16: 'darkUpwardDiagonal', 17: 'darkVertical', 18: 'lightHorizontal', 19: 'darkHorizontal', 20: 'dottedGrid', 21: 'horizontalBrick', 22: 'diagonalBrick', 23: 'weave',
};

/** The colour that is seen first: Publisher shows other patterns in one colour, the first of them in the one behind it. */
const frontOf = (old: Pub98Fill): Pub98Color | null | undefined => (old.fillColor !== undefined ? old.fillColor : old.pattern === 1 ? old.patternBackColor : old.patternColor);
/** False when a colour is not known. The shape has to be in the drawing already, because patterns are pictures that are shared. */
export function paintFill(session: PubSession, shape: ArtNode, old: Pub98Fill): boolean {
	const { pattern = 0, patternColor, patternBackColor } = old;
	const name = PATTERNS[pattern];
	const gradient = pattern < FIRST_GRADIENT ? undefined : (GRADIENTS[pattern] ?? GRADIENTS[FIRST_GRADIENT]);
	if (old.fillColor === undefined && patternColor && patternBackColor && (gradient || name)) {
		const [color, backColor] = [plain(patternColor), plain(patternBackColor)];
		if (name) {
			setFill(session, shape, { pattern: name, color, backColor });
			return true;
		}
		const [type, angle, focus, ...to] = gradient!;
		const values: [number, number | undefined][] = [
			[PROP.fillType, type], [PROP.fillColor, colorRef(color)], [PROP.fillBackColor, colorRef(backColor)], [PROP.fillAngle, angle || undefined], [PROP.fillFocus, focus],
			...to.map((value, i): [number, number | undefined] => [PROP.fillToLeft + i, value || undefined]), [PROP.fillFlags, 0x100010],
		];
		setProps(shape, new Map(values));
		return true;
	}
	const color = frontOf(old);
	setFill(session, shape, color ? { type: 'solid', color: plain(color) } : { visible: false });
	return color !== undefined;
}
export const plain = ({ scheme, rgb }: Pub98Color): PubColor => (scheme === undefined ? { rgb } : { scheme });
/** Properties that tell which colour is mixed, each before the one that tells how ([MS-ODRAW] 2.3.7.13 and following). */
const MIXED = { fill: 414, back: 418, line: 473, sides: [1369, 1433, 1497, 1561] } as const;
const [TO_BLACK, TO_WHITE] = [0x01f4, 0x02f4];
/** Mixed colours of the scheme change with it when Publisher knows what they are made of. */
export function linkColors(shape: ArtNode, { fill, line, sides }: { fill?: Pub98Fill; line?: Pub98Line | null | undefined; sides?: readonly (Pub98Line | null)[] | undefined }): void {
	const changes = new Map<number, number>();
	const link = (id: number, color: Pub98Color | null | undefined): void => {
		if (!color?.mix) return;
		const { scheme, rgb, amount, toward } = color.mix;
		changes.set(id, colorRef(scheme === undefined ? { rgb } : { scheme }));
		changes.set(id + 2, 0x10000000 | (Math.round(amount * 255) << 16) | (toward === 'black' ? TO_BLACK : TO_WHITE));
	};
	if (fill) {
		link(MIXED.fill, frontOf(fill));
		if (fill.fillColor === undefined) link(MIXED.back, fill.pattern === 1 ? fill.patternColor : fill.patternBackColor);
	}
	link(MIXED.line, line?.color);
	sides?.forEach((side, i) => link(MIXED.sides[i]!, side?.color));
	if (changes.size) setTertiary(shape, changes);
}
