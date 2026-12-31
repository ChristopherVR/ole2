/**
 * Sine and cosine with the reduction of angles that Excel uses.
 *
 * @module legacy-excel-calc-angles
 */
import { E } from './legacy-excel-calc-values.js';

/**
 * Excel reduces angles with a slightly longer pi than a double holds, which
 * shows where the result is close to zero. The parts multiply without rounding.
 */
const QUARTER = [1.5707963109016418, 1.5893254712295857e-8, 6.1257422745431e-17] as const;
function reduce(x: number): { rest: number; quadrant: number } {
	if (Math.abs(x) >= 2 ** 27) throw E.NUM;
	const count = Math.abs(x) <= Math.PI / 4 ? 0 : Math.round(x / (Math.PI / 2));
	const rest = x - count * QUARTER[0] - count * QUARTER[1] - count * QUARTER[2];
	return { rest, quadrant: ((count % 4) + 4) % 4 };
}
export function sin(x: number): number {
	const { rest, quadrant } = reduce(x);
	const value = quadrant % 2 ? Math.cos(rest) : Math.sin(rest);
	return quadrant > 1 ? -value : value;
}
export function cos(x: number): number {
	const { rest, quadrant } = reduce(x);
	const value = quadrant % 2 ? Math.sin(rest) : Math.cos(rest);
	return quadrant === 1 || quadrant === 2 ? -value : value;
}

/** How much longer Excel's quarter turn is than the true one. */
const LONGER = 2.508278806334e-20;
function turns(x: number): number {
	return Math.abs(x) <= Math.PI / 4 ? 0 : Math.round(x / (Math.PI / 2));
}
/** Sine and cosine for the parts of complex numbers: the same longer pi, taken off the exact result. */
export const partSin = (x: number): number => Math.sin(x) - turns(x) * LONGER * Math.cos(x);
export const partCos = (x: number): number => Math.cos(x) + turns(x) * LONGER * Math.sin(x);
