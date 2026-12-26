/**
 * How much of a text fits.
 *
 * @module chart-picture/fitting
 */

/**
 * Most characters, from 1 to `length`, for which `fits` holds; 1 when even one
 * does not fit. When some number fits, all smaller ones have to fit too. Tries
 * few and short pieces, because a cell can hold a word of 32,767 characters.
 */
export function fittingLength(length: number, fits: (count: number) => boolean): number {
	let good = Math.min(1, length);
	let bad = 2;
	while (bad <= length && fits(bad)) {
		good = bad;
		bad *= 2;
	}
	if (bad > length) {
		if (good === length || fits(length)) return length;
		bad = length;
	}
	while (bad - good > 1) {
		const middle = (good + bad) >> 1;
		if (fits(middle)) good = middle;
		else bad = middle;
	}
	return good;
}
