/**
 * What a workbook loses when it is written in an older format.
 *
 * @module legacy-excel-biff5-losses
 */

export interface XlsBiff5Loss {
	/** What is gone or changed, such as `hyperlinks` or `merged cells`. */
	part: string;
	/** How many of them. */
	count: number;
	/** Zero-based position of the sheet, when the part belongs to one. */
	sheet?: number;
}

/** Colours that the 56 of the palette only come near to. */
export const LOST_COLORS = 'colours outside the palette and gradients';

export class Biff5Losses {
	readonly #counts = new Map<string, XlsBiff5Loss>();

	add(part: string, count = 1, sheet?: number): void {
		const key = `${sheet ?? ''} ${part}`;
		const known = this.#counts.get(key);
		if (known) known.count += count;
		else this.#counts.set(key, { part, count, ...(sheet === undefined ? {} : { sheet }) });
	}

	/** Parts of the workbook first, then those of its sheets. */
	list(): XlsBiff5Loss[] {
		return [...this.#counts.values()].sort((a, b) => (a.sheet ?? -1) - (b.sheet ?? -1));
	}
}
