/** What the results of some formulas depend on outside the drawing: the settings of the system and
 * the measuring of text. */
import type { VsdCharacterFormat, VsdParagraphFormat, VsdTextRun } from './vsd-format.js';

/** Formats of the system, written like ShapeSheet pictures: `yyyy-MM-dd`, `h:mm:ss tt`. */
export interface VsdFormulaLocale {
	readonly shortDate: string;
	readonly longDate: string;
	/** Time with seconds, as in the long format of Windows. */
	readonly time: string;
	/** What stands between the parts of a date; `/` when it is left out. */
	readonly dateSeparator?: string;
	/** Currency of the system. Amounts are written as in US English, `$1,234.50` and `($1,234.50)`. */
	readonly currency?: { readonly code: string; readonly symbol: string };
}

export interface VsdTextMeasureRequest {
	readonly text: string;
	readonly characterRuns: readonly VsdTextRun<VsdCharacterFormat>[];
	readonly paragraphRuns: readonly VsdTextRun<VsdParagraphFormat>[];
	/** Inches that a line may take; undefined for text that wraps only at its own line ends. */
	readonly width: number | undefined;
	/** Set for text whose lines run down. The sizes asked for are along and across a line all the same. */
	readonly vertical?: true;
}

/** Width of the longest line and height of all lines in inches, without the margins of the block. */
export type VsdTextMeasure = (request: VsdTextMeasureRequest) => { readonly width: number; readonly height: number };

export interface VsdFormulaSettings {
	readonly locale?: VsdFormulaLocale;
	readonly measureText?: VsdTextMeasure;
}

let current: VsdFormulaSettings = {};

/** Settings of the edit that is running. */
export const vsdFormulaSettings = (): VsdFormulaSettings => current;

export function withVsdFormulaSettings<T>(settings: VsdFormulaSettings, run: () => T): T {
	const outer = current;
	current = settings;
	try {
		return run();
	} finally {
		current = outer;
	}
}
