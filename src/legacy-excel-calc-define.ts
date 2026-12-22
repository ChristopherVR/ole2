/**
 * Registration of worksheet functions for the formula calculator.
 *
 * @module legacy-excel-calc-define
 */
import type { CalcContext, CalcFunction } from './legacy-excel-calc-engine.js';
import type { Operand } from './legacy-excel-calc-values.js';

/** Arguments arrive converted as the parameter types say, so their types vary by function. */
// biome-ignore lint/suspicious/noExplicitAny: see above.
export type FunctionBody = (context: CalcContext, ...args: any[]) => Operand;
export type FunctionTable = Map<string, CalcFunction>;

/**
 * Adds functions to a table. `names` holds alternatives separated by spaces.
 * `types` has one letter per parameter (see `CalcFunction`), `?` after optional
 * ones and `*` when the last one repeats.
 */
export function definer(table: FunctionTable): (names: string, types: string, run: FunctionBody) => void {
	return (names, types, run) => {
		const letters = types.replace(/[?*]/g, '');
		const repeats = types.endsWith('*');
		const min = (types.match(/[a-zA-Z](?!\?)/g) ?? []).length;
		for (const name of names.split(' '))
			table.set(name, { min, max: repeats ? 255 : letters.length, types: letters, run });
	};
}
