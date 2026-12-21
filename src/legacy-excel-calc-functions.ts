/**
 * Every worksheet function the formula calculator knows. A function belongs
 * here only after its results were compared with Excel's.
 *
 * @module legacy-excel-calc-functions
 */
import type { CalcFunction } from './legacy-excel-calc-engine.js';
import { MATH } from './legacy-excel-calc-math.js';

export const XLS_CALC_FUNCTIONS: ReadonlyMap<string, CalcFunction> = new Map([...MATH]);
