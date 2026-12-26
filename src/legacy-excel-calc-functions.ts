/**
 * Every worksheet function the formula calculator knows. A function belongs
 * here only after its results were compared with Excel's.
 *
 * @module legacy-excel-calc-functions
 */
import type { CalcFunction } from './legacy-excel-calc-engine.js';
import { BESSEL } from './legacy-excel-calc-bessel.js';
import { DATABASE } from './legacy-excel-calc-database.js';
import { DATES } from './legacy-excel-calc-date-functions.js';
import { DYNAMIC } from './legacy-excel-calc-dynamic.js';
import { ENGINEERING } from './legacy-excel-calc-engineering.js';
import { FINANCE } from './legacy-excel-calc-finance.js';
import { LOOKUP } from './legacy-excel-calc-lookup.js';
import { MATH } from './legacy-excel-calc-math.js';
import { SMOOTHING } from './legacy-excel-calc-ets.js';
import { CELLS } from './legacy-excel-calc-cell.js';
import { OUTSIDE } from './legacy-excel-calc-outside.js';
import { STATS } from './legacy-excel-calc-stats.js';
import { TEXT } from './legacy-excel-calc-text.js';

export const XLS_CALC_FUNCTIONS: ReadonlyMap<string, CalcFunction> = new Map([...MATH, ...STATS, ...LOOKUP, ...TEXT, ...DATES, ...FINANCE, ...DATABASE, ...ENGINEERING, ...BESSEL, ...DYNAMIC, ...OUTSIDE, ...CELLS, ...SMOOTHING]);
