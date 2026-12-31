/**
 * Whether a title or legend lies over the plot area without taking room from
 * it. Excel 2007 and later keep that in a `CrtMlFrt` record of the element.
 *
 * @module legacy-excel-chart-overlay
 */
import { CH, type ChartNode } from './legacy-excel-chart-records.js';
import { viewOf } from './legacy-excel-stream-model.js';

/** `XmlTkOverlay` ([MS-XLS] 2.5.332), a flag right after the start of the element. */
const OVERLAY = 0x2f;
const FLAG = 2;

export const isOverlay = (list: readonly ChartNode[] | undefined): boolean =>
	list?.some(({ rec: { op, data } }) => op === CH.extension && data.length >= 25 && data[20] === FLAG && viewOf(data).getUint16(22, true) === OVERLAY && data[24] === 1) ?? false;
