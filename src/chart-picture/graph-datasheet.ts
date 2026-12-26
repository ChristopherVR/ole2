/**
 * The rows and columns of a Microsoft Graph datasheet that its chart shows.
 * Those a user excluded stay in the file, with their series.
 *
 * @module chart-picture/graph-datasheet
 */
import type { XlsDocument } from '../xls-document.js';

export interface GraphDatasheet {
	/** Whether each row, and not each column, is a series. */
	inRows: boolean;
	row: (index: number) => boolean;
	col: (index: number) => boolean;
}
const known = new WeakMap<XlsDocument, GraphDatasheet>();

export const keepDatasheet = (workbook: XlsDocument, sheet: GraphDatasheet): void => void known.set(workbook, sheet);
export const datasheetOf = (workbook: XlsDocument): GraphDatasheet | undefined => known.get(workbook);

/** Reads `ExcludeRows` and `ExcludeColumns`: places where shown and hidden lines take turns. Lines after the last cell of the file are new and shown. */
export function shownLines(data: Uint8Array | undefined, count: number): (index: number) => boolean {
	const turns: number[] = [];
	for (let at = 0; data && at + 2 <= data.length; at += 2) turns.push(data[at]! + data[at + 1]! * 256);
	if (turns.length < 2) return () => true;
	return (index) => index === 0 || index >= count || turns.filter((turn) => turn <= index).length % 2 === 1;
}
