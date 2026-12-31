/**
 * Tables of Design Gallery objects: a table of contents has a row for each story,
 * a calendar one for the weekdays and one for each week.
 *
 * @module pub/design-tables
 */

import { inkOf, lettersOf, linkMixed } from './design-colors.js';
import type { DesignCell, DesignEdges, DesignLine, DesignTable } from './design-types.js';
import { LETTERS, PARAGRAPH } from './design-text.js';
import { setFields } from './edit-shapes.js';
import { trueField, withField } from './fields.js';
import { setFrame, type Rect } from './geometry.js';
import type { PubShape } from './model.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';

/** Days of the first week with letters of their own in some calendars. */
const FIRST_DAYS = 6;
/** Dressing goes cell by cell; no table of the gallery has more than 49. */
const MAX_CELLS = 1000;

export const tableTexts = ({ texts: [count, ...texts] = [1, ''] }: DesignTable): readonly (readonly string[])[] => Array.from({ length: count }, () => texts);
/** The last item is for all that follow. */
const at = <T>(list: readonly T[], index: number): T => list[Math.min(index, list.length - 1)]!;

/**
 * Give a table the look of a design. Its cells keep their texts. The table has the
 * sizes the design has in the gallery, whatever the size of the group: Publisher
 * stretches only the frame, and letters keep their size.
 */
export function dressTable(session: PubSession, shape: PubShape, spec: DesignTable, place: Rect): void {
	const table = shape.table ?? refusePub('The part of the design is not a table');
	const [rows, columns] = [table.rowCount, table.columnCount];
	if (rows * columns > MAX_CELLS) refusePub('The table of the object is too large for another design');
	const { columnWidths, rowHeights } = table;
	const wanted = Array.from({ length: columns }, (_, column) => at(spec.columns, column));
	wanted.forEach((width, column) => Math.abs(width - columnWidths[column]!) > 0.01 && table.setColumnWidth(column, width));
	// More or fewer weeks or stories share the height that the design has for them.
	const [first, other = first] = spec.rows;
	const count = spec.texts?.[0] ?? USUAL_WEEKS + 1;
	const weeks = spec.weeks?.length === rows - 1 ? spec.weeks : undefined;
	const heights = Array.from({ length: rows }, (_, row) => (row ? (weeks?.[row - 1] ?? (other * (count - 1)) / Math.max(1, rows - 1)) : first));
	heights.forEach((height, row) => Math.abs(height - rowHeights[row]!) > 0.01 && table.setRowHeight(row, height));
	const edges = (column: number): DesignEdges => (Array.isArray(spec.lines) ? at(spec.lines as readonly DesignEdges[], column) : ((spec.lines as DesignEdges | undefined) ?? {}));
	const line = (value: DesignLine | null | undefined): { widthPoints: number; color: ReturnType<typeof inkOf> } | null => (value ? { widthPoints: value[0], color: inkOf(session, value[1]) } : null);
	for (let row = 0; row < rows; row++)
		for (let column = 0; column < columns; column++) {
			const { left, top, right, bottom, across, down, leftFirst = left, rightFirst = right, downFirst = down, underFirst = across } = edges(column);
			const cell = table.cell(row, column);
			const look: DesignCell = !row && spec.first ? spec.first : at(spec.body, column);
			if (look.fill === undefined) cell.fillColor = undefined;
			else {
				cell.setFill({ visible: true, type: 'solid', color: inkOf(session, look.fill) });
				linkMixed(cell.fillShape!, { fill: look.fill });
			}
			cell.verticalAlignment = look.anchor ?? 'top';
			cell.text.format({ ...LETTERS, ...lettersOf(session, row === 1 && column < FIRST_DAYS ? { ...look.font, ...spec.firstDays } : look.font) });
			cell.text.formatParagraphs({ ...PARAGRAPH, alignment: look.align ?? 'left', ...look.paragraph });
			// Neighbours share the line between them, so each cell draws its upper and left one.
			cell.setBorder('top', line(row === 0 ? top : row === 1 ? underFirst : across));
			cell.setBorder('left', line(column === 0 ? (row ? left : leftFirst) : row ? down : downFirst));
			if (row === rows - 1) cell.setBorder('bottom', line(bottom));
			if (column === columns - 1) cell.setBorder('right', line(row ? right : rightFirst));
		}
	// Without this mark Publisher makes the rows as low as their text when someone resizes the group.
	setFields(session, shape.id, (fields) => withField(fields, SHAPE.fixedRows, trueField(SHAPE.fixedRows)));
	setFrame(session, session.shape(shape.id), place);
}
/** Weeks of a month that the calendars of the gallery were measured with. */
const USUAL_WEEKS = 5;
