/**
 * The sizes that Publisher shows but does not always store: text that fits its
 * frame, and table rows that grow with their text.
 *
 * @module pub/shown-size
 */
import { getProp, PROP } from '../ppt/edit/shape-props.js';
import { CELL, gridOf } from './edit-table.js';
import { formatStoryCharacters } from './edit-text.js';
import { frameOf } from './geometry.js';
import { numberOf } from './fields.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';
import { readHyphenation, readTextFit, setSizeBefore, sizeBefore } from './text-fit.js';
import { fitSize, layText, type PubMeasureOptions, type PubTextMeasure, type PubTextSize, type TextSource } from './text-measure.js';

const EMU = 12700;
const MARGIN = 36576;
const COLUMN_COUNT = 0x8c;
const NEAR = 0.01;
const rounded = (value: number): number => Math.round(value * 1000) / 1000;

/** Size of the text in a frame, and how each stored size changes to get there. */
export function sizeInFrame(session: PubSession, handle: number, story: number, source: TextSource, measure: PubTextMeasure, options: PubMeasureOptions): { readonly size: PubTextSize; readonly resize: (size: number) => number } {
	const found = session.shape(handle);
	const frame = frameOf(session, found) ?? refusePub('The shape has no frame');
	const prop = (id: number, fallback: number): number => getProp(found.shape, id) ?? fallback;
	if (session.framesOf(story).length > 1) refusePub('Text in linked frames cannot be measured');
	if (prop(COLUMN_COUNT, 1) > 1) refusePub('Text in columns cannot be measured');
	if ((numberOf(session.fields(handle), SHAPE.orientation) ?? 0) === 2) refusePub('Vertical text cannot be measured');
	const width = (frame.width - prop(PROP.marginLeft, MARGIN) - prop(PROP.marginRight, MARGIN)) / EMU;
	const room = (frame.height - prop(PROP.marginTop, MARGIN) - prop(PROP.marginBottom, MARGIN)) / EMU;
	const hyphenate = readHyphenation(session, story) ? options.hyphenate : undefined;
	const fit = readTextFit(session, story);
	const stored = source.mark.fontSizePoints;
	const change = (to: number) => (size: number): number => (fit === 'bestFit' || (fit === 'shrink' && size === stored) ? to : size);
	const lay = (to: number) => layText(source, width, measure, change(to), hyphenate);
	const start = (fit === 'shrink' ? sizeBefore(session, story) : undefined) ?? stored ?? source.runs[0]?.effective.fontSizePoints;
	if (fit !== 'none' && start === undefined) refusePub('The text has no size to change');
	const shown = fit === 'none' ? (stored ?? 0) : fitSize(fit, start!, room, source.text.length, lay);
	const laid = lay(shown);
	return {
		size: Object.freeze({
			...(fit === 'none' ? {} : { fontSizePoints: shown }),
			heightPoints: rounded(laid.height),
			lineCount: laid.lines,
			overflows: laid.lines > 1 && laid.height > room + NEAR,
		}),
		resize: change(shown),
	};
}

/** Store the sizes that `resize` gives, as Publisher does when it saves. */
export function storeSizes(session: PubSession, story: number, source: TextSource, size: PubTextSize, resize: (size: number) => number): void {
	if (size.fontSizePoints === undefined) return;
	const before = sizeBefore(session, story) ?? source.mark.fontSizePoints;
	setSizes(session, story, source, resize);
	const shrunk = readTextFit(session, story) === 'shrink' && before !== undefined && before > size.fontSizePoints;
	setSizeBefore(session, story, shrunk ? before : undefined);
}
function setSizes(session: PubSession, story: number, { runs, mark, text }: TextSource, resize: (size: number) => number): void {
	const index = session.storyIndex(story);
	const all = [...runs, { start: text.length, end: text.length + 1, effective: mark }];
	for (const { start, end, effective } of all) {
		const old = effective.fontSizePoints;
		if (old === undefined || resize(old) === old) continue;
		session.quill = formatStoryCharacters(session.quill, index, { start, end }, { fontSizePoints: resize(old) }, session.scheme);
	}
}
/** Give shrunk text its own size back, before that size changes. */
export function unshrink(session: PubSession, story: number, source: TextSource): void {
	const before = sizeBefore(session, story);
	if (before === undefined) return;
	const shown = source.mark.fontSizePoints;
	setSizes(session, story, source, (size) => (size === shown ? before : size));
	setSizeBefore(session, story, undefined);
}

/** Heights of table rows with their text; `sourceOf` gives the text of a cell by its place in the list. */
export function shownRows(session: PubSession, handle: number, sourceOf: (index: number) => TextSource, measure: PubTextMeasure, options: PubMeasureOptions): number[] {
	const grid = gridOf(session, handle);
	if (grid.cells.some((cell) => cell.second)) refusePub('A table with divided cells cannot be measured');
	const hyphenate = readHyphenation(session, grid.story) ? options.hyphenate : undefined;
	const heights = grid.heights.map((height) => height / EMU);
	const total = (values: readonly number[]): number => values.reduce((sum, value) => sum + value, 0);
	// What a merged cell needs beyond its rows goes to the last one of them.
	const cells = grid.cells.map((cell, index) => ({ cell, index })).sort((a, b) => a.cell.rowEnd - b.cell.rowEnd);
	for (const { cell, index } of cells) {
		const [left, top, right, bottom] = [0, 1, 2, 3].map((side) => (numberOf(cell.fields, CELL.margins + side) ?? 0) / EMU) as [number, number, number, number];
		const width = total(grid.widths.slice(cell.column, cell.columnEnd + 1)) / EMU - left - right;
		const need = layText(sourceOf(index), width, measure, undefined, hyphenate).height + top + bottom;
		const own = total(heights.slice(cell.row, cell.rowEnd + 1));
		if (need > own + NEAR) heights[cell.rowEnd]! += need - own;
	}
	return heights;
}
