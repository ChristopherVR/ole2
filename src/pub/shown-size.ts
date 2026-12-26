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
import { flowText, NEAR, plainArea, type TextArea, type TextFlow } from './text-flow.js';
import { fitSize, layText, type PubMeasureOptions, type PubTextMeasure, type PubTextSize, type TextSource } from './text-measure.js';

const EMU = 12700;
const MARGIN = 36576;
const VERTICAL = 2;
const COLUMN_COUNT = 0x8c;
const COLUMN_GAP = 0x8d;
/** Publisher keeps this much more between columns, as wide as its thinnest line. */
const GAP_LINE = 0.75;
const rounded = (value: number): number => Math.round(value * 1000) / 1000;

/** Columns of a frame, without shapes that lie in front of it. */
function areasOf(session: PubSession, handle: number): TextArea[] {
	const found = session.shape(handle);
	const frame = frameOf(session, found) ?? refusePub('The shape has no frame');
	const prop = (id: number, fallback: number): number => getProp(found.shape, id) ?? fallback;
	const [left, right, top, bottom] = [PROP.marginLeft, PROP.marginRight, PROP.marginTop, PROP.marginBottom].map((id) => prop(id, MARGIN) / EMU) as [number, number, number, number];
	const inner = [frame.width / EMU - left - right, frame.height / EMU - top - bottom] as const;
	// Lines of vertical text run down the frame and follow each other from right to left.
	const vertical = numberOf(session.fields(handle), SHAPE.orientation) === VERTICAL;
	const [width, height] = vertical ? [inner[1], inner[0]] : inner;
	const count = Math.max(1, prop(COLUMN_COUNT, 1));
	const gap = prop(COLUMN_GAP, 0) / EMU + GAP_LINE;
	return Array.from({ length: count }, () => plainArea((width - gap * (count - 1)) / count, height));
}
/** Lines of a text in all of its frames; `areas` are the columns of each frame. */
export interface ShownText {
	readonly frames: readonly { readonly handle: number; readonly first: number; readonly areas: readonly TextArea[] }[];
	readonly lay: (to: number) => TextFlow;
}
export function shownText(session: PubSession, story: number, source: TextSource, measure: PubTextMeasure, options: PubMeasureOptions, change: (to: number) => (size: number) => number): ShownText {
	let first = 0;
	const frames = session.framesOf(story).map((handle) => {
		const areas = areasOf(session, handle);
		first += areas.length;
		return { handle, first: first - areas.length, areas };
	});
	const all = frames.flatMap((frame) => frame.areas);
	const hyphenate = readHyphenation(session, story) ? options.hyphenate : undefined;
	return { frames, lay: (to) => flowText(source, all, measure, change(to), hyphenate) };
}

/** Size of the text in a frame, and how each stored size changes to get there. */
export function sizeInFrame(session: PubSession, handle: number, story: number, source: TextSource, measure: PubTextMeasure, options: PubMeasureOptions): { readonly size: PubTextSize; readonly resize: (size: number) => number } {
	const fit = readTextFit(session, story);
	const stored = source.mark.fontSizePoints;
	const change = (to: number) => (size: number): number => (fit === 'bestFit' || (fit === 'shrink' && size === stored) ? to : size);
	const { frames, lay } = shownText(session, story, source, measure, options, change);
	const { first, areas } = frames.find((frame) => frame.handle === handle)!;
	const last = frames.at(-1)!;
	const end = last.first + last.areas.length - 1;
	const lowest = last.areas.at(-1)!.height;
	const start = (fit === 'shrink' ? sizeBefore(session, story) : undefined) ?? stored ?? source.runs[0]?.effective.fontSizePoints;
	if (fit !== 'none' && last.areas.length > 1) refusePub('Text in columns that fits its frame cannot be measured');
	if (fit !== 'none' && start === undefined) refusePub('The text has no size to change');
	const laidOut = (size: number): { height: number; lines: number; cut: boolean } => {
		const { lines, heights, cut } = lay(size);
		return { height: heights[end]!, lines: lines.length, cut };
	};
	const shown = fit === 'none' ? (stored ?? 0) : fitSize(fit, start!, lowest, source.text.length, laidOut);
	const flow = lay(shown);
	const own = areas.map((_, i) => ({ heightPoints: rounded(flow.heights[first + i]!), lineCount: flow.lines.filter((line) => line.area === first + i).length }));
	return {
		size: Object.freeze({
			...(fit === 'none' ? {} : { fontSizePoints: shown }),
			heightPoints: Math.max(...own.map((column) => column.heightPoints)),
			lineCount: own.reduce((sum, column) => sum + column.lineCount, 0),
			overflows: flow.lines.length > 1 && flow.heights[end]! > lowest + NEAR,
			...(own.length > 1 ? { columns: Object.freeze(own.map((column) => Object.freeze(column))) } : {}),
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
