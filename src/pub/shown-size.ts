/**
 * The sizes that Publisher shows but does not always store: text that fits its
 * frame, and table rows that grow with their text.
 *
 * @module pub/shown-size
 */
import { getProp, PROP } from '../ppt/edit/shape-props.js';
import { CELL, diagonalOf, gridOf, type CellPlace, type PubCellDiagonal } from './edit-table.js';
import { formatStoryCharacters } from './edit-text.js';
import { frameOf } from './geometry.js';
import { numberOf } from './fields.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';
import { readHyphenation, readTextFit, setSizeBefore, sizeBefore } from './text-fit.js';
import { flowText, NEAR, plainArea, type TextArea, type TextFlow } from './text-flow.js';
import { areaAround, NARROWEST, obstaclesOf } from './text-wrap.js';
import { fitSize, layText, type PubMeasureOptions, type PubTextMeasure, type PubTextSize, type TextSource } from './text-measure.js';

const EMU = 12700;
const MARGIN = 36576;
const VERTICAL = 2;
const COLUMN_COUNT = 0x8c;
const COLUMN_GAP = 0x8d;
/** Publisher keeps this much more between columns, as wide as its thinnest line. */
const GAP_LINE = 0.75;
/** Rows higher than a page of 240 inches end the search. */
const MOST = 17280;
const rounded = (value: number): number => Math.round(value * 1000) / 1000;

/** Columns of a frame, less the room that shapes in front of it take. */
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
	const column = (width - gap * (count - 1)) / count;
	const obstacles = obstaclesOf(session, handle, { left, top, width: inner[0], height: inner[1] }, vertical);
	if (!obstacles.length) return Array.from({ length: count }, () => plainArea(column, height));
	return Array.from({ length: count }, (_, i) => areaAround(i * (column + gap), column, height, obstacles));
}
/** Lines of a text in all of its frames; `areas` are the columns of each frame. */
export interface ShownText {
	readonly frames: readonly { readonly handle: number; readonly first: number; readonly areas: readonly TextArea[] }[];
	/** Without a size, the letters keep theirs. */
	readonly lay: (to?: number) => TextFlow;
	/** The same without the shapes that the text runs around. */
	readonly layFree: (to?: number) => TextFlow;
	/** The same in one column without an end. */
	readonly layWhole: (to?: number) => TextFlow;
}
export function shownText(session: PubSession, story: number, source: TextSource, measure: PubTextMeasure, options: PubMeasureOptions, change: (to?: number) => (size: number) => number): ShownText {
	let first = 0;
	const frames = session.framesOf(story).map((handle) => {
		const areas = areasOf(session, handle);
		first += areas.length;
		return { handle, first: first - areas.length, areas };
	});
	const all = frames.flatMap((frame) => frame.areas);
	const hyphenate = readHyphenation(session, story) ? options.hyphenate : undefined;
	const free = all.map((area) => plainArea(area.width, area.height));
	const vertical = source.inserts !== undefined && numberOf(session.fields(frames[0]!.handle), SHAPE.orientation) === VERTICAL;
	const layIn = (areas: readonly TextArea[]) => (to?: number): TextFlow => flowText({ ...source, vertical }, areas, measure, change(to), hyphenate);
	return { frames, lay: layIn(all), layFree: layIn(free), layWhole: layIn([plainArea(all.at(-1)!.width)]) };
}

/** Size of the text in a frame, and how each stored size changes to get there. */
export function sizeInFrame(session: PubSession, handle: number, story: number, source: TextSource, measure: PubTextMeasure, options: PubMeasureOptions): { readonly size: PubTextSize; readonly resize: (size: number) => number } {
	const fit = readTextFit(session, story);
	const stored = source.mark.fontSizePoints;
	const change = (to: number | undefined) => (size: number): number => (to !== undefined && (fit === 'bestFit' || (fit === 'shrink' && size === stored)) ? to : size);
	const { frames, lay, layFree, layWhole } = shownText(session, story, source, measure, options, change);
	const { first, areas } = frames.find((frame) => frame.handle === handle)!;
	const last = frames.at(-1)!;
	const end = last.first + last.areas.length - 1;
	// Publisher often stops at another size there, and no rule was found.
	if (fit === 'bestFit' && source.inserts && last.areas.length > 1) refusePub('The best fitting size of text in columns with shapes, phonetic guides or horizontal text in vertical text in it is not known');
	const lowest = last.areas.at(-1)!.height;
	const start = (fit === 'shrink' ? sizeBefore(session, story) : undefined) ?? stored ?? source.runs[0]?.effective.fontSizePoints;
	if (fit !== 'none' && start === undefined) refusePub('The text has no size to change');
	let changed = fit === 'shrink';
	const laidOut = (size: number): { height: number; lines: number; cut: number | undefined } => {
		// Publisher looks for the size as if nothing were in the way of the text.
		// The first time all letters have their own sizes.
		const to = changed ? size : undefined;
		changed = true;
		const { lines, depths: heights, cut } = layFree(to);
		// The fullest column counts, or all of the text in one column when it does not find room.
		const height = last.areas.length === 1 || heights[end]! <= lowest + NEAR ? Math.max(...heights.slice(last.first)) : layWhole(to).depths[0]!;
		return { height, lines: lines.length, cut };
	};
	// Shapes that no size makes room for overflow like the text.
	const crowded = (): boolean => fit !== 'none' && source.inserts !== undefined && laidOut(shown).height > lowest + NEAR;
	const shown = fit === 'none' ? (stored ?? 0) : fitSize(fit, start!, lowest, source.text.length, laidOut);
	const flow = lay(shown);
	const inside = flow.lines.filter((line) => line.area >= first && line.area < first + areas.length);
	const own = areas.map((_, i) => ({ heightPoints: rounded(flow.heights[first + i]!), lineCount: flow.lines.filter((line) => line.area === first + i).length }));
	return {
		size: Object.freeze({
			...(fit === 'none' ? {} : { fontSizePoints: shown }),
			heightPoints: Math.max(...own.map((column) => column.heightPoints)),
			lineCount: own.reduce((sum, column) => sum + column.lineCount, 0),
			overflows: (flow.lines.length > 1 && flow.heights[end]! > lowest + NEAR) || crowded(),
			...(own.length > 1 ? { columns: Object.freeze(own.map((column) => Object.freeze(column))) } : {}),
			lines: Object.freeze(inside.map(({ start: from, end: to, area, top, height }) => Object.freeze({ start: from, end: to, column: area - first, topPoints: rounded(top), heightPoints: rounded(height) }))),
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

type Sides = readonly [left: number, top: number, right: number, bottom: number];
/** Half of a cell that a diagonal line divides. The first text is on the left of the line. */
export function halfOf(width: number, height: number, [left, top, right]: Sides, direction: PubCellDiagonal, second: boolean): TextArea {
	/** Place of the line at a height of the cell. */
	const across = (at: number): number => width * (direction === 'down' ? at / height : 1 - at / height);
	const most = width - left - right;
	const inside = (from: number): boolean => top + from < height;
	return {
		height: Number.POSITIVE_INFINITY,
		width: most,
		spans: (from, tall) => {
			// Text that finds no place goes on under the cell, in its full width.
			if (!inside(from)) return [{ left: 0, right: most }];
			// The line is nearest to the text at the top or at the bottom of the letters.
			const near = across(top + from + ((direction === 'down') === second ? tall : 0));
			const span = second ? { left: Math.max(0, near), right: most } : { left: 0, right: Math.min(most, near - left - right) };
			return span.right - span.left < NARROWEST ? [] : [span];
		},
		// Publisher tries again half a line lower.
		below: (from, tall) => (inside(from) ? from + tall / 2 : undefined),
	};
}
/** Smallest height, from `own`, at which both halves of a cell hold their texts. A higher cell also has a steeper line, so it is searched. */
function heightOfHalves(own: number, needs: (height: number) => number): number {
	if (needs(own) <= own + NEAR) return own;
	let [low, high] = [own, own * 2];
	while (needs(high) > high && high < MOST) [low, high] = [high, high * 2];
	for (let i = 0; i < 40 && high - low > 0.001; i++) {
		const middle = (low + high) / 2;
		if (needs(middle) > middle) low = middle;
		else high = middle;
	}
	return high;
}

/** Heights of table rows with their text; `sourceOf` gives the text of a cell by its place in the list. */
export function shownRows(session: PubSession, handle: number, sourceOf: (index: number) => TextSource, measure: PubTextMeasure, options: PubMeasureOptions): number[] {
	const grid = gridOf(session, handle);
	const hyphenate = readHyphenation(session, grid.story) ? options.hyphenate : undefined;
	const heights = grid.heights.map((height) => height / EMU);
	const total = (values: readonly number[]): number => values.reduce((sum, value) => sum + value, 0);
	// What a merged cell needs beyond its rows goes to the last one of them.
	const cells = grid.cells.map((cell, index) => ({ cell, index })).sort((a, b) => a.cell.rowEnd - b.cell.rowEnd);
	const sides = (cell: CellPlace): Sides => [0, 1, 2, 3].map((side) => (numberOf(cell.fields, CELL.margins + side) ?? 0) / EMU) as [number, number, number, number];
	for (const { cell, index } of cells) {
		if (cell.second) continue;
		const [left, top, right, bottom] = sides(cell);
		const width = total(grid.widths.slice(cell.column, cell.columnEnd + 1)) / EMU;
		const own = total(heights.slice(cell.row, cell.rowEnd + 1));
		const direction = diagonalOf(cell);
		const halves = direction ? cells.filter((other) => other.cell.row === cell.row && other.cell.column === cell.column) : [];
		const need = direction
			? heightOfHalves(own, (height) =>
					Math.max(...halves.map((half) => {
						const { cell: { second }, index: at } = half;
						const [, above, , under] = sides(half.cell);
						return flowText(sourceOf(at), [halfOf(width, height, sides(half.cell), direction, second)], measure, undefined, hyphenate).depths[0]! + above + under;
					})),
				)
			: layText(sourceOf(index), width - left - right, measure, undefined, hyphenate).height + top + bottom;
		if (need > own + NEAR) heights[cell.rowEnd]! += need - own;
	}
	return heights;
}
