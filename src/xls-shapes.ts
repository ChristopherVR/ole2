/** Handles for the shapes of a worksheet or chart: autoshapes, lines, connectors, text boxes, WordArt and groups. */
import type { XlsAnchor, XlsBounds } from './legacy-excel-anchor.js';
import type { ShapeTarget } from './legacy-excel-chart-grid.js';
import type { XlsObjectInput } from './legacy-excel-object-edit.js';
import {
	connectShape,
	formatShape,
	groupShapes,
	insertConnector,
	insertFreeform,
	insertShape,
	setShapePath,
	insertWordArt,
	moveObject,
	orderShape,
	removeObject,
	setShapeText,
	setWordArt,
	ungroupShape,
	type XlsConnectorEnd,
	type XlsConnectorKind,
	type XlsShapeFormatInput,
	type XlsShapeInput,
	type XlsShapeLineInput,
	type XlsShapeTextInput,
	type XlsWordArtInput,
} from './legacy-excel-shape-edit.js';
import { isShape, WORD_ART_NAMES, type XlsShape, type XlsShapeKind } from './legacy-excel-shape-read.js';
import type { XlsPathStep, XlsShapePath, XlsShapePathInput } from './legacy-excel-shape-path.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsSheet } from './legacy-excel-workbook-types.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { presetNames } from './ppt/edit/shape-presets.js';
import type { XlsDocument, XlsReadonly, XlsSheetNode } from './xls-document.js';
import { boundsOf, connectionSitesOf, detach } from './xls-objects.js';

export type { XlsPathStep, XlsShapePath, XlsShapePathInput } from './legacy-excel-shape-path.js';
export type {
	XlsConnectorEnd,
	XlsConnectorKind,
	XlsShapeFillInput,
	XlsShapeFormatInput,
	XlsShapeInput,
	XlsShapeLineInput,
	XlsShapeTextInput,
	XlsWordArtInput,
} from './legacy-excel-shape-edit.js';

type AtCell = { row: number; col: number };
export type XlsNewShapeInput = XlsShapeInput & AtCell;
export type XlsNewFreeformInput = Omit<XlsNewShapeInput, 'type' | 'adjustments'>;
export type XlsNewWordArtInput = Omit<XlsShapeInput, 'text'> & Omit<XlsWordArtInput, 'text'> & AtCell;
/** Position and size in a chart, in points from the top left corner of the chart. */
export interface XlsChartPlacementInput {
	left?: number;
	top?: number;
	width?: number;
	height?: number;
	name?: string;
	/** Alternative text. */
	description?: string;
}
type InChart<T> = Omit<T, keyof XlsObjectInput> & XlsChartPlacementInput & { left: number; top: number };
export type XlsNewChartShapeInput = InChart<XlsShapeInput>;
export type XlsNewChartWordArtInput = InChart<XlsNewWordArtInput>;
export type XlsChartConnectorEnd = Exclude<XlsConnectorEnd, AtCell>;

/** Points in a chart as offsets, with no cell to count them from. */
export const inChart = <T extends XlsChartPlacementInput>({ left, top, ...rest }: T) => ({ ...rest, offsetX: left, offsetY: top });

export interface XlsNewConnectorInput {
	name?: string;
	description?: string;
	line?: XlsShapeLineInput;
	adjustments?: readonly (number | null)[];
}

/** Names that `insertShape` takes, besides `textBox`. */
export const xlsShapeTypes = (): readonly string[] => Object.freeze(presetNames());
/** Names that `insertWordArt` takes as `type`. */
export const xlsWordArtTypes = (): readonly string[] => WORD_ART_NAMES;

/** A shape on a worksheet or in a chart. Reads are snapshots; every change commits one document revision. */
export class XlsShapeNode {
	readonly #document: XlsDocument;
	readonly #sheet: XlsSheetNode;
	/** Object id, unique on its sheet, or in its chart. */
	readonly id: number;
	/** Object id of the chart the shape is in, 0 for a chart sheet; undefined on a worksheet. */
	readonly chartId: number | undefined;
	constructor(document: XlsDocument, sheet: XlsSheetNode, id: number, chartId?: number) {
		this.#document = document;
		this.#sheet = sheet;
		this.id = id;
		this.chartId = chartId;
		Object.freeze(this);
	}
	get #target(): ShapeTarget { return targetOf(this.#sheet, this.chartId); }
	#edit(apply: (editor: XlsWorkbookEditor, target: ShapeTarget) => void, removed = false): void {
		// Refuse a handle of a removed shape before anything runs.
		void this.snapshot;
		const target = this.#target, { id, chartId } = this;
		this.#document.editRules(this.#sheet.index, chartId === undefined ? 'shapes' : 'charts', (editor) => apply(editor, target),
			(sheet) => removed || !!shapesOf(sheet, chartId)?.some((item) => item.id === id));
	}
	get snapshot(): XlsReadonly<XlsShape> {
		const found = shapesOf(this.#document.sheetObjects(this.#sheet.index), this.chartId)?.find((item) => item.id === this.id);
		if (!found) throw new UnsupportedOle2EditError('shape-not-found');
		return found;
	}
	get kind(): XlsShapeKind { return this.snapshot.kind; }
	/** Preset the outline comes from. */
	get type(): string | undefined { return this.snapshot.type; }
	get name(): string | undefined { return this.snapshot.name; }
	set name(name: string) { this.place({ name }); }
	/** Alternative text. */
	get description(): string | undefined { return this.snapshot.description; }
	set description(description: string) { this.place({ description }); }
	/** Text of the shape, or of its WordArt; empty when it has none. */
	get text(): string { const { text, wordArt } = this.snapshot; return wordArt?.text ?? text?.text ?? ''; }
	set text(text: string) { if (this.kind === 'wordArt') this.setWordArt({ text }); else this.setText({ text }); }
	get anchor(): XlsReadonly<XlsAnchor> | undefined { return this.snapshot.anchor; }
	/** Position and size in points, before the shape is turned; undefined when its group distorts it. */
	get bounds(): XlsBounds | undefined { void this.snapshot; return boundsOf(this.#document, this.#target, this.id); }
	/** Points on the sheet where connectors can hold on, by site number; undefined when they are not known. */
	get connectionSites(): readonly ({ x: number; y: number } | undefined)[] | undefined { void this.snapshot; return connectionSitesOf(this.#document, this.#target, this.id); }
	/** Moves, resizes or relabels the shape: by cells on a worksheet, by `left` and `top` in a chart. Attached connectors follow. */
	place(input: XlsObjectInput | XlsChartPlacementInput): void { const own = this.chartId === undefined ? detach(input as XlsObjectInput) : inChart(input); this.#edit((editor, tab) => moveObject(editor, tab, this.id, own, isShape)); }
	/** Changes fill, outline, rotation, flips, handles or the preset. */
	format(input: XlsShapeFormatInput): void { const own = structuredClone(input); this.#edit((editor, tab) => formatShape(editor, tab, this.id, own)); }
	/** Sets text, fonts and alignment, or the cell the text comes from. */
	setText(input: XlsShapeTextInput): void { const own = structuredClone(input); this.#edit((editor, tab) => setShapeText(editor, tab, this.id, withCellText(this.#document, this.#sheet.index, own))); }
	/** Gives a freeform another outline, which is stretched over its present frame. */
	setPath(path: XlsShapePathInput): void { const own = structuredClone(path); this.#edit((editor, tab) => setShapePath(editor, tab, this.id, own)); }
	setWordArt(input: XlsWordArtInput): void { const own = { ...input }; this.#edit((editor, tab) => setWordArt(editor, tab, this.id, own)); }
	/** Moves the ends of a line or connector, or attaches them to shapes. */
	connect(ends: { from?: XlsConnectorEnd; to?: XlsConnectorEnd }): void { const own = structuredClone(ends); this.#edit((editor, tab) => connectShape(editor, tab, this.id, own)); }
	/** Moves the shape before or behind the others of its sheet, chart or group. */
	order(to: 'front' | 'back' | 'forward' | 'backward'): void { this.#edit((editor, tab) => orderShape(editor, tab, this.id, to, isShape)); }
	/** Breaks a group up; returns the object ids of its members, which stay where they are. */
	ungroup(): number[] {
		let ids: number[] = [];
		this.#edit((editor, tab) => { ids = ungroupShape(editor, tab, this.id); }, true);
		return ids;
	}
	/** Removes the shape, a group with all its members. */
	remove(): void { this.#edit((editor, tab) => removeObject(editor, tab, this.id, isShape), true); }
}

/** Show the present value of a linked cell, unless the text is given; Excel updates it. */
function withCellText(document: XlsDocument, tab: number, input: XlsShapeTextInput): XlsShapeTextInput {
	const { formula, text, richText } = input;
	if (typeof formula !== 'string' || text !== undefined || richText !== undefined) return input;
	const value = cellText(document, tab, formula, 0);
	return value === undefined ? input : { ...input, text: value };
}
/** Text of a cell, or of a row of a range, as a drawing object shows it; undefined for anything but a plain reference. */
export function cellText(document: XlsDocument, tab: number, reference: string | undefined, down: number): string | undefined {
	const match = /^=?(?:(.+)!)?\$?([a-z]{1,2})\$?(\d+)(?::\$?[a-z]{1,2}\$?(\d+))?$/i.exec(reference?.trim() ?? '');
	if (!match) return undefined;
	const name = match[1]?.replace(/^'|'$/g, '').replace(/''/g, "'").toLowerCase();
	const sheet = name === undefined ? tab : document.sheets.findIndex((item) => item.name.toLowerCase() === name);
	const col = [...match[2]!.toUpperCase()].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0) - 1;
	const row = Number(match[3]) - 1 + down;
	if (sheet < 0 || row < 0) return undefined;
	const [value] = document.rangeValues(sheet, { firstRow: row, lastRow: row, firstCol: col, lastCol: col });
	if (typeof value === 'object' && value !== null) return value.error;
	return value === null || value === undefined ? '' : typeof value === 'boolean' ? String(value).toUpperCase() : String(value);
}

export const targetOf = ({ index: tab }: XlsSheetNode, chart: number | undefined): ShapeTarget => (chart === undefined ? tab : { tab, chart });
const shapesOf = ({ shapes, charts }: XlsReadonly<Pick<XlsSheet, 'shapes' | 'charts'>>, chart: number | undefined): readonly XlsReadonly<XlsShape>[] | undefined =>
	chart === undefined ? shapes : charts.find((item) => item.id === chart)?.shapes;

const add = (document: XlsDocument, sheet: XlsSheetNode, chart: number | undefined, apply: (editor: XlsWorkbookEditor, target: ShapeTarget) => number): XlsShapeNode => {
	const target = targetOf(sheet, chart);
	let id = 0;
	document.editRules(sheet.index, chart === undefined ? 'shapes' : 'charts', (editor) => { id = apply(editor, target); },
		(next) => !!shapesOf(next, chart)?.some((item) => item.id === id));
	return new XlsShapeNode(document, sheet, id, chart);
};
export function addShapeNode(document: XlsDocument, sheet: XlsSheetNode, type: string, input: XlsShapeInput, chart?: number): XlsShapeNode {
	const own = structuredClone(input);
	if (typeof own.text === 'object') own.text = withCellText(document, sheet.index, own.text);
	return add(document, sheet, chart, (editor, tab) => insertShape(editor, tab, type, own));
}
export function addFreeformNode(document: XlsDocument, sheet: XlsSheetNode, path: XlsShapePathInput, input: Omit<XlsShapeInput, 'type' | 'adjustments'>, chart?: number): XlsShapeNode {
	const outline = structuredClone(path), own = structuredClone(input);
	if (typeof own.text === 'object') own.text = withCellText(document, sheet.index, own.text);
	return add(document, sheet, chart, (editor, tab) => insertFreeform(editor, tab, outline, own));
}
export function addWordArtNode(document: XlsDocument, sheet: XlsSheetNode, text: string, input: Omit<XlsShapeInput, 'text'> & Omit<XlsWordArtInput, 'text'>, chart?: number): XlsShapeNode {
	const own = structuredClone(input);
	return add(document, sheet, chart, (editor, tab) => insertWordArt(editor, tab, text, own));
}
export function addConnectorNode(document: XlsDocument, sheet: XlsSheetNode, kind: XlsConnectorKind, from: XlsConnectorEnd, to: XlsConnectorEnd, input: XlsNewConnectorInput, chart?: number): XlsShapeNode {
	const own = structuredClone({ from, to, input });
	return add(document, sheet, chart, (editor, tab) => insertConnector(editor, tab, kind, own.from, own.to, own.input));
}
export function addGroupNode(document: XlsDocument, sheet: XlsSheetNode, ids: readonly number[], name: string | undefined, chart?: number): XlsShapeNode {
	const own = Array.isArray(ids) ? [...ids] : [];
	return add(document, sheet, chart, (editor, tab) => groupShapes(editor, tab, own, name));
}
