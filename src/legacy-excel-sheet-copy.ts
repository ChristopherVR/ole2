/**
 * Copies a worksheet or chart sheet inside its workbook, the way Excel does:
 * references to the copied sheet, in cells, rules, charts and names, point at
 * the copy; names that refer to it get a copy that is local to the new sheet;
 * its drawings get their own shape ids and share the stored pictures.
 *
 * @module legacy-excel-sheet-copy
 */
import {
	art,
	shapeId,
	setShapeId,
	XlsDrawing,
	XlsDrawingGroup,
	type ArtNode,
} from './legacy-excel-drawing.js';
import { renumberLists } from './legacy-excel-list-record.js';
import { copyObjectData } from './legacy-excel-ole-edit.js';
import { retargetPivotCharts } from './legacy-excel-pivot-names.js';
import { visitFormulas, type PtgToken } from './legacy-excel-ptg-rewrite.js';
import { boundSheetName } from './legacy-excel-reference-tables.js';
import { checkSheetName, MAX_SHEETS, renumberTabs, sheetNameBytes } from './legacy-excel-sheet-edit.js';
import {
	ByteWriter,
	rec,
	recordSpan,
	refuse,
	viewOf,
	type XlsRec,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { copySheetModule } from './legacy-excel-vba-modules.js';
import { childOf, walk } from './ppt/edit/record-node.js';
import { getProp, getProps, setProps } from './ppt/edit/shape-props.js';
import { OA } from './ppt/record-types.js';

const BOUNDSHEET = 0x0085;
const NAME = 0x0018;
const WINDOW2 = 0x023e;
const BOF = 0x0809;
const EOF = 0x000a;
const VIEW_BEGIN = 0x01aa;
const VIEW_END = 0x01ab;
const TEXT_ID = 128;
/** Shape ids in a connector, arc and callout rule, by record type. */
const RULE_SHAPES: Readonly<Record<number, readonly number[]>> = {
	0xf012: [4, 8, 12],
	0xf014: [4],
	0xf017: [4],
};

/** `Name (2)`, `Name (3)`, ... shortened to the length Excel allows. */
export function copyName(name: string, others: readonly string[]): string {
	const base = name.replace(/ \(\d+\)$/, '');
	const used = new Set(others.map((other) => other.toLowerCase()));
	for (let number = 2; ; number++) {
		const suffix = ` (${number})`;
		const next = base.slice(0, 31 - suffix.length) + suffix;
		if (!used.has(next.toLowerCase())) return next;
	}
}

/** Copy a tab to position `at`. */
export function copySheet(editor: XlsWorkbookEditor, tab: number, name: string, at: number): void {
	const { stream } = editor;
	const old = editor.bounds();
	const bound = old[tab];
	const source = bound && stream.bounds.get(bound);
	if (!source) refuse('sheet-not-found');
	checkSheetName(name, old.map(boundSheetName));
	if (!Number.isInteger(at) || at < 0 || at > old.length) refuse('invalid-sheet-position');
	if (old.length >= MAX_SHEETS) refuse('sheet-limit');
	if (source.kind !== 0x10 && source.kind !== 0x20) refuse('sheet-not-supported');
	const copy = cloneSheet(source);
	copyDrawings(editor, copy.records);
	retargetPivotCharts(copy.records, boundSheetName(bound), name);
	copySheetModule(editor.storages, copy.records, source.kind);
	const names = editor.references.names().map((item) => item.name);
	renumberLists(stream.substreams, copy.records, names);

	const next = rec(
		BOUNDSHEET,
		new ByteWriter().u32(0).bytes(bound.data.subarray(4, 6)).bytes(sheetNameBytes(name)).done(),
	);
	stream.bounds.set(next, copy);
	const order = [...old];
	order.splice(at, 0, next);
	renumberTabs(editor, order, (index) => (index >= at ? index + 1 : index));

	const from = tab >= at ? tab + 1 : tab;
	const move = retarget(editor, from, at);
	if (!visitFormulas(copy.records, move)) refuse('object-formulas-not-supported');
	// The string table counts every cell that uses it.
	void editor.sst;
	// Ranges over several sheets may now include the copy.
	editor.recalculate();
}

function cloneSheet(source: XlsSubstream): XlsSubstream {
	const clones = new Map<XlsRec, XlsRec>();
	const records: XlsRec[] = [];
	let depth = 0;
	let view = false;
	for (const record of source.records) {
		const { op, data } = record;
		if (op === BOF) depth++;
		if (op === EOF) depth--;
		// As in Excel, the copy is not part of the custom views.
		if (op === VIEW_BEGIN) view = true;
		const skipped = view;
		if (op === VIEW_END) view = false;
		if (skipped) continue;
		const clone = rec(op, data.slice());
		if (depth === 1 && op === WINDOW2 && data.length >= 2) clone.data[1]! &= ~0x06;
		clones.set(record, clone);
		records.push(clone);
	}
	const { index } = source;
	if (!index) return { kind: source.kind, records };
	const cloneOf = (record: XlsRec): XlsRec => clones.get(record) ?? refuse('malformed-records');
	return {
		kind: source.kind,
		records,
		index: {
			record: cloneOf(index.record),
			pointers: { ...index.pointers, blocks: index.pointers.blocks.map(cloneOf) },
		},
	};
}

/**
 * Copy the names of a sheet and return the token change that makes a formula of
 * the copy use the new sheet and names.
 */
function retarget(
	editor: XlsWorkbookEditor,
	from: number,
	to: number,
): (token: PtgToken, view: DataView) => void {
	const { references, stream } = editor;
	const xtis = references.xtis();
	const self = references.selfXtis();
	const holds = (i: number): boolean => xtis[i]!.first <= from && xtis[i]!.last >= from;
	const spans = new Set([...self].filter((i) => holds(i) && xtis[i]!.first < xtis[i]!.last));
	const own = new Set([...self].filter((i) => holds(i) && !spans.has(i)));
	// As in Excel, a range over several sheets has no counterpart when the sheet is one of its ends.
	const cut = new Set([...spans].filter((i) => xtis[i]!.first === from || xtis[i]!.last === from));
	const label = references.sheetNames()[to]!;
	let target: number | undefined;
	const sheet = (): number =>
		(target ??= references.sheets({ first: label, last: label }) ?? refuse('sheet-not-found'));
	let missing: number | undefined;
	const none = (): number =>
		(missing ??=
			references.sheets({ first: label, last: label, deleted: true }) ?? refuse('sheet-not-found'));

	const names = references.names();
	const records = names.map(({ at }) =>
		stream.globals.slice(at, at + recordSpan(stream.globals, at)),
	);
	const local = new Set(
		names.filter((name) => name.sheet === from).map((name) => name.name.toLowerCase()),
	);
	const leading = new Set([...own, ...spans]);
	const copied = new Set<number>();
	for (const name of names) if (name.sheet === from && !name.macro) copied.add(name.index);
	// Workbook names that lead to the sheet, directly or through another such name.
	for (let grown = true; grown; ) {
		grown = false;
		for (const { index, name, macro, sheet: owner } of names) {
			if (macro || owner !== undefined || copied.has(index) || local.has(name.toLowerCase()))
				continue;
			visitFormulas(records[index - 1]!, ({ base, at }, view) => {
				const leads =
					base === 0x23
						? copied.has(view.getUint32(at + 1, true))
						: base === 0x39
							? self.has(view.getUint16(at + 1, true)) && copied.has(view.getUint16(at + 3, true))
							: base >= 0x3a && base <= 0x3d && leading.has(view.getUint16(at + 1, true));
				if (!leads || copied.has(index)) return;
				copied.add(index);
				grown = true;
			});
		}
	}
	const next = new Map([...copied].map((index, i) => [index, names.length + 1 + i]));
	const change = ({ base, at }: PtgToken, view: DataView): void => {
		if (base === 0x23) {
			const name = next.get(view.getUint32(at + 1, true));
			if (name !== undefined) view.setUint32(at + 1, name, true);
		} else if (base === 0x39 && self.has(view.getUint16(at + 1, true))) {
			const name = next.get(view.getUint16(at + 3, true));
			if (name !== undefined) view.setUint16(at + 3, name, true);
		} else if (base >= 0x3a && base <= 0x3d) {
			const used = view.getUint16(at + 1, true);
			if (own.has(used)) view.setUint16(at + 1, sheet(), true);
			else if (cut.has(used)) view.setUint16(at + 1, none(), true);
		}
	};
	const added: XlsRec[] = [];
	for (const index of copied) {
		const clones = records[index - 1]!.map(({ op, data }) => rec(op, data.slice()));
		viewOf(clones[0]!.data).setUint16(8, to + 1, true);
		visitFormulas(clones, change);
		added.push(...clones);
	}
	const { globals } = stream;
	if (added.length) {
		const last = globals.map((record) => record.op).lastIndexOf(NAME);
		globals.splice(last + recordSpan(globals, last), 0, ...added);
	}
	return change;
}

/** Give the drawing of a copied sheet, and those inside its charts, their own ids. */
function copyDrawings(editor: XlsWorkbookEditor, records: XlsRec[]): void {
	let group: XlsDrawingGroup | undefined;
	const renumber = (own: XlsRec[]): void => {
		const drawing = new XlsDrawing(own);
		if (!drawing.root) return;
		group ??= new XlsDrawingGroup(editor.stream.globals);
		for (const { host } of drawing.shapes()) {
			const at = host.findIndex((record) => record.op === BOF);
			if (at < 0) continue;
			const end = host.map((record) => record.op).lastIndexOf(EOF);
			const inner = host.slice(at, end + 1);
			renumber(inner);
			const list = [...drawing.hosts.values()].find((item) => item.includes(host[at]!))!;
			list.splice(list.indexOf(host[at]!), end + 1 - at, ...inner);
		}
		renumberShapes(drawing, group);
		copyObjectData(editor, drawing);
		drawing.write();
	};
	renumber(records);
	group?.write();
}

function renumberShapes(drawing: XlsDrawing, group: XlsDrawingGroup): void {
	const root = drawing.root!;
	const ids = new Map<number, number>();
	const started = group.drawing();
	let last = started.shape;
	const nodes = [...walk(root)].map(({ node }) => node);
	const shapes = nodes.filter((node) => node.type === OA.SpContainer && node.children);
	shapes.forEach((shape, i) => {
		const old = shapeId(shape);
		if (ids.has(old)) refuse('drawing-layout-not-supported');
		last = i === 0 ? started.shape : group.shape(started.drawing);
		ids.set(old, last);
		setShapeId(shape, last);
	});
	art(() => {
		for (const shape of shapes) {
			const text = getProp(shape, TEXT_ID);
			const moved = text === undefined ? undefined : ids.get(text);
			if (moved !== undefined) setProps(shape, new Map([[TEXT_ID, moved]]));
			for (const index of usedPictures(shape)) group.retain(index, 1);
		}
	});
	for (const node of nodes) {
		const places = RULE_SHAPES[node.type];
		if (!places || !node.data) continue;
		const data = node.data.slice();
		const view = viewOf(data);
		for (const at of places) {
			const moved = at + 4 <= data.length ? ids.get(view.getUint32(at, true)) : undefined;
			if (moved !== undefined) view.setUint32(at, moved, true);
		}
		node.data = data;
	}
	const header = childOf(root, OA.Dg)!;
	header.instance = started.drawing;
	header.data = new ByteWriter().u32(shapes.length).u32(last).done();
}

const usedPictures = (shape: ArtNode): number[] =>
	[260, 390, 453].flatMap((id) => getProps(shape, id)).filter((index) => index > 0);
