/**
 * Keeps the OOXML copy of a table in step: its rows, columns and merged cells,
 * their sizes, and text, fill and borders of cells.
 *
 * @module ppt/ooxml/table-copy
 */

import { OA } from '../record-types.js';
import { childOf, encodeNodes, type PptNode } from '../edit/record-node.js';
import type { EditSession } from '../edit/session.js';
import { readLine } from '../edit/shape-format.js';
import { shapeIdOf, type FoundShape } from '../edit/shape-tree.js';
import { borderOf, cellShapeId, edgeLines, readTable, type PptTableSide, type TableCell, type TableGrid } from '../edit/tables.js';
import { locateText, TextFormats, type TextTarget } from '../edit/text-access.js';
import { refuse } from '../edit/text-body.js';
import type { PptCharacterChange, PptParagraphChange } from '../edit/text-format.js';
import { readTextLinks } from '../edit/links.js';
import { drawing, writeFillXml, writeLineXml } from './drawing-xml.js';
import type { ShapeCopy } from './shape-copy.js';
import { checkCells, collapse, restructure } from './table-structure.js';
import { restyleCells } from './table-bands.js';
import { changedProps, fillChange, isFill, type Lineage } from './sync.js';
import { writeCharacterXml, writeParagraphXml } from './text-xml.js';
import { child, childrenNamed, cloneElement, element, elements, escapeXml, isElement, placeChild, removeChildren, setAttribute, type XmlElement } from './xml.js';

const EMU_PER_UNIT = 1587.5;
const BORDERS: Readonly<Record<PptTableSide, string>> = { left: 'a:lnL', right: 'a:lnR', top: 'a:lnT', bottom: 'a:lnB' };
const CELL_ORDER = [...Object.values(BORDERS), 'a:lnTlToBr', 'a:lnBlToTr', 'a:cell3D', 'a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill', 'a:headers', 'a:extLst'];
const SIDES = Object.keys(BORDERS) as PptTableSide[];

/** A table before and after an edit, with the session that reads each. */
interface State {
	session: EditSession;
	found: FoundShape;
	grid: TableGrid;
}
const lookOf = (line: PptNode): string => String(encodeNodes(line.children!.filter((node) => node.type !== OA.FSP && node.type !== OA.ChildAnchor)));

export function syncTable(past: { session: EditSession; found: FoundShape }, now: { session: EditSession; found: FoundShape }, persistId: number, copy: ShapeCopy, lineage: Lineage): void {
	const [old, next]: [State, State] = [past, now].map((state) => ({ ...state, grid: readTable(state.found) })) as [State, State];
	const table = child(child(child(copy.root, 'a:graphic'), 'a:graphicData'), 'a:tbl') ?? refuse('OOXML copy has no table');
	const lines = (): [XmlElement[], XmlElement[]] => [childrenNamed(table, 'a:tr'), childrenNamed(child(table, 'a:tblGrid') ?? table, 'a:gridCol')];
	const fits = ([r, c]: [XmlElement[], XmlElement[]]): boolean => r.length === old.grid.rows.length && c.length === old.grid.columns.length;
	if (!fits(lines())) collapse(table);
	const [rows, columns] = lines();
	const structure = ({ rows: r, columns: c, cells }: TableGrid): string => JSON.stringify([r.length, c.length, cells.map((cell) => [shapeIdOf(cell.shape), cell.row, cell.column, cell.rowSpan, cell.columnSpan])]);
	if (!fits([rows, columns])) refuse('The OOXML copy of the table has other rows or columns');
	if (structure(old.grid) !== structure(next.grid)) {
		const { steps, copies } = next.session.tableChanges.get(shapeIdOf(next.found.shape)) ?? refuse('The OOXML copy of a table cannot follow its new cells');
		restructure(table, steps, next.grid.rows, next.grid.columns);
		checkCells(table, next.grid);
		const texts = new Map(old.grid.cells.map((cell) => [shapeIdOf(cell.shape), cell]));
		for (const cell of next.grid.cells) {
			const was = texts.get(shapeIdOf(cell.shape));
			if (was && textOf(was) !== textOf(cell)) syncText(bodyAt(table, cell), [old, was], [next, cell], persistId);
		}
		restyleCells(table, old.grid, next.grid, copies);
		return;
	}
	const resize = (nodes: readonly XmlElement[], name: string, before: readonly number[], after: readonly number[]): void =>
		nodes.forEach((node, i) => {
			if (before[i] !== after[i]) setAttribute(node, name, Math.round(after[i]! * EMU_PER_UNIT));
		});
	resize(columns, 'w', old.grid.columns, next.grid.columns);
	resize(rows, 'h', old.grid.rows, next.grid.rows);
	next.grid.cells.forEach((cell, i) => {
		const was = old.grid.cells[i]!;
		const node = childrenNamed(rows[cell.row]!, 'a:tc')[cell.column] ?? refuse('The OOXML copy of the table has other cells');
		if (cell.diagonals.map(lookOf).join() !== was.diagonals.map(lookOf).join()) refuse('The OOXML copy of a table cannot follow lines across a cell');
		const settings = (): XmlElement => {
			const existing = child(node, 'a:tcPr');
			if (existing) return existing;
			const added = element('a:tcPr');
			placeChild(node, added, ['a:txBody', 'a:tcPr', 'a:extLst']);
			return added;
		};
		const props = changedProps(was.shape, cell.shape);
		if (props.some((id) => !isFill(id))) refuse('The OOXML copy of a table cannot follow this change of a cell');
		if (props.length) {
			const change = fillChange(next.session, cellShape(next.found, cell), (found) => lineage(found, persistId));
			writeFillXml(settings(), undefined, change, change.picture && copy.addPicture(change.picture.data), CELL_ORDER);
		}
		for (const side of SIDES) syncBorder(settings, side, old, was, next, cell, (found) => lineage(found, persistId));
		const [before, after] = [was, cell].map(({ shape }) => encodeNodes([childOf(shape, OA.ClientTextbox)].filter((box) => box !== undefined)));
		if (String(before) !== String(after)) syncText(child(node, 'a:txBody') ?? refuse('OOXML copy has no text body'), [old, was], [next, cell], persistId);
	});
}
const textOf = ({ shape }: TableCell): string => String(encodeNodes([childOf(shape, OA.ClientTextbox)].filter((box) => box !== undefined)));
const bodyAt = (table: XmlElement, { row, column }: TableCell): XmlElement => child(childrenNamed(childrenNamed(table, 'a:tr')[row]!, 'a:tc')[column], 'a:txBody') ?? refuse('OOXML copy has no text body');
const cellShape = (table: FoundShape, { shape }: { shape: PptNode }): FoundShape => ({ shape, unit: shape, parent: table.unit, groups: [table.shape, ...table.groups] });

function syncBorder(settings: () => XmlElement, side: PptTableSide, old: State, was: TableCell, next: State, cell: TableCell, lineage: (found: FoundShape) => ReturnType<Lineage>): void {
	const looks = (grid: TableGrid, target: TableCell): string[] => edgeLines(grid, target, side).map((line) => (line ? lookOf(line) : ''));
	const now = looks(next.grid, cell);
	if (looks(old.grid, was).join('|') === now.join('|')) return;
	if (new Set(now).size > 1) refuse('The OOXML copy of a table cannot follow a border that changes along a merged cell');
	const line = borderOf(next.grid, cell, side);
	const node = drawing(BORDERS[side], { w: 12700, cap: 'flat', cmpd: 'sng', algn: 'ctr' });
	if (!line) writeLineXml(node, undefined, { visible: false });
	else {
		const { visible, color, widthPoints, dash, opacity } = readLine(lineage(cellShape(next.found, { shape: line })).chain);
		writeLineXml(node, undefined, visible ? { color: color ?? refuse('OOXML copy cannot follow a computed colour'), widthPoints, dash, opacity } : { visible });
	}
	placeChild(settings(), node, CELL_ORDER);
}

/** What differs between two formats, as a change; a value that is gone becomes null. */
function difference<T extends object>(before: T, after: T, skip: readonly string[] = []): Partial<Record<keyof T, unknown>> | undefined {
	const change: Partial<Record<keyof T, unknown>> = {};
	for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof T & string>)
		if (!skip.includes(key) && JSON.stringify(before[key]) !== JSON.stringify(after[key])) change[key] = after[key] ?? null;
	return Object.keys(change).length ? change : undefined;
}
/** Write the text of a cell again. Runs keep the format of the first old one, apart from what differs in the binary text. */
function syncText(body: XmlElement, [old, was]: [State, TableCell], [next, cell]: [State, TableCell], persistId: number): void {
	const open = ({ session }: State, target: TableCell): TextTarget => locateText(session, { slideId: 0, persistId, shapeId: cellShapeId(target) }, false);
	const [source, target] = [open(old, was), open(next, cell)];
	if (target.body.fields().length || readTextLinks(next.session.document, target.body).length) refuse('The OOXML copy of a table cannot follow a cell with fields or links');
	const [before, after] = [new TextFormats(old.session, source), new TextFormats(next.session, target)];
	const paragraphs = childrenNamed(body, 'a:p');
	const first = paragraphs[0] ?? refuse('OOXML copy has no paragraph');
	const run = elements(first).find((item) => item.name === 'a:r');
	const model = child(run, 'a:rPr') ?? child(first, 'a:endParaRPr');
	const base = before.characters(0).direct;
	const old0 = before.paragraphs();
	const { text } = target.body;
	const format = (name: string, position: number): XmlElement => {
		const properties = model ? { ...cloneElement(model), name, head: name + model.head.slice(model.name.length) } : element(name);
		removeChildren(properties, ['a:hlinkClick', 'a:hlinkMouseOver']);
		const change = difference(base, after.characters(position).direct);
		if (change) writeCharacterXml(properties, change as PptCharacterChange);
		return properties;
	};
	const written = after.paragraphs().map((paragraph, index) => {
		const at = Math.min(index, paragraphs.length - 1);
		const settings = child(paragraphs[at], 'a:pPr');
		const properties = settings ? cloneElement(settings) : element('a:pPr');
		const change = difference(old0[Math.min(at, old0.length - 1)]!.direct, paragraph.direct);
		if (change) writeParagraphXml(properties, change as PptParagraphChange);
		const runs: XmlElement[] = [];
		for (let start = paragraph.start; start < paragraph.end; ) {
			const look = JSON.stringify(after.characters(start).direct);
			let end = start + 1;
			while (end < paragraph.end && text[start] !== '\v' && text[end] !== '\v' && JSON.stringify(after.characters(end).direct) === look) end++;
			const properties = format('a:rPr', start);
			runs.push(text[start] === '\v' ? element('a:br', {}, [properties]) : element('a:r', {}, [properties, element('a:t', {}, [escapeXml(text.slice(start, end))])]));
			start = end;
		}
		return element('a:p', {}, [...(settings || change ? [properties] : []), ...runs, ...(runs.length ? [] : [format('a:endParaRPr', paragraph.start)])]);
	});
	body.children = [...body.children.filter((item) => !isElement(item) || item.name !== 'a:p'), ...written];
}
