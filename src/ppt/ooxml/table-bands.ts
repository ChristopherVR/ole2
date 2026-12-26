/**
 * Look of the cells after rows or columns have changed. The table style gives the
 * first and last lines and every other one a look of their own, so a cell can get
 * another look only because its position changed. The copy names the style; the
 * binary records take the new look from a cell that had that part before.
 *
 * @module ppt/ooxml/table-bands
 */

import { OA } from '../record-types.js';
import { childOf, type PptNode } from '../edit/record-node.js';
import { getProp, propertyTexts, setProps } from '../edit/shape-props.js';
import { shapeIdOf } from '../edit/shape-tree.js';
import { bodyOf, type TableCell, type TableGrid } from '../edit/tables.js';
import type { CfProps } from '../edit/text-props.js';
import { attribute, child, type XmlElement } from './xml.js';

const FILL = Array.from({ length: 447 - 384 + 1 }, (_, i) => 384 + i);
/** Text looks that table styles state. */
const TEXT = [['style', 0xffff], ['color', 1 << 18]] as const;

/** Part of the style that a position belongs to. */
function partsOf(table: XmlElement, { rows, columns }: TableGrid): (cell: TableCell) => string {
	const settings = child(table, 'a:tblPr');
	const on = (name: string): boolean => ['1', 'true'].includes((settings && attribute(settings, name)) ?? '');
	const part = (at: number, count: number, first: boolean, last: boolean, banded: boolean): string => (first && at === 0 ? 'first' : last && at === count - 1 ? 'last' : banded ? String((at - (first ? 1 : 0)) % 2) : 'body');
	return ({ row, column }) => `${part(row, rows.length, on('firstRow'), on('lastRow'), on('bandRow'))}|${part(column, columns.length, on('firstCol'), on('lastCol'), on('bandCol'))}`;
}
const fillOf = (shape: PptNode): string => {
	const texts = propertyTexts(shape);
	return FILL.map((id) => texts.get(id) ?? '').join();
};
/** Simple values only: a picture or a gradient with stops is never the look of a built-in style. */
const plain = (shape: PptNode): boolean => ![...propertyTexts(shape)].some(([id, text]) => id >= 384 && id <= 447 && text.split(':')[2] !== ';');

export function restyleCells(table: XmlElement, old: TableGrid, next: TableGrid, copies: ReadonlyMap<number, number>): void {
	const [before, after] = [partsOf(table, old), partsOf(table, next)];
	const models = new Map<string, TableCell>();
	for (const cell of old.cells) if (!models.has(before(cell))) models.set(before(cell), cell);
	const known = new Map(old.cells.map((cell) => [shapeIdOf(cell.shape), cell]));
	for (const cell of next.cells) {
		const target = models.get(after(cell));
		const id = shapeIdOf(cell.shape);
		const was = known.get(copies.get(id) ?? id);
		const source = was && models.get(before(was));
		if (!target || !source || source === target || !plain(target.shape) || !plain(cell.shape)) continue;
		if (fillOf(cell.shape) === fillOf(source.shape)) setProps(cell.shape, new Map(FILL.map((id) => [id, getProp(target.shape, id)])));
		const [from, to, body] = [source, target, cell].map(({ shape }) => (childOf(shape, OA.ClientTextbox) ? bodyOf(shape) : undefined));
		if (!from || !to || !body) continue;
		const [plainLook, newLook] = [from.cf[0]!.cf, to.cf[0]!.cf];
		body.cf = body.cf.map((run) => ({ ...run, cf: restyled(run.cf, plainLook, newLook) }));
		body.commit();
	}
}
function restyled(cf: CfProps, from: CfProps, to: CfProps): CfProps {
	const next = { ...cf };
	for (const [name, bits] of TEXT) {
		if (cf[name] !== from[name] || (cf.mask & bits) !== (from.mask & bits)) continue;
		next.mask = (next.mask & ~bits) | (to.mask & bits);
		if (to[name] === undefined) delete next[name];
		else next[name] = to[name];
	}
	return next;
}
