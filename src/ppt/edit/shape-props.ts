/**
 * OfficeArt property tables of one shape ([MS-ODRAW] 2.2.7-2.2.12, 2.3):
 * reading, changing and removing properties without disturbing the others.
 *
 * @module ppt/edit/shape-props
 */

import { PptParseError } from '../record-stream.js';
import { OA } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { atom, viewOf, type PptNode } from './record-node.js';
import { refuse } from './text-body.js';

export const PROP = {
	rotation: 4,
	textId: 128,
	nextShape: 138,
	pictureIndex: 260,
	fillType: 384,
	fillColor: 385,
	fillOpacity: 386,
	fillFlags: 447,
	lineColor: 448,
	lineOpacity: 449,
	lineWidth: 459,
	lineDash: 462,
	lineFlags: 511,
	masterShape: 769,
	name: 896,
	/** OOXML package that newer PowerPoint versions prefer over the binary shape. */
	metroBlob: 937,
} as const;

const OA_SECONDARY_FOPT = 0xf121;
const TABLES: readonly number[] = [OA.FOPT, OA_SECONDARY_FOPT, OA.TertiaryFOPT];

interface Property {
	/** Identifier with the fBid (0x4000) and fComplex (0x8000) bits. */
	op: number;
	value: number;
	complex?: Uint8Array;
}

function readTable(node: PptNode): Property[] {
	const data = node.data;
	if (!data || node.version !== 3 || node.instance * 6 > data.length)
		throw new PptParseError('Invalid shape property table');
	const view = viewOf(data);
	const properties: Property[] = [];
	let complexAt = node.instance * 6;
	for (let i = 0; i < node.instance; i++) {
		const op = view.getUint16(i * 6, true);
		const value = view.getUint32(i * 6 + 2, true);
		const property: Property = { op, value };
		if (op & 0x8000) {
			if (value > data.length - complexAt)
				throw new PptParseError('Shape complex property exceeds record');
			property.complex = data.subarray(complexAt, complexAt + value);
			complexAt += value;
		}
		properties.push(property);
	}
	// Some writers leave array headers out of the declared size; rewriting
	// such a table would move the bytes that follow.
	if (complexAt !== data.length) refuse('Shape property table has an ambiguous payload');
	return properties;
}
function writeTable(node: PptNode, properties: readonly Property[]): void {
	const w = new ByteWriter();
	for (const property of properties) w.u16(property.op).u32(property.value);
	for (const property of properties) if (property.complex) w.bytes(property.complex);
	node.data = w.toBytes();
	node.instance = properties.length;
}
const tablesOf = (shape: PptNode): PptNode[] =>
	shape.children!.filter((child) => TABLES.includes(child.type));

/** Values of a property in every table that states it. */
export function getProps(shape: PptNode, id: number): number[] {
	const values: number[] = [];
	for (const table of tablesOf(shape)) {
		const data = table.data;
		if (!data || table.instance * 6 > data.length) continue;
		const view = viewOf(data);
		for (let i = 0; i < table.instance; i++)
			if ((view.getUint16(i * 6, true) & 0x3fff) === id) values.push(view.getUint32(i * 6 + 2, true));
	}
	return values;
}
/** Value of a simple property, or undefined when the shape does not set it. */
export const getProp = (shape: PptNode, id: number): number | undefined => getProps(shape, id)[0];
export function getComplexProp(shape: PptNode, id: number): Uint8Array | undefined {
	for (const table of tablesOf(shape)) {
		const found = readTable(table).find((property) => (property.op & 0x3fff) === id);
		if (found?.complex) return found.complex;
	}
	return undefined;
}

/**
 * Set simple properties; `undefined` removes one so that it is inherited. A
 * boolean group can continue in a second table, which is left alone.
 */
export function setProps(shape: PptNode, changes: ReadonlyMap<number, number | undefined>): void {
	const pending = new Map(changes);
	for (const table of tablesOf(shape)) {
		const properties = readTable(table);
		let touched = false;
		const next = properties.flatMap((property) => {
			const id = property.op & 0x3fff;
			const value = changes.get(id);
			if (!changes.has(id) || (value !== undefined && !pending.has(id))) return [property];
			touched = true;
			pending.delete(id);
			return value === undefined ? [] : [{ op: id | (property.op & 0x4000), value: value >>> 0 }];
		});
		if (!touched) continue;
		if (next.length || table.type === OA.FOPT) writeTable(table, next);
		else shape.children = shape.children!.filter((child) => child !== table);
	}
	const added = [...pending].filter((entry) => entry[1] !== undefined);
	if (!added.length) return;
	let table = shape.children!.find((child) => child.type === OA.FOPT);
	if (!table) {
		table = atom(OA.FOPT, new Uint8Array(), 0, 3);
		const fsp = shape.children!.findIndex((child) => child.type === OA.FSP);
		shape.children!.splice(fsp + 1, 0, table);
	}
	const properties = readTable(table);
	for (const [id, value] of added) properties.push({ op: id, value: value! >>> 0 });
	properties.sort((a, b) => (a.op & 0x3fff) - (b.op & 0x3fff));
	writeTable(table, properties);
}

/** Set a complex property such as the UTF-16 shape name. */
export function setComplexProp(shape: PptNode, id: number, complex: Uint8Array): void {
	setProps(shape, new Map([[id, undefined]]));
	setProps(shape, new Map([[id, 0]]));
	const table = shape.children!.find((child) => child.type === OA.FOPT)!;
	writeTable(
		table,
		readTable(table).map((property) =>
			(property.op & 0x3fff) === id
				? { op: id | 0x8000, value: complex.length, complex }
				: property,
		),
	);
}

export const hasMirror = (shape: PptNode): boolean => getProp(shape, PROP.metroBlob) !== undefined;
export function removeMirror(shape: PptNode): void {
	setProps(shape, new Map([[PROP.metroBlob, undefined]]));
}
