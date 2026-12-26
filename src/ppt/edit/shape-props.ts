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
	protection: 127,
	textId: 128,
	marginLeft: 129,
	marginTop: 130,
	marginRight: 131,
	marginBottom: 132,
	textAnchor: 135,
	textFlow: 136,
	nextShape: 138,
	textFlags: 191,
	cropTop: 256,
	cropBottom: 257,
	cropLeft: 258,
	cropRight: 259,
	pictureIndex: 260,
	pictureFlags: 319,
	adjustment: 327,
	fillType: 384,
	fillColor: 385,
	fillOpacity: 386,
	fillBackColor: 387,
	fillBackOpacity: 388,
	fillPicture: 390,
	fillAngle: 395,
	fillFocus: 396,
	fillToLeft: 397,
	fillToTop: 398,
	fillToRight: 399,
	fillToBottom: 400,
	fillStops: 407,
	fillFlags: 447,
	lineColor: 448,
	lineOpacity: 449,
	linePicture: 453,
	lineWidth: 459,
	lineDash: 462,
	startArrow: 464,
	endArrow: 465,
	startArrowWidth: 466,
	startArrowLength: 467,
	endArrowWidth: 468,
	endArrowLength: 469,
	lineFlags: 511,
	masterShape: 769,
	connectorStyle: 771,
	name: 896,
	description: 897,
	shapeFlags: 959,
	/** OOXML package that newer PowerPoint versions prefer over the binary shape. */
	metroBlob: 937,
	tableFlags: 927,
	tableRowHeights: 928,
} as const;

/** Properties whose value is a picture store index and need the fBid bit. */
const BLIP_PROPS: ReadonlySet<number> = new Set([
	PROP.pictureIndex,
	PROP.fillPicture,
	PROP.linePicture,
]);
/** Vertices, segments, connection sites, guides, inscribe boxes, stops, dashes and wrap points. */
export const ARRAY_PROPS: ReadonlySet<number> = new Set([325, 326, 337, 338, 341, 342, 343, 407, 463, 899]);

/**
 * Size of a complex property. PowerPoint declares some arrays without their
 * six byte header ([MS-ODRAW] 2.2.51 IMsoArray), which the elements reveal.
 */
export function complexSize(view: DataView, id: number, at: number, declared: number, end: number): number {
	if (!ARRAY_PROPS.has(id) || declared === 0 || at + declared + 6 > end) return declared;
	const size = view.getUint16(at + 4, true);
	return view.getUint16(at, true) * (size === 0xfff0 ? 4 : size) === declared ? declared + 6 : declared;
}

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
			const size = complexSize(view, op & 0x3fff, complexAt, value, data.length);
			if (size > data.length - complexAt)
				throw new PptParseError('Shape complex property exceeds record');
			property.complex = data.subarray(complexAt, complexAt + size);
			complexAt += size;
		}
		properties.push(property);
	}
	// Rewriting a table that is not fully understood could move other bytes.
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
	// In a damaged file a shape, or the record with the defaults of all shapes, can say that it holds no others.
	(shape.children ?? refuse('Drawing record is damaged')).filter((child) => TABLES.includes(child.type));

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
/** Every stated property as comparable text, by identifier. */
export function propertyTexts(shape: PptNode): Map<number, string> {
	const texts = new Map<number, string>();
	for (const table of tablesOf(shape))
		for (const { op, value, complex } of readTable(table)) texts.set(op & 0x3fff, `${texts.get(op & 0x3fff) ?? ''}${op}:${value}:${complex?.join() ?? ''};`);
	return texts;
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
	for (const [id, value] of added) properties.push({ op: BLIP_PROPS.has(id) ? id | 0x4000 : id, value: value! >>> 0 });
	properties.sort((a, b) => (a.op & 0x3fff) - (b.op & 0x3fff));
	writeTable(table, properties);
}

/** UTF-16 text of a complex string property, without its terminator. */
export function getTextProp(shape: PptNode, id: number): string | undefined {
	const data = getComplexProp(shape, id);
	if (!data) return undefined;
	const view = viewOf(data);
	let text = '';
	for (let at = 0; at + 1 < data.length; at += 2) {
		const code = view.getUint16(at, true);
		if (!code) break;
		text += String.fromCharCode(code);
	}
	return text;
}
export function setTextProp(shape: PptNode, id: number, text: string): void {
	setComplexProp(shape, id, new ByteWriter().utf16(`${text}\0`).toBytes());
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
