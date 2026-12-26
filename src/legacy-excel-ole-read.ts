/**
 * Reads the OLE objects of a worksheet: embedded and linked files, ActiveX
 * controls and linked pictures of cells. Each is a picture whose `OBJ` says
 * where its data is.
 *
 * @module legacy-excel-ole-read
 */
import type { XlsAnchor } from './legacy-excel-anchor.js';
import { objectType, type DrawingShape, type XlsDrawingGroup } from './legacy-excel-drawing.js';
import { FT, objectParts, pictureSource } from './legacy-excel-object-record.js';
import { OleLinkTable } from './legacy-excel-ole-links.js';
import { describeObject, objectFormulaText, type ShapeContext, type ShapeIndex } from './legacy-excel-shape-read.js';
import { objectStorageName } from './legacy-excel-storages.js';
import { ByteWriter, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

export type XlsOleObjectKind = 'embedded' | 'linked' | 'activeX' | 'camera';

/** An OLE object on a worksheet. */
export interface XlsOleObject {
	/** Object id, unique on its sheet. */
	id: number;
	/** `camera` is a picture of a cell range that Excel keeps up to date. */
	kind: XlsOleObjectKind;
	name?: string;
	/** Alternative text. */
	description?: string;
	hidden: boolean;
	/** Missing for an object in a group. */
	anchor?: XlsAnchor;
	/** Id of the group the object is in. */
	groupId?: number;
	/** Class of the object, such as `Excel.Sheet.8` or `Forms.CommandButton.1`. */
	progId?: string;
	/** Shown as an icon instead of its contents. */
	icon: boolean;
	/** Storage in the file that holds the embedded data. */
	storage?: string;
	/** Source of a linked object, or the cells a camera picture shows. */
	formula?: string;
	/** File a linked object shows. */
	path?: string;
	/** Part of that file, such as `Sheet1!R1C1:R2C2` or a bookmark; missing for a whole file. */
	part?: string;
	/** Whether Excel updates a linked object by itself. */
	autoUpdate?: boolean;
	/** Cell an ActiveX control is linked to. */
	linkedCell?: string;
	/** Cells with the items of an ActiveX list. */
	listRange?: string;
	/** Macro that runs when the object is clicked. */
	macro?: string;
}

export const OLE_FLAGS = { linked: 0x02, icon: 0x08, control: 0x10, stream: 0x20, camera: 0x80 } as const;

const flagsOf = ({ obj }: DrawingShape): number => {
	const data = objectParts(obj!.data)?.find((part) => part.ft === FT.pictureFlags)?.data;
	return data && data.length >= 2 ? viewOf(data).getUint16(0, true) : 0;
};

/** Whether an object is a picture that stands for something else. */
export const isOleObject = ({ obj }: DrawingShape): boolean =>
	objectType(obj) === 0x08 && objectParts(obj!.data)?.some((part) => part.ft === FT.pictureFormula) === true;

/** Formula of an object with data in the file: a token that stands for the data, then its class. */
export function classFormula(progId: string): Uint8Array {
	const formula = new ByteWriter().u16(5).u32(0).u8(0x02).u32(0).u8(3).u8(progId.length).u8(0).u8(0).chars(progId, false);
	if (formula.length & 1) formula.u8(0);
	return new ByteWriter().u16(formula.length).bytes(formula.done()).done();
}

/** Where the data of an object is: a storage of its own, or a part of the controls stream. */
export function oleData(shape: DrawingShape): { number: number; at: number } | { position: number; size: number; at: number } | undefined {
	const { data } = shape.obj!;
	const source = isOleObject(shape) ? pictureSource(data) : undefined;
	if (source?.location === undefined) return undefined;
	const number = viewOf(data).getUint32(source.location, true);
	if (source.size === undefined) return { number, at: source.location };
	return { position: number, size: viewOf(data).getUint32(source.size, true), at: source.location };
}

const tables = new WeakMap<XlsDrawingGroup, OleLinkTable>();
/** The links of a workbook that is read; its drawing group is made once for all sheets. */
function linksOf(group: XlsDrawingGroup): OleLinkTable {
	const known = tables.get(group) ?? new OleLinkTable(group.globals);
	tables.set(group, known);
	return known;
}

export function describeOleObject(shape: DrawingShape, index: ShapeIndex, context: ShapeContext): XlsOleObject {
	const obj = shape.obj!;
	const flags = flagsOf(shape);
	const source = pictureSource(obj.data);
	const data = oleData(shape);
	const groupId = index.groupOf(shape);
	const link = data ? undefined : linksOf(context.group).find(obj.data);
	const texts = {
		formula: data || link ? undefined : objectFormulaText(obj, 'picture', context),
		linkedCell: objectFormulaText(obj, 'link', context),
		listRange: objectFormulaText(obj, 'list', context),
		macro: objectFormulaText(obj, 'macro', context),
	};
	const progId = source?.className ?? link?.progId;
	const kind = flags & OLE_FLAGS.control ? 'activeX' : data ? 'embedded' : flags & OLE_FLAGS.linked ? 'linked' : 'camera';
	return {
		...describeObject(shape),
		kind,
		...(groupId === undefined ? {} : { groupId }),
		...(progId ? { progId } : {}),
		icon: (flags & OLE_FLAGS.icon) !== 0,
		...(data && 'number' in data ? { storage: objectStorageName(data.number) } : {}),
		...(link ? { path: link.path, ...(link.part === undefined ? {} : { part: link.part }), autoUpdate: link.autoUpdate } : {}),
		...Object.fromEntries(Object.entries(texts).filter(([, value]) => value !== undefined)),
	};
}

/** Numbers of the storages that objects of these sheets use. */
export function usedStorages(sheets: Iterable<{ records: readonly XlsRec[] }>): Set<number> {
	const used = new Set<number>();
	for (const { records } of sheets)
		for (const { op, data } of records) {
			const source = op === 0x005d ? pictureSource(data) : undefined;
			if (source?.location !== undefined && source.size === undefined)
				used.add(viewOf(data).getUint32(source.location, true));
		}
	return used;
}
