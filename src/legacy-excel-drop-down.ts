/**
 * The arrows of filters and of page fields in pivot tables, which are drawing objects.
 *
 * @module legacy-excel-drop-down
 */
import { XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { ByteWriter, rec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { atom, container } from './ppt/edit/record-node.js';
import { OA } from './ppt/record-types.js';

const DROP_DOWN = 0x14;
/** Shape properties: not to be changed by hand, no line, printed with the sheet. */
const PROPERTIES = [
	[0x7f, 0x01040104],
	[0xbf, 0x00080008],
	[0x1ff, 0x00080000],
	[0x3bf, 0x00020000],
] as const;

export interface XlsDropDown {
	/** `LbsData.lct`: 1 for a page field, 3 for a filter. */
	kind: 1 | 3;
	/** Whether the column is filtered at the moment. */
	filtered?: boolean;
}

/** Put an arrow over a cell and return its object id. */
export function addDropDown(
	editor: XlsWorkbookEditor,
	tab: number,
	row: number,
	col: number,
	{ kind, filtered = false }: XlsDropDown,
): number {
	const group = new XlsDrawingGroup(editor.stream.globals);
	const drawing = new XlsDrawing(editor.sheet(tab).records);
	const shape = group.reserve(drawing);
	const id = drawing.newObjectId();
	const properties = new ByteWriter();
	for (const [key, value] of PROPERTIES) properties.u16(key).u32(value);
	const anchor = new ByteWriter().u16(1);
	for (const value of [col, 0, row, 0, col + 1, 0, row + 1, 0]) anchor.u16(value);
	const node = container(OA.SpContainer, [
		atom(OA.FSP, new ByteWriter().u32(shape).u32(0x0a00).done(), 201, 2),
		atom(OA.FOPT, properties.done(), PROPERTIES.length, 3),
		atom(OA.ClientAnchor, anchor.done()),
		atom(OA.ClientData, new Uint8Array()),
	]);
	const object = new ByteWriter().u16(0x15).u16(0x12).u16(DROP_DOWN).u16(id).u16(0x2101).bytes(new Uint8Array(12));
	// `Sbs`: a scroll bar from 0 to 100 that is not drawn yet.
	object.u16(0x0c).u16(0x14).bytes(new Uint8Array(8));
	for (const value of [0x64, 1, 0x0a, 0, 0x10, 1]) object.u16(value);
	// `LbsData`: no formulas and no lines; a drop-down of eight lines.
	object.u16(0x13).u16(0x1fee).u16(0).u16(0).u16(0).u16(0x01 | (kind << 8)).u16(0);
	object.u16(filtered ? 0x0a : 0x02).u16(8).u16(0).u16(0).u16(0);
	drawing.add(node, shape, [rec(0x005d, object.done())]);
	drawing.write();
	group.write();
	return id;
}
