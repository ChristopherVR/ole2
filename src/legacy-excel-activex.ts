/**
 * ActiveX controls of Microsoft Forms on a worksheet. The state of every control
 * is a part of the `Ctls` stream: the class identifier, then the data of the
 * control ([MS-OFORMS]). The `OBJ` of the control has the position and size of
 * its part, the class name, the linked cell and the range with list items.
 *
 * @module legacy-excel-activex
 */
import { art, objectId, type DrawingShape } from './legacy-excel-drawing.js';
import { writeControls } from './legacy-excel-control-data.js';
import type { ControlCells } from './legacy-excel-control-edit.js';
import { DrawingEdit, objectRecord, parseImage, type XlsObjectInput } from './legacy-excel-object-edit.js';
import { ObjectParts, objectFormula, objectTokens } from './legacy-excel-object-parts.js';
import { FT, objectParts, pictureSource } from './legacy-excel-object-record.js';
import { pictureIndex, PICTURE_OBJECT, shapeName } from './legacy-excel-object-read.js';
import { classFormula, isOleObject, OLE_FLAGS, oleData } from './legacy-excel-ole-read.js';
import { addShape } from './legacy-excel-shape-edit.js';
import { frameOf } from './legacy-excel-shape-frame.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCellValue } from './legacy-excel-workbook-types.js';
import {
	changeControl,
	controlClass,
	controlType,
	drawControl,
	isControlType,
	newControl,
	readControl,
	type PptControl,
	type PptControlChange,
	type PptControlType,
} from './ppt/edit/form-controls.js';
import { PROP, setProps } from './ppt/edit/shape-props.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';

export type XlsActiveXType = PptControlType;
/** What a control shows and holds. */
export type XlsActiveXControl = PptControl;
export interface XlsActiveXInput extends PptControlChange {
	/** Cell that holds the value of the control, such as `$B$2` or `Data!$B$2`; `null` removes it. */
	linkedCell?: string | null;
	/** Cells with the items of a list or combo box; `null` removes them. */
	listRange?: string | null;
}

const CLASS_SIZE = 16;
/** Units of the shared control code for each point. */
const UNITS = 8;
const SIZES: Partial<Record<XlsActiveXType, readonly [width: number, height: number]>> = {
	commandButton: [72, 24],
	listBox: [96, 60],
	spinButton: [13.5, 27],
	scrollBar: [13.5, 72],
	image: [72, 72],
};
const LISTS: readonly XlsActiveXType[] = ['comboBox', 'listBox'];
const GROUPED: readonly XlsActiveXType[] = ['checkBox', 'optionButton'];
const WITHOUT_CELL: readonly XlsActiveXType[] = ['commandButton', 'label', 'image'];

/** Run the shared control code, reporting its refusals as those of a workbook. */
function forms<T>(run: () => T, reason = 'invalid-control-settings'): T {
	try {
		return run();
	} catch (error) {
		if (error instanceof PptEditRefusal) refuse(reason);
		throw error;
	}
}
const hexBytes = (hex: string): Uint8Array => Uint8Array.from(hex.match(/../g)!, (byte) => parseInt(byte, 16));

/** Type and state of the control in one part of the controls stream; undefined for a control of another library. */
export function readActiveX(progId: string | undefined, part: Uint8Array): XlsActiveXControl | undefined {
	const type = controlType(progId);
	if (!type || part.length < CLASS_SIZE) return undefined;
	try {
		return readControl(type, part.subarray(CLASS_SIZE));
	} catch (error) {
		if (error instanceof PptEditRefusal) return undefined;
		throw error;
	}
}

const splitInput = ({ linkedCell, listRange, ...state }: XlsActiveXInput) => ({ cells: { linkedCell, listRange }, state });
type Cells = ReturnType<typeof splitInput>['cells'];

/** The optional ends of `FtPictFmla`: no licence key, linked cell and list range. */
function keyData(edit: DrawingEdit, type: XlsActiveXType, cells: Cells, old: { link?: Uint8Array; list?: Uint8Array } = {}): Uint8Array {
	const { linkedCell, listRange } = cells;
	if (typeof linkedCell === 'string' && WITHOUT_CELL.includes(type)) refuse('control-has-no-linked-cell');
	if (typeof listRange === 'string' && !LISTS.includes(type)) refuse('control-has-no-list');
	const part = (text: string | null | undefined, before: Uint8Array | undefined, area: boolean): Uint8Array =>
		objectFormula(text === undefined ? before : text === null ? undefined : objectTokens(edit.editor, edit.tab, text, area));
	return new ByteWriter().bytes(part(linkedCell, old.link, false)).bytes(part(listRange, old.list, true)).done();
}

function setPicture(edit: DrawingEdit, shape: DrawingShape, control: XlsActiveXControl): void {
	const frame = frameOf(shape, edit.grid) ?? { width: 96, height: 24 };
	const picture = parseImage(forms(() => drawControl(control, Math.max(1, frame.width), Math.max(1, frame.height))));
	edit.drop(pictureIndex(shape.node));
	const index = edit.group.addPicture(picture);
	art(() => setProps(shape.node, new Map([[PROP.pictureIndex, index]])));
}

/** Put the value of a control in its linked cell. */
function writeCell(edit: DrawingEdit, shape: DrawingShape, control: XlsActiveXControl, cells: ControlCells): void {
	const link = pictureSource(shape.obj!.data)?.key?.find((item) => item.role === 'link');
	const value: XlsCellValue | undefined = control.checked ?? control.value ?? control.text;
	if (!link || value === undefined) return;
	const target = cellOf(edit, shape.obj!.data.subarray(link.start, link.start + link.length));
	if (target) cells.write(...target, value);
}
function cellOf(edit: DrawingEdit, rgce: Uint8Array): [sheet: number, row: number, col: number] | undefined {
	const view = viewOf(rgce);
	const base = rgce[0]! & 0x1f;
	if (base === 0x04) return [edit.tab, view.getUint16(1, true), view.getUint16(3, true) & 0xff];
	if (base !== 0x1a) return undefined;
	const { references } = edit.editor;
	const ixti = view.getUint16(1, true);
	const xti = references.xtis()[ixti];
	return references.selfXtis().has(ixti) && xti && xti.first === xti.last && xti.first < 0xfffe
		? [xti.first, view.getUint16(3, true), view.getUint16(5, true) & 0xff]
		: undefined;
}

export function insertActiveX(
	editor: XlsWorkbookEditor,
	tab: number,
	type: XlsActiveXType,
	input: XlsActiveXInput & XlsObjectInput,
	cells: ControlCells,
): number {
	if (typeof type !== 'string' || !isControlType(type)) refuse('unknown-control-type');
	const { row, col, offsetX, offsetY, width, height, to, placement, name, description, ...own } = input;
	const { cells: ranges, state } = splitInput(own);
	const edit = new DrawingEdit(editor, tab);
	const { name: className, clsid } = controlClass(type);
	const [usualWidth, usualHeight] = SIZES[type] ?? [96, 24];
	const formula = classFormula(`Forms.${className}.1`);
	const key = keyData(edit, type, ranges);
	const source = new ByteWriter().bytes(formula).u32(0).u32(0).u32(0).bytes(key).done();
	const shape = addShape(edit, {
		type: 201,
		input: { row, col, offsetX, offsetY, width, height, to, placement, name: name ?? controlName(edit, className), description },
		natural: { width: usualWidth, height: usualHeight },
		label: className,
		props: PROPS,
		obj: (id) => {
			const record = objectRecord(
				PICTURE_OBJECT,
				id,
				new ByteWriter()
					.u16(FT.pictureFormat)
					.u16(2)
					.u16(2)
					.u16(FT.pictureFlags)
					.u16(2)
					.u16(1 | OLE_FLAGS.control | OLE_FLAGS.stream)
					.u16(FT.pictureFormula)
					.u16(source.length)
					.bytes(source),
			);
			viewOf(record.data).setUint16(8, 0x2011, true);
			return record;
		},
	});
	const frame = frameOf(shape, edit.grid)!;
	// Excel groups the option buttons of a sheet by its name.
	const groupName = GROUPED.includes(type) ? editor.references.sheetNames()[tab]! : undefined;
	const data = forms(() => newControl(type, frame.width * UNITS, frame.height * UNITS, { ...(groupName ? { groupName } : {}), ...state }));
	const control = forms(() => readControl(type, data));
	setPicture(edit, shape, control);
	writeCell(edit, shape, control, cells);
	edit.finish();
	writeControls(editor, new Map([[shape.obj!, new ByteWriter().bytes(hexBytes(clsid)).bytes(data).done()]]));
	return objectId(shape.obj!);
}
/** As in native files: no rotation or grouping by text, automatic colours, and a line that is not drawn. */
const PROPS: ReadonlyArray<readonly [number, number]> = [
	[127, 0x01000100],
	[133, 1],
	[139, 2],
	[191, 0x001a0008],
	[385, 0x08000040],
	[387, 0x08000041],
	[447, 0x00100000],
	[448, 0x08000041],
	[459, 1],
	[511, 0x00080000],
	[575, 0x00020000],
];
/** `CheckBox1`, `CheckBox2`: macros know a control by its name. */
function controlName(edit: DrawingEdit, className: string): string {
	const used = new Set(edit.drawing.shapes().map(({ node }) => shapeName(node)?.toLowerCase()));
	for (let number = 1; ; number++) if (!used.has(`${className}${number}`.toLowerCase())) return `${className}${number}`;
}

export function setActiveX(editor: XlsWorkbookEditor, tab: number, id: number, input: XlsActiveXInput, cells: ControlCells): void {
	const edit = new DrawingEdit(editor, tab);
	const shape = edit.find(id, isOleObject);
	const record = shape.obj!;
	const source = pictureSource(record.data);
	const type = controlType(source?.className);
	const place = oleData(shape);
	const controls = editor.storages.controls();
	if (!type || !place || !('position' in place)) refuse('object-is-not-a-forms-control');
	if (!controls || place.position + place.size > controls.length || place.size < CLASS_SIZE) refuse('control-data-is-missing');
	const part = controls.subarray(place.position, place.position + place.size);
	const { cells: ranges, state } = splitInput(input);
	const old = forms(() => readControl(type, part.subarray(CLASS_SIZE)), 'control-state-not-supported');
	const data = Object.values(state).some((value) => value !== undefined)
		? forms(() => changeControl(type, part.subarray(CLASS_SIZE), state))
		: part.subarray(CLASS_SIZE);
	if (ranges.linkedCell !== undefined || ranges.listRange !== undefined) {
		const parts = new ObjectParts(shape);
		const at = objectParts(record.data)!.find((item) => item.ft === FT.pictureFormula)!.at + 4;
		// The class, place and licence of the control stay as they are.
		const keyAt = source!.size! + 4;
		const head = record.data.slice(at, keyAt + 4 + viewOf(record.data).getUint32(keyAt, true));
		const tokens = (role: 'link' | 'list') => {
			const found = source!.key?.find((item) => item.role === role);
			return found && record.data.slice(found.start, found.start + found.length);
		};
		const [link, list] = [tokens('link'), tokens('list')];
		const key = keyData(edit, type, ranges, { ...(link ? { link } : {}), ...(list ? { list } : {}) });
		parts.set(FT.pictureFormula, new ByteWriter().bytes(head).bytes(key).done());
		parts.write();
	}
	const control = forms(() => readControl(type, data));
	if (JSON.stringify(old) !== JSON.stringify(control)) setPicture(edit, shape, control);
	writeCell(edit, shape, control, cells);
	edit.finish();
	writeControls(editor, new Map([[shape.obj!, new ByteWriter().bytes(part.subarray(0, CLASS_SIZE)).bytes(data).done()]]));
}
