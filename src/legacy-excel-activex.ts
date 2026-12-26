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
import { DrawingEdit, naturalSize, objectRecord, officeImage, parseImage, type XlsObjectInput } from './legacy-excel-object-edit.js';
import { ObjectParts, objectFormula, objectTokens } from './legacy-excel-object-parts.js';
import { FT, objectParts, pictureSource } from './legacy-excel-object-record.js';
import { pictureIndex, PICTURE_OBJECT, shapeName } from './legacy-excel-object-read.js';
import { classFormula, isOleObject, OLE_FLAGS, oleData } from './legacy-excel-ole-read.js';
import { objectStorageName } from './legacy-excel-storages.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';
import { addShape } from './legacy-excel-shape-edit.js';
import { frameOf } from './legacy-excel-shape-frame.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type { XlsCellValue } from './legacy-excel-workbook-types.js';
import {
	changeControl,
	controlClass,
	controlSize,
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
	showImage(edit, shape, parseImage(forms(() => drawControl(control, Math.max(1, frame.width), Math.max(1, frame.height)))));
}
function showImage(edit: DrawingEdit, shape: DrawingShape, picture: ReturnType<typeof parseImage>): void {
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
	const [usualWidth, usualHeight] = controlSize(type);
	const source = new ByteWriter().bytes(classFormula(`Forms.${className}.1`)).u32(0).u32(0).u32(0).bytes(keyData(edit, type, ranges)).done();
	const shape = placeControl(
		edit,
		className,
		{ row, col, offsetX, offsetY, width, height, to, placement, name, description },
		{ width: usualWidth, height: usualHeight },
		source,
	);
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

/** A control of another library. Its state is in a form that only the control itself knows. */
export interface XlsCustomActiveXInput {
	/** Name of the class, such as `MSComctlLib.Slider.2`. */
	progId: string;
	/** Class identifier, such as `{F08DF954-8592-11D1-B16A-00C0F0283628}`. */
	classId: string;
	/** What the control writes in a stream (`IPersistStreamInit`), or as a compound file (`IPersistStorage`). */
	state: Uint8Array;
	/** `storage` for a compound file; `stream` unless given. */
	kind?: 'stream' | 'storage';
	/** Key of a control that needs a licence to run. */
	licenceKey?: string;
	/** Picture to show until Excel draws the control. */
	preview: Uint8Array;
	/** Cell that holds the value of the control. */
	linkedCell?: string;
	/** Cells with the items of a list. */
	listRange?: string;
}
/** The stored state of an ActiveX control. */
export interface XlsActiveXState {
	classId: string;
	state: Uint8Array;
	/** Whether the control writes a stream of bytes or a compound file with several streams. */
	kind: 'stream' | 'storage';
	licenceKey?: string;
}

const CLASS_ID = /^\{?([\da-f]{8})-([\da-f]{4})-([\da-f]{4})-([\da-f]{4})-([\da-f]{12})\}?$/i;
const MAX_STATE = 0x4000000;
/** The first three groups of a class identifier are little-endian numbers. */
function classBytes(classId: string): Uint8Array {
	const groups = CLASS_ID.exec(typeof classId === 'string' ? classId : '')?.slice(1) ?? refuse('invalid-class-id');
	const bytes = groups.map(hexBytes);
	return new ByteWriter().bytes(bytes[0]!.reverse()).bytes(bytes[1]!.reverse()).bytes(bytes[2]!.reverse()).bytes(bytes[3]!).bytes(bytes[4]!).done();
}
function classText(bytes: Uint8Array): string {
	const hex = (part: Uint8Array): string => Array.from(part, (byte) => byte.toString(16).padStart(2, '0')).join('').toUpperCase();
	const back = (from: number, to: number): string => hex(bytes.slice(from, to).reverse());
	return `{${back(0, 4)}-${back(4, 6)}-${back(6, 8)}-${hex(bytes.subarray(8, 10))}-${hex(bytes.subarray(10, 16))}}`;
}
function storageOf(file: Uint8Array, rootClsid: Uint8Array): Uint8Array {
	try {
		const { nodes, options } = listCompoundFile(file);
		return buildCompoundFile(nodes, { ...options, rootClsid });
	} catch {
		return refuse('invalid-control-settings');
	}
}
const checkedState = (state: unknown): Uint8Array =>
	state instanceof Uint8Array && state.length <= MAX_STATE ? state : refuse('invalid-control-settings');

/** The state behind an `OBJ`: a part of the controls stream with the class first, or a storage. */
export function readActiveXState(shape: DrawingShape, part: Uint8Array): XlsActiveXState | undefined {
	const { data } = shape.obj!;
	const source = pictureSource(data);
	const stream = source?.size !== undefined;
	const classId = stream ? part.subarray(0, CLASS_SIZE) : listCompoundFile(part).options.rootClsid;
	if (classId?.length !== CLASS_SIZE) return undefined;
	const at = source?.size ?? source?.location;
	const length = at === undefined || at + 8 > data.length ? 0 : viewOf(data).getUint32(at + 4, true);
	const key = at === undefined || at + 8 + length > data.length ? new Uint8Array() : data.subarray(at + 8, at + 8 + length);
	return {
		classId: classText(classId),
		state: stream ? part.slice(CLASS_SIZE) : part,
		kind: stream ? 'stream' : 'storage',
		...(key.length ? { licenceKey: new ByteReader(key).chars(key.length >> 1, true) } : {}),
	};
}

export function insertCustomActiveX(editor: XlsWorkbookEditor, tab: number, input: XlsCustomActiveXInput & XlsObjectInput): number {
	const { progId, classId, state, kind = 'stream', licenceKey = '', preview, linkedCell, listRange, ...place } = input;
	if (typeof progId !== 'string' || !/^[a-z]\w*(\.\w+)+$/i.test(progId) || progId.length > 100) refuse('invalid-class-name');
	// The settings of these are checked, and drawn, by `insertActiveX`.
	if (controlType(progId)) refuse('control-is-a-forms-control');
	if (typeof licenceKey !== 'string' || licenceKey.length > 1000) refuse('invalid-control-settings');
	if (kind !== 'stream' && kind !== 'storage') refuse('invalid-control-settings');
	const clsid = classBytes(classId);
	checkedState(state);
	let number = 0;
	if (kind === 'storage') editor.storages.write(objectStorageName((number = editor.storages.newObject())), storageOf(state, clsid));
	const edit = new DrawingEdit(editor, tab);
	const formula = (text: string | undefined, area: boolean): Uint8Array => objectFormula(text === undefined ? undefined : objectTokens(editor, tab, text, area));
	const source = new ByteWriter()
		.bytes(classFormula(progId)).u32(number).bytes(new Uint8Array(kind === 'stream' ? 4 : 0))
		.u32(licenceKey.length * 2).chars(licenceKey, true)
		.bytes(formula(linkedCell, false)).bytes(formula(listRange, true))
		.done();
	const image = officeImage(preview);
	const shape = placeControl(edit, progId.split('.')[1]!, place, naturalSize(parseImage(image), image), source, kind === 'stream');
	showImage(edit, shape, parseImage(image));
	edit.finish();
	if (kind === 'stream') writeControls(editor, new Map([[shape.obj!, new ByteWriter().bytes(clsid).bytes(state).done()]]));
	return objectId(shape.obj!);
}

/** Give a control another state of its own form. The class stays. */
export function setActiveXState(editor: XlsWorkbookEditor, tab: number, id: number, state: Uint8Array): void {
	const shape = new DrawingEdit(editor, tab).find(id, isOleObject);
	const place = oleData(shape);
	const own = pictureSource(shape.obj!.data);
	if (!place || !own?.key) refuse('object-is-not-an-activex-control');
	if ('number' in place) {
		const name = objectStorageName(place.number);
		const old = editor.storages.read(name) ?? refuse('control-data-is-missing');
		return editor.storages.write(name, storageOf(checkedState(state), listCompoundFile(old).options.rootClsid ?? new Uint8Array(CLASS_SIZE)));
	}
	const controls = editor.storages.controls();
	if (!controls || place.position + place.size > controls.length || place.size < CLASS_SIZE) refuse('control-data-is-missing');
	const head = controls.slice(place.position, place.position + CLASS_SIZE);
	writeControls(editor, new Map([[shape.obj!, new ByteWriter().bytes(head).bytes(checkedState(state)).done()]]));
}

function placeControl(edit: DrawingEdit, className: string, input: XlsObjectInput, natural: { width: number; height: number }, source: Uint8Array, stream = true): DrawingShape {
	return addShape(edit, {
		type: 201,
		input: { ...input, name: input.name ?? controlName(edit, className) },
		natural,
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
					.u16(1 | OLE_FLAGS.control | (stream ? OLE_FLAGS.stream : 0))
					.u16(FT.pictureFormula)
					.u16(source.length)
					.bytes(source),
			);
			viewOf(record.data).setUint16(8, 0x2011, true);
			return record;
		},
	});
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
	forms(() => readControl(type, part.subarray(CLASS_SIZE)), 'control-state-not-supported');
	const changed = Object.values(state).some((value) => value !== undefined);
	const data = changed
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
	if (changed) setPicture(edit, shape, control);
	writeCell(edit, shape, control, cells);
	edit.finish();
	writeControls(editor, new Map([[shape.obj!, new ByteWriter().bytes(part.subarray(0, CLASS_SIZE)).bytes(data).done()]]));
}
