/** Handles for the form controls and OLE objects of a worksheet. */
import { insertActiveX, readActiveX, setActiveX, type XlsActiveXControl, type XlsActiveXInput, type XlsActiveXType } from './legacy-excel-activex.js';
import type { XlsAnchor, XlsBounds } from './legacy-excel-anchor.js';
import {
	insertControl,
	moveControl,
	removeControl,
	setControl,
	type ControlCells,
	type XlsControlInput,
	type XlsNewControlKind,
} from './legacy-excel-control-edit.js';
import { isControl, type XlsControl, type XlsControlKind } from './legacy-excel-control-read.js';
import { XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import type { XlsObjectInput } from './legacy-excel-object-edit.js';
import { pictureIndex, readStoredPicture } from './legacy-excel-object-read.js';
import { insertOleObject, replaceOleObject, type XlsOleObjectInput } from './legacy-excel-ole-edit.js';
import { isOleObject, oleData, type XlsOleObject, type XlsOleObjectKind } from './legacy-excel-ole-read.js';
import { moveObject, orderShape, removeObject } from './legacy-excel-shape-edit.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsSheet } from './legacy-excel-workbook-types.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { storedFile, type PptObjectFile } from './ppt/edit/objects.js';
import type { XlsDocument, XlsReadonly, XlsSheetNode } from './xls-document.js';
import { boundsOf, detach, recordsOf, streamOf, type XlsNewObjectInput } from './xls-objects.js';
import { cellText } from './xls-shapes.js';

export type { XlsActiveXControl, XlsActiveXInput, XlsActiveXType } from './legacy-excel-activex.js';
export type { XlsControlInput, XlsNewControlKind } from './legacy-excel-control-edit.js';
export type { XlsOleObjectInput } from './legacy-excel-ole-edit.js';
export type XlsNewControlInput = XlsControlInput & XlsNewObjectInput;
export type XlsNewOleObjectInput = XlsOleObjectInput & XlsNewObjectInput;
/** Another file, name, link or preview picture for an object. */
export type XlsOleObjectPatch = Partial<Pick<XlsOleObjectInput, 'data' | 'fileName' | 'preview' | 'path' | 'autoUpdate' | 'range'>>;
export type XlsNewActiveXInput = XlsActiveXInput & XlsNewObjectInput;
/** The file inside an embedded object: `zip` is an OOXML file, `compound` a binary Office file or another application's storage. */
export type XlsOleObjectFile = PptObjectFile;

type Order = 'front' | 'back' | 'forward' | 'backward';

/** A form control on a worksheet. Reads are snapshots; every change commits one document revision. */
export class XlsControlNode {
	readonly #document: XlsDocument;
	readonly #sheet: XlsSheetNode;
	/** Object id, unique on its sheet. */
	readonly id: number;
	constructor(document: XlsDocument, sheet: XlsSheetNode, id: number) {
		this.#document = document;
		this.#sheet = sheet;
		this.id = id;
		Object.freeze(this);
	}
	#edit(apply: (editor: XlsWorkbookEditor, tab: number) => void): void {
		void this.snapshot;
		const tab = this.#sheet.index;
		this.#document.editRules(tab, 'controls', (editor) => apply(editor, tab));
	}
	#withCells(apply: (editor: XlsWorkbookEditor, tab: number, cells: ControlCells) => void): void {
		const { listRange } = this.snapshot, tab = this.#sheet.index;
		editWithCells(this.#document, tab, 'controls', (editor, cells) => apply(editor, tab, cells), listRange);
	}
	get snapshot(): XlsReadonly<XlsControl> {
		const found = this.#document.sheetObjects(this.#sheet.index).controls.find((item) => item.id === this.id);
		if (!found) throw new UnsupportedOle2EditError('control-not-found');
		return found;
	}
	get kind(): XlsControlKind { return this.snapshot.kind; }
	get name(): string | undefined { return this.snapshot.name; }
	set name(name: string) { this.place({ name }); }
	/** Alternative text. */
	get description(): string | undefined { return this.snapshot.description; }
	set description(description: string) { this.place({ description }); }
	/** Caption; empty for controls without one. */
	get text(): string { return this.snapshot.text?.text ?? ''; }
	set text(text: string) { this.set({ text }); }
	get anchor(): XlsReadonly<XlsAnchor> | undefined { return this.snapshot.anchor; }
	/** Position and size in points. */
	get bounds(): XlsBounds | undefined { void this.snapshot; return boundsOf(this.#document, this.#sheet.index, this.id); }
	/** Changes the settings of the control. What `input` leaves out stays; the linked cell gets the new value. */
	set(input: XlsControlInput): void {
		const own = structuredClone(input);
		this.#withCells((editor, tab, cells) => setControl(editor, tab, this.id, own, cells));
	}
	/** Moves, resizes or relabels the control. An option button works with the others in the same group box. */
	place(input: XlsObjectInput): void { const own = detach(input); this.#withCells((editor, tab, cells) => moveControl(editor, tab, this.id, own, cells)); }
	order(to: Order): void { this.#edit((editor, tab) => orderShape(editor, tab, this.id, to, (shape) => isControl(shape) === true)); }
	remove(): void { this.#withCells((editor, tab, cells) => removeControl(editor, tab, this.id, cells)); }
}

/** An embedded or linked object on a worksheet. Reads are snapshots; every change commits one document revision. */
export class XlsOleObjectNode {
	readonly #document: XlsDocument;
	readonly #sheet: XlsSheetNode;
	/** Object id, unique on its sheet. */
	readonly id: number;
	constructor(document: XlsDocument, sheet: XlsSheetNode, id: number) {
		this.#document = document;
		this.#sheet = sheet;
		this.id = id;
		Object.freeze(this);
	}
	#edit(apply: (editor: XlsWorkbookEditor, tab: number) => void): void {
		void this.snapshot;
		const tab = this.#sheet.index;
		this.#document.editRules(tab, 'oleObjects', (editor) => apply(editor, tab));
	}
	get snapshot(): XlsReadonly<XlsOleObject> {
		const found = this.#document.sheetObjects(this.#sheet.index).oleObjects.find((item) => item.id === this.id);
		if (!found) throw new UnsupportedOle2EditError('object-not-found');
		return found;
	}
	get kind(): XlsOleObjectKind { return this.snapshot.kind; }
	get progId(): string | undefined { return this.snapshot.progId; }
	get name(): string | undefined { return this.snapshot.name; }
	set name(name: string) { this.place({ name }); }
	/** Alternative text. */
	get description(): string | undefined { return this.snapshot.description; }
	set description(description: string) { this.place({ description }); }
	get anchor(): XlsReadonly<XlsAnchor> | undefined { return this.snapshot.anchor; }
	/** Position and size in points. */
	get bounds(): XlsBounds | undefined { void this.snapshot; return boundsOf(this.#document, this.#sheet.index, this.id); }
	/** The embedded file, or the stored settings of an ActiveX control; undefined for a link and for data that is missing. */
	get file(): XlsOleObjectFile | undefined {
		const { storage } = this.snapshot;
		if (storage) {
			const file = this.#document.storages().read(storage);
			return file && storedFile(file);
		}
		const { shape } = this.#shape();
		const data = oleData(shape), controls = this.#document.getStream('Ctls');
		if (!data || !('position' in data) || !controls || data.position + data.size > controls.length) return undefined;
		return Object.freeze({ type: 'file', data: new Uint8Array(controls.subarray(data.position, data.position + data.size)) });
	}
	/** Settings of an ActiveX control of Microsoft Forms; undefined for other objects and controls. */
	get control(): XlsActiveXControl | undefined {
		const { kind, progId } = this.snapshot;
		const data = kind === 'activeX' ? this.file?.data : undefined;
		return data && readActiveX(progId, data);
	}
	/** Changes the settings of such a control, its linked cell or list range. The linked cell gets the new value. */
	setControl(input: XlsActiveXInput): void {
		void this.snapshot;
		const own = structuredClone(input), tab = this.#sheet.index;
		editWithCells(this.#document, tab, 'oleObjects', (editor, cells) => setActiveX(editor, tab, this.id, own, cells));
	}
	/** File a linked object shows. */
	get path(): string | undefined { return this.snapshot.path; }
	/** The picture that shows the object. */
	get preview(): Uint8Array | undefined {
		void this.snapshot;
		const { shape, stream } = this.#shape();
		return readStoredPicture(new XlsDrawingGroup(stream.globals).entries()[pictureIndex(shape.node) - 1]);
	}
	#shape() {
		const stream = streamOf(this.#document);
		return { stream, shape: new XlsDrawing(recordsOf(stream, this.#sheet.index)).find(this.id)! };
	}
	/** Embeds another file of the same kind, links to another one, or shows another preview. The preview does not follow the file by itself. */
	replace(input: XlsOleObjectPatch): void { const own = { ...input }; this.#edit((editor, tab) => replaceOleObject(editor, tab, this.id, own)); }
	/** Moves, resizes or relabels the object. */
	place(input: XlsObjectInput): void { const own = detach(input); this.#edit((editor, tab) => moveObject(editor, tab, this.id, own, isOleObject)); }
	order(to: Order): void { this.#edit((editor, tab) => orderShape(editor, tab, this.id, to, isOleObject)); }
	/** Removes the object with its file and preview. */
	remove(): void { this.#edit((editor, tab) => removeObject(editor, tab, this.id, isOleObject)); }
}

/** An edit of controls that also stores their values in the linked cells. */
function editWithCells(
	document: XlsDocument,
	tab: number,
	part: 'controls' | 'oleObjects',
	apply: (editor: XlsWorkbookEditor, cells: ControlCells) => void,
	listRange?: string,
	check?: (next: XlsSheet) => boolean,
): void {
	const written = new Set<string>();
	document.editRules(tab, part, (editor) => apply(editor, {
		text: (range, row) => cellText(document, tab, range ?? listRange, row),
		write: (sheet, row, col, value) => {
			written.add(`${sheet},${row},${col}`);
			editor.setCell(sheet, row, col, { value });
		},
	}), check, written);
}
export function addControlNode(document: XlsDocument, sheet: XlsSheetNode, kind: XlsNewControlKind, input: XlsNewControlInput): XlsControlNode {
	const own = structuredClone(input), tab = sheet.index;
	let id = 0;
	editWithCells(document, tab, 'controls', (editor, cells) => { id = insertControl(editor, tab, kind, own, cells); }, undefined,
		(next) => next.controls.some((item) => item.id === id && item.kind === kind));
	return new XlsControlNode(document, sheet, id);
}
export function addOleObjectNode(document: XlsDocument, sheet: XlsSheetNode, input: XlsNewOleObjectInput): XlsOleObjectNode {
	const own = detach(input), tab = sheet.index;
	let id = 0;
	document.editRules(tab, 'oleObjects', (editor) => { id = insertOleObject(editor, tab, own); },
		(next) => next.oleObjects.some((item) => item.id === id && (item.storage ?? item.path ?? item.formula) !== undefined));
	return new XlsOleObjectNode(document, sheet, id);
}
export function addActiveXNode(document: XlsDocument, sheet: XlsSheetNode, type: XlsActiveXType, input: XlsNewActiveXInput): XlsOleObjectNode {
	const own = structuredClone(input), tab = sheet.index;
	let id = 0;
	editWithCells(document, tab, 'oleObjects', (editor, cells) => { id = insertActiveX(editor, tab, type, own, cells); }, undefined,
		(next) => next.oleObjects.some((item) => item.id === id && item.kind === 'activeX'));
	return new XlsOleObjectNode(document, sheet, id);
}
