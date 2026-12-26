/**
 * Links of objects to files. The formula of a linked object names an OLE data
 * item: an `EXTERNNAME` below a `SUPBOOK` whose path is a class and a file
 * (MS-XLS 2.2.7.8 and 2.5.107). The item has the number of a storage named
 * `LNK` and eight digits, which holds the link in the form every OLE
 * application reads (MS-XLS 2.1.7.7).
 *
 * @module legacy-excel-ole-links
 */
import { pictureSource } from './legacy-excel-object-record.js';
import {
	ByteWriter,
	joinRecord,
	needsWide,
	rec,
	recordSpan,
	refuse,
	splitRecord,
	viewOf,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';
import { buildOle2 } from './ole2-parser-write.js';
import { LINK_CLASS, writeLinkPath } from './ppt/edit/ole-links.js';

const SUPBOOK = 0x01ae;
const EXTERNSHEET = 0x0017;
const EXTERNNAME = 0x0023;
const NAME_X = 0x39;
const SEPARATOR = '\u0003';
/** Name of the item that stands for the whole file. */
const WHOLE = "'";
const AUTOMATIC = 0x02;
const PICTURE = 0x04;
const OLE_LINK = 0x10;
const ICON = 0x8000;
/** Clipboard format "none": the picture of the object is in the drawing, not in the link. */
const NO_FORMAT = 0x7fe0;
const STREAM = '\u0001Ole';

export interface OleLink {
	/** Class of the linked file. */
	progId: string;
	path: string;
	/** Part of the file, as `Sheet1!R1C1:R2C2` or the name of a bookmark. */
	part?: string;
	/** Whether Excel updates the picture by itself. */
	autoUpdate: boolean;
	/** Number of the storage with the link. */
	storage: number;
	/** Position of the `SUPBOOK` among those of the workbook. */
	book: number;
	/** Position of the `EXTERNNAME` in the records. */
	at: number;
}

const storageName = (number: number): string => `LNK${number.toString(16).toUpperCase().padStart(8, '0')}`;

/** The table entry and one-based name a record of a linked object refers to. */
function reference(data: Uint8Array): { ixti: number; index: number } | undefined {
	const formula = pictureSource(data)?.formula;
	if (!formula || formula.length < 7 || (data[formula.start]! & 0x1f) !== (NAME_X & 0x1f)) return undefined;
	const view = viewOf(data);
	return { ixti: view.getUint16(formula.start + 1, true), index: view.getUint32(formula.start + 3, true) };
}

/** Every file objects are linked to, by the table entry and name that lead to it. */
export class OleLinkTable {
	readonly #books: number[] = [];
	readonly #links = new Map<string, OleLink>();
	constructor(globals: readonly XlsRec[]) {
		let book = -1;
		let index = 0;
		let source: { progId: string; path: string } | undefined;
		globals.forEach(({ op, data }, at) => {
			if (op === EXTERNSHEET && !this.#books.length) {
				const joined = joinRecord(globals, at);
				for (let i = 2; i + 6 <= joined.length; i += 6) this.#books.push(viewOf(joined).getUint16(i, true));
			} else if (op === SUPBOOK) {
				book++;
				index = 0;
				source = undefined;
				if (data.length <= 5) return;
				const [progId, path, ...more] = new ByteReader(data, 2).xlString().split(SEPARATOR);
				if (progId && path !== undefined && progId.charCodeAt(0) > 8) source = { progId, path: [path, ...more].join('\\') };
			} else if (op === EXTERNNAME) {
				index++;
				if (!source || data.length < 6) return;
				const view = viewOf(data);
				const flags = view.getUint16(0, true);
				if (flags & OLE_LINK)
					this.#links.set(`${book},${index}`, { ...source, ...partOf(data), autoUpdate: (flags & AUTOMATIC) !== 0, storage: view.getUint32(2, true), book, at });
			}
		});
	}
	/** The link of an object record. */
	find(data: Uint8Array): OleLink | undefined {
		const source = reference(data);
		return source && this.#links.get(`${this.#books[source.ixti]},${source.index}`);
	}
}

/** The item behind a link; its name starts with the mark that sets it off from the file. */
function partOf(data: Uint8Array): { part?: string } {
	const name = data.length > 7 ? new ByteReader(data, 6).shortXlString() : WHOLE;
	return name === WHOLE ? {} : { part: name.replace(/^!/, '') };
}
function itemRecord(flags: number, storage: number, part: string | undefined): XlsRec {
	const name = part === undefined ? WHOLE : `!${part}`;
	if (name.length > 255 || part === '' || /[\u0000-\u001f]/.test(name)) refuse('invalid-link-part');
	const wide = needsWide(name);
	return rec(EXTERNNAME, new ByteWriter().u16(flags).u32(storage).u8(name.length).u8(wide ? 1 : 0).chars(name, wide).done());
}

export function checkLinkPath(path: string): string {
	// The record counts at most 255 characters for the class and the path.
	if (typeof path !== 'string' || !path || path.length > 200 || /[\u0000-\u001f"*?<>|]/.test(path)) refuse('invalid-link-path');
	return path.replace(/\//g, '\\');
}
const checkFlag = (value: unknown): void => {
	if (typeof value !== 'boolean') refuse('invalid-link');
};

const guid = (hex: string): Uint8Array => Uint8Array.from(hex.match(/../g)!, (byte) => parseInt(byte, 16));
/** Classes of the files Office applications open. */
const CLASSES: Readonly<Record<string, readonly [progId: string, clsid: string]>> = {
	xls: ['Excel.Sheet.8', '2008020000000000c000000000000046'],
	xlsx: ['Excel.Sheet.12', '3008020000000000c000000000000046'],
	doc: ['Word.Document.8', '0609020000000000c000000000000046'],
	docx: ['Word.Document.12', '9b4c75f4f564404b8af4679732ac0607'],
	ppt: ['PowerPoint.Show.8', '108d81649b4fcf1186ea00aa00b929e8'],
	pptx: ['PowerPoint.Show.12', 'f4554fcf878f474d80bb5808164bb3f8'],
};
const PACKAGE = ['Package', '0c00030000000000c000000000000046'] as const;

function bookRecords(path: string): XlsRec[] {
	const [progId] = classOf(path);
	const text = progId + SEPARATOR + path;
	const wide = needsWide(text);
	return splitRecord(SUPBOOK, new ByteWriter().u16(0).u16(text.length).u8(wide ? 1 : 0).chars(text, wide).done());
}
const classOf = (path: string): readonly [string, string] => CLASSES[/\.(\w+)$/.exec(path)?.[1]?.toLowerCase() ?? ''] ?? PACKAGE;
const linkFile = (path: string, automatic: boolean, item: string | undefined): Uint8Array =>
	new Uint8Array(buildOle2(new Map([[STREAM, writeLinkPath(path, { clsid: guid(classOf(path)[1]), automatic, item })]]), LINK_CLASS));

export interface LinkOptions {
	path: string;
	part?: string;
	autoUpdate: boolean;
	icon: boolean;
}

/** Add a link to a file; returns the formula that refers to it. */
export function addOleLink(editor: XlsWorkbookEditor, { path, part, autoUpdate, icon }: LinkOptions): Uint8Array {
	checkFlag(autoUpdate);
	const file = checkLinkPath(path);
	const { references, storages } = editor;
	const number = storages.newNumber(storageName);
	storages.write(storageName(number), linkFile(file, autoUpdate, part));
	const flags = (autoUpdate ? AUTOMATIC : 0) | PICTURE | OLE_LINK | NO_FORMAT | (icon ? ICON : 0);
	const item = itemRecord(flags, number, part);
	const book = references.addBook([...bookRecords(file), item]);
	return new ByteWriter().u8(NAME_X).u16(references.workbookXti(book)).u32(1).done();
}

/** Number of formulas that use the items of a book, objects included. */
function uses(editor: XlsWorkbookEditor, book: number): number {
	const xtis = editor.references.xtis();
	let count = 0;
	editor.references.visit(({ base, at }, view) => {
		if ((base === NAME_X || (base >= 0x3a && base <= 0x3d)) && xtis[view.getUint16(at + 1, true)]?.book === book) count++;
	});
	return count;
}

/** The storage of a link with its pictures, updated by itself or on request ([MS-OLEDS] 2.3.3). */
function withUpdating(file: Uint8Array, automatic: boolean): Uint8Array {
	const { nodes, options } = listCompoundFile(file);
	return buildCompoundFile(
		nodes.map((node) => {
			if (node.path.length !== 1 || node.path[0] !== STREAM || !node.data || node.data.length < 12) return node;
			const data = new Uint8Array(node.data);
			viewOf(data).setUint32(8, automatic ? 1 : 3, true);
			return { ...node, data };
		}),
		options,
	);
}

/** Change the file or the updating of a link; false when others use it, so that the object needs one of its own. */
export function changeOleLink(editor: XlsWorkbookEditor, link: OleLink, change: { path?: string; part?: string | null; autoUpdate?: boolean }): boolean {
	const autoUpdate = change.autoUpdate ?? link.autoUpdate;
	checkFlag(autoUpdate);
	const path = checkLinkPath(change.path ?? link.path);
	const part = change.part === undefined ? link.part : (change.part ?? undefined);
	const elsewhere = path !== link.path;
	const moved = elsewhere || part !== link.part;
	const { globals } = editor.stream;
	const item = globals[link.at]!;
	// The item is text of its class: a range of a workbook, a bookmark of a document.
	if (elsewhere && link.part !== undefined && change.part === undefined) refuse('object-is-linked-to-a-part-of-a-file');
	if (uses(editor, link.book) > 1) return false;
	const old = link.storage ? editor.storages.read(storageName(link.storage)) : undefined;
	const flags = (viewOf(item.data).getUint16(0, true) & ~AUTOMATIC) | (autoUpdate ? AUTOMATIC : 0);
	const number = link.storage || editor.storages.newNumber(storageName);
	// The class follows the kind of file, so a moved link is written anew.
	editor.storages.write(storageName(number), !old || moved ? linkFile(path, autoUpdate, part) : withUpdating(old, autoUpdate));
	globals[link.at] = itemRecord(flags, number, part);
	const at = bookPosition(globals, link.book);
	if (elsewhere) globals.splice(at, recordSpan(globals, at), ...bookRecords(path));
	return true;
}
function bookPosition(globals: readonly XlsRec[], book: number): number {
	let left = book;
	const at = globals.findIndex(({ op }) => op === SUPBOOK && left-- === 0);
	return at < 0 ? refuse('malformed-records') : at;
}

/** Take a link out that nothing uses any more. Its book stays as an unused one, because formulas count the books. */
export function dropOleLink(editor: XlsWorkbookEditor, link: OleLink): void {
	if (uses(editor, link.book)) return;
	const { globals } = editor.stream;
	const at = bookPosition(globals, link.book);
	let end = at + recordSpan(globals, at);
	while (globals[end]?.op === EXTERNNAME) {
		const { data } = globals[end]!;
		if (data.length >= 6 && viewOf(data).getUint16(0, true) & OLE_LINK) editor.storages.remove(storageName(viewOf(data).getUint32(2, true)));
		end += recordSpan(globals, end);
	}
	globals.splice(at, end - at, rec(SUPBOOK, new ByteWriter().u16(0).u16(1).u8(0).chars(' ', false).done()));
}

