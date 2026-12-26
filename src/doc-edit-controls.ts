/**
 * ActiveX controls of Microsoft Forms in the text. A control is a CONTROL field
 * whose separator names a storage below `ObjectPool`, as for embedded objects.
 * The storage has the class of the control, its data and its name
 * ([MS-DOC] 2.1.4 and 2.9.166, [MS-OFORMS] 2.2).
 *
 * @module doc-edit-controls
 */
import { refuse } from './doc-edit-error.js';
import { chain } from './doc-edit-text.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { embedStorage, putStorage, setPreview } from './doc-edit-objects.js';
import type { DocNewPictureOptions } from './doc-edit-pictures.js';
import type { DocOleObject } from './doc-objects-types.js';
import { compObj, isPool, poolNodes } from './doc-ole-storage.js';
import type { ObjectStorage } from './doc-ole-storage.js';
import { listCompoundFile } from './ole2-tree-write.js';
import { changeControl, controlClass, controlSize, controlType, drawControl, isControlType, newControl, readControl } from './ppt/edit/form-controls.js';
import type { PptControl, PptControlChange, PptControlType } from './ppt/edit/form-controls.js';
import { PptEditRefusal } from './ppt/edit/text-body.js';

export type DocControlType = PptControlType;
/** What a control shows and holds. */
export type DocControl = PptControl;
export type DocControlChange = PptControlChange;
export interface DocNewControlOptions extends DocControlChange, DocNewPictureOptions {
	type: DocControlType;
	/** Name by which macros know the control, such as `CheckBox1`. */
	name?: string | undefined;
	/** Picture shown until Word draws the control; drawn from its settings when left out. */
	preview?: Uint8Array | undefined;
}
export interface DocControlPreviewOptions {
	preview?: Uint8Array | undefined;
}

/** Field type of CONTROL ([MS-DOC] 2.9.90). */
const CONTROL = 0x57;
/** Data of a control that saves itself in a storage, and of one that saves itself in a stream. */
const CONTENTS = 'contents';
const OCX_DATA = '\u0003OCXDATA';
export const OCX_NAME = '\u0003OCXNAME';
/** fOCX and fViewObject; the picture is an enhanced metafile. */
export const INFO = Uint8Array.of(0, 0x90, 3, 0, 0xd, 0);
const CLASS_SIZE = 16;
/** Units of the shared control code for each point. */
const UNITS = 8;

/** Run the shared control code, reporting its refusals as those of a document. */
function forms<T>(run: () => T): T {
	try {
		return run();
	} catch (error) {
		if (error instanceof PptEditRefusal) return refuse('invalid-control-settings');
		throw error;
	}
}
const bytesOf = (hex: string) => Uint8Array.from(hex.match(/../gu)!, (byte) => Number.parseInt(byte, 16));
const hexOf = (bytes: Uint8Array | undefined) => Array.from(bytes ?? [], (byte) => byte.toString(16).padStart(2, '0')).join('');
const utf16 = (text: string) => Uint8Array.from([...text].flatMap((char) => [char.charCodeAt(0) & 0xff, char.charCodeAt(0) >> 8]));

interface StoredControl {
	type: DocControlType;
	storage: ObjectStorage;
	/** Position among the nodes of the storage, and the class that may stand before the data. */
	at: number;
	prefix: Uint8Array;
	data: Uint8Array;
}
function storedControl(document: Uint8Array, object: DocOleObject): StoredControl | undefined {
	if (object.linked) return undefined;
	const { nodes } = listCompoundFile(document);
	const own = poolNodes(nodes, object.storageName);
	const clsid = nodes.find((n) => n.path.length === 2 && isPool(n) && n.path[1] === object.storageName)?.clsid;
	const type = controlType(object.progId, hexOf(clsid));
	const find = (name: string) => own.findIndex((n) => n.path.length === 1 && n.path[0]!.toLowerCase() === name.toLowerCase() && n.data);
	const at = find(CONTENTS) >= 0 ? find(CONTENTS) : find(OCX_DATA);
	const stored = own[at]?.data;
	if (!type || !stored) return undefined;
	const before = hexOf(stored.subarray(0, CLASS_SIZE)) === controlClass(type).clsid ? CLASS_SIZE : 0;
	return { type, storage: { clsid: clsid ?? new Uint8Array(CLASS_SIZE), nodes: own }, at, prefix: stored.subarray(0, before), data: stored.subarray(before) };
}

/** State of a control of Microsoft Forms; undefined for other objects and for data of an unknown form. */
export function readDocControl(document: Uint8Array, object: DocOleObject): DocControl | undefined {
	const found = storedControl(document, object);
	try {
		return found && readControl(found.type, found.data);
	} catch (error) {
		if (error instanceof PptEditRefusal) return undefined;
		throw error;
	}
}
/** Name by which macros know a control of any library. */
export function controlName(document: Uint8Array, object: DocOleObject): string | undefined {
	if (object.linked) return undefined;
	const data = poolNodes(listCompoundFile(document).nodes, object.storageName).find((n) => n.path.length === 1 && n.path[0]!.toUpperCase() === OCX_NAME)?.data;
	let name = '';
	for (let i = 0; data && i + 1 < data.length; i += 2) name += String.fromCharCode(data[i]! | (data[i + 1]! << 8));
	return name.replace(/\0.*$/su, '') || undefined;
}

export const checkName = (name: unknown): string =>
	typeof name === 'string' && /^\p{L}[\p{L}\p{N}_]{0,39}$/u.test(name) ? name : refuse('invalid-control-name');
/** `CheckBox1`, `CheckBox2`: the first name no other control has. */
export function freeName(src: EditSource, prefix: string): string {
	const used = new Set(src.objects.oleObjects.map((object) => controlName(src.base, object)?.toLowerCase()));
	let number = 1;
	while (used.has(`${prefix}${number}`.toLowerCase())) number++;
	return `${prefix}${number}`;
}

/** Add a control at a position. */
export function insertControl(src: EditSource, at: number, options: DocNewControlOptions): EditOutcome {
	const { type, name, preview, widthTwips, heightTwips, alt, ...change } = options ?? refuse('invalid-control-settings');
	if (typeof type !== 'string' || !isControlType(type)) return refuse('unknown-control-type');
	const { name: className, clsid: classId } = controlClass(type);
	const [usualWidth, usualHeight] = controlSize(type);
	const size = { widthTwips: widthTwips ?? usualWidth * 20, heightTwips: heightTwips ?? usualHeight * 20 };
	if (!Object.values(size).every((side) => Number.isInteger(side) && side > 0 && side <= 31680)) return refuse('invalid-picture-size');
	const [width, height] = [size.widthTwips / 20, size.heightTwips / 20];
	const groupName = type === 'optionButton' || type === 'checkBox' ? { groupName: 'ThisDocument' } : {};
	const data = forms(() => newControl(type, width * UNITS, height * UNITS, { ...groupName, ...change }));
	const picture = preview ?? forms(() => drawControl(readControl(type, data), width, height));
	const progId = `Forms.${className}.1`;
	const clsid = bytesOf(classId);
	const title = name === undefined ? freeName(src, className) : checkName(name);
	const storage: ObjectStorage = {
		clsid,
		nodes: [
			{ path: ['\u0001CompObj'], data: compObj(clsid, `Microsoft Forms 2.0 ${className}`, progId) },
			{ path: ['\u0003ObjInfo'], data: INFO },
			{ path: [OCX_NAME], data: utf16(`${title}\0`) },
			{ path: [CONTENTS], data },
		],
	};
	return embedStorage(src, at, storage, { text: ` CONTROL ${progId} \\s `, type: CONTROL }, picture, { ...size, alt });
}

/** Change a control and draw it again. */
export function changeDocControl(src: EditSource, object: DocOleObject, change: DocControlChange, options: DocControlPreviewOptions): EditOutcome {
	const found = storedControl(src.base, object) ?? refuse('not-a-forms-control');
	const { type, storage, at, prefix } = found;
	const data = forms(() => changeControl(type, found.data, change ?? {}));
	const stored = new Uint8Array(prefix.length + data.length);
	stored.set(prefix);
	stored.set(data, prefix.length);
	const base = putStorage(src, object.storageName, { ...storage, nodes: storage.nodes.map((node, i) => (i === at ? { ...node, data: stored } : node)) });
	const { preview } = object;
	const picture = preview && (options.preview ?? forms(() => drawControl(readControl(type, data), preview.widthTwips / 20, preview.heightTwips / 20)));
	const own = (s: EditSource) => s.objects.oleObjects.find((o) => o.storageName === object.storageName) ?? refuse('stale-object');
	return chain(src, [
		(s) => ({ bytes: writeEdit({ ...s, base }, { tables: new Map() }), text: s.ctx.text, moves: [], base }),
		...(picture ? [(s: EditSource) => setPreview(s, own(s), picture, {})] : []),
	]);
}
