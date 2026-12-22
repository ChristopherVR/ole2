/**
 * The storages that hold embedded objects ([MS-DOC] 2.1.4, 2.9.165,
 * [MS-OLEDS] 2.3): read the file an object contains, and build a storage
 * around a new one.
 *
 * @module doc-ole-storage
 */
import { refuse } from './doc-edit-error.js';
import { concatBytes } from './doc-edit-prl.js';
import type { Ole2DirectoryEntry } from './ole2-parser-types.js';
import { parseOle2 } from './ole2-parser-read.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';
import type { CompoundFileNode } from './ole2-tree-write.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { buildOle10Native } from './ppt/writer/ole-writer.js';

/** The file inside an embedded object. */
export interface DocObjectFile {
	/** 'compound' for a binary Office file or another application's storage, 'zip' for OOXML, 'file' for anything else. */
	readonly type: 'compound' | 'zip' | 'file';
	/** Name of a packaged file. */
	readonly name: string | undefined;
	readonly data: Uint8Array;
}

/** What to embed. */
export interface DocObjectSource {
	/** An Office file is embedded for its own application, any other file as a package. */
	data: Uint8Array;
	/** Embed the file as a package with this name, whatever its type. */
	fileName?: string | undefined;
	/** Class name of the application, such as `Visio.Drawing.11`, for a compound file that is not an Office document. */
	progId?: string | undefined;
	/** Embed a binary workbook as a chart; its active sheet is the chart. */
	chart?: boolean | undefined;
	/** The preview is an icon rather than the content. */
	showAsIcon?: boolean | undefined;
}

/** A storage below `ObjectPool`; paths start inside it. */
export interface ObjectStorage {
	readonly clsid: Uint8Array;
	readonly nodes: readonly CompoundFileNode[];
}

export const NATIVE = '\u0001Ole10Native';
export const PACKAGE = 'Package';
const COMP_OBJ = '\u0001CompObj';
const OLE = '\u0001Ole';
const OBJ_INFO = '\u0003ObjInfo';
/** Streams that belong to the container, not to the file. */
const BOOKKEEPING = new Set([OLE, OBJ_INFO, '\u0003EPRINT', '\u0003PRINT', '\u0003LinkInfo']);

const viewOf = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const hex = (value: string) => Uint8Array.from(value.match(/../gu)!, (byte) => Number.parseInt(byte, 16));
const isCompound = (b: Uint8Array) => b.length >= 512 && viewOf(b).getUint32(0) === 0xd0cf11e0;
const isZip = (b: Uint8Array) => b.length > 4 && viewOf(b).getUint32(0) === 0x504b0304;
const typeOf = (b: Uint8Array): DocObjectFile['type'] => (isCompound(b) ? 'compound' : isZip(b) ? 'zip' : 'file');

/** Classes of the applications whose files are recognised. */
const OFFICE = [
	{ part: 'xl/workbook', progId: 'Excel.Sheet.12', name: 'Microsoft Excel Worksheet', clsid: '3008020000000000c000000000000046' },
	{ part: 'word/document', progId: 'Word.Document.12', name: 'Microsoft Word Document', clsid: '9b4c75f4f564404b8af4679732ac0607' },
	{ part: 'ppt/presentation', progId: 'PowerPoint.Show.12', name: 'Microsoft PowerPoint Presentation', clsid: 'f4554fcf878f474d80bb5808164bb3f8' },
	{ part: 'Workbook', progId: 'Excel.Sheet.8', name: 'Microsoft Excel 97-2003 Worksheet', clsid: '2008020000000000c000000000000046' },
	{ part: 'WordDocument', progId: 'Word.Document.8', name: 'Microsoft Word 97 - 2003 Document', clsid: '0609020000000000c000000000000046' },
	{ part: 'PowerPoint Document', progId: 'PowerPoint.Show.8', name: 'Microsoft PowerPoint 97-2003 Presentation', clsid: '108d81649b4fcf1186ea00aa00b929e8' },
] as const;
const CHART = { progId: 'Excel.Chart.8', name: 'Microsoft Excel Chart', clsid: '2108020000000000c000000000000046' };
export const GRAPH = { progId: 'MSGraph.Chart.8', name: 'Microsoft Graph Chart', clsid: '0308020000000000c000000000000046' };
const PACKAGER = { progId: 'Package', name: 'OLE Package', clsid: '0c00030000000000c000000000000046' };

function hasText(bytes: Uint8Array, value: string): boolean {
	const codes = Array.from(value, (c) => c.charCodeAt(0));
	for (let at = bytes.indexOf(codes[0]!); at >= 0; at = bytes.indexOf(codes[0]!, at + 1)) if (codes.every((code, i) => bytes[at + i] === code)) return true;
	return false;
}

/** Class information stream ([MS-OLEDS] 2.3.8). */
export function compObj(clsid: Uint8Array, name: string, progId: string): Uint8Array {
	const ansi = (value: string) => {
		const out = new Uint8Array(value.length + 5);
		viewOf(out).setUint32(0, value.length + 1, true);
		for (let i = 0; i < value.length; i++) out[i + 4] = value.charCodeAt(i);
		return out;
	};
	return concatBytes([hex('0100feff030a0000ffffffff'), clsid, ansi(name), new Uint8Array(4), ansi(progId), hex('f439b271000000000000000000000000')]);
}

const checkName = (name: unknown): string =>
	typeof name === 'string' && name.length > 0 && name.length <= 255 && !/[\u0000-\u001f]/u.test(name) ? name : refuse('invalid-file-name');

/** Build the storage for a new object. */
export function objectStorage(source: DocObjectSource): ObjectStorage & { progId: string } {
	const { fileName, chart = false } = source ?? refuse('invalid-object');
	if (!(source.data instanceof Uint8Array) || !source.data.length) return refuse('invalid-object');
	const data = new Uint8Array(source.data);
	// Bits of ODTPersist1; the presentation is a metafile, as for every object Word 97 and later embeds.
	const info = Uint8Array.of(source.showAsIcon ? 0x40 : 0, 0, 3, 0, 0xd, 0);
	const make = (kind: { progId: string; name: string; clsid: string }, nodes: readonly CompoundFileNode[]) => {
		const clsid = hex(kind.clsid);
		return {
			progId: kind.progId, clsid,
			nodes: [
				...(nodes.some((n) => n.path[0] === NATIVE) ? [] : [{ path: [OLE], data: hex('0100000208000000000000000000000000000000') }]),
				{ path: [COMP_OBJ], data: compObj(clsid, kind.name, kind.progId) }, { path: [OBJ_INFO], data: info }, ...nodes,
			],
		};
	};
	if (fileName === undefined && isZip(data)) {
		const kind = OFFICE.find((k) => k.part.includes('/') && hasText(data, k.part));
		if (chart || source.progId !== undefined) return refuse('invalid-object');
		if (kind) return make(kind, [{ path: [PACKAGE], data }]);
	}
	if (fileName === undefined && isCompound(data)) {
		let listed: ReturnType<typeof listCompoundFile>;
		try {
			listed = listCompoundFile(data, { strict: true });
		} catch {
			return refuse('invalid-object');
		}
		const nodes = listed.nodes.filter((n) => !BOOKKEEPING.has(n.path[0]!) && n.path[0] !== COMP_OBJ);
		const has = (name: string) => nodes.some((n) => n.path.length === 1 && n.path[0]!.toUpperCase() === name.toUpperCase());
		if (has('EncryptedPackage') || has('EncryptionInfo')) return refuse('encrypted-object');
		const clsid = listed.options.rootClsid;
		const own = clsid && Array.from(clsid, (b) => b.toString(16).padStart(2, '0')).join('');
		if (source.progId !== undefined) {
			if (chart || !/^[A-Za-z][A-Za-z0-9.]{0,38}$/u.test(source.progId) || !own || /^0+$/u.test(own)) return refuse('invalid-object');
			return make({ progId: source.progId, name: source.progId, clsid: own }, nodes);
		}
		if (own === GRAPH.clsid && has('Workbook')) return make(GRAPH, nodes);
		const kind = OFFICE.find((k) => has(k.part));
		if (chart && kind?.part !== 'Workbook') return refuse('invalid-object');
		return kind ? make(chart || own === CHART.clsid ? CHART : kind, nodes) : refuse('object-needs-class-name');
	}
	if (chart || source.progId !== undefined) return refuse('invalid-object');
	const name = checkName(fileName ?? refuse('object-needs-file-name'));
	return make(PACKAGER, [{ path: [NATIVE], data: buildOle10Native(name, name, data) }]);
}

/** File inside an Ole10Native stream, which the Windows packager writes. */
function readNative(stream: Uint8Array): { name: string; data: Uint8Array } | undefined {
	const view = viewOf(stream);
	let at = 6;
	const strings: string[] = [];
	for (let i = 0; i < 2; i++) {
		const end = stream.indexOf(0, at);
		if (end < 0) return undefined;
		strings.push(Array.from(stream.subarray(at, end), (c) => String.fromCharCode(c)).join(''));
		at = end + 1;
	}
	if (at + 8 > stream.length) return undefined;
	at += 8 + view.getUint32(at + 4, true);
	if (at + 4 > stream.length) return undefined;
	const size = view.getUint32(at, true);
	at += 4;
	if (size > stream.length - at) return undefined;
	const data = new Uint8Array(stream.subarray(at, at + size));
	at += size;
	// Unicode copies of the path, the name and the file name may follow.
	const wide: string[] = [];
	while (wide.length < 3 && at + 4 <= stream.length) {
		const length = view.getUint32(at, true);
		at += 4;
		if (length * 2 > stream.length - at) break;
		wide.push(Array.from({ length }, (_, i) => String.fromCharCode(view.getUint16(at + i * 2, true))).join(''));
		at += length * 2;
	}
	return { name: wide[1] || strings[0]!, data };
}

/** Entries below a storage of the pool, with paths starting inside it. */
export function poolNodes(nodes: readonly CompoundFileNode[], storageName: string): CompoundFileNode[] {
	return nodes.filter((n) => n.path.length > 2 && isPool(n) && n.path[1] === storageName).map((n) => ({ ...n, path: n.path.slice(2) }));
}
export const isPool = (node: CompoundFileNode): boolean => node.path[0]!.toUpperCase() === 'OBJECTPOOL';

/** The file of an object, or undefined when it has none, as a link or a control. */
export function readObjectFile(document: Uint8Array, storageName: string): DocObjectFile | undefined {
	const { nodes } = listCompoundFile(document);
	const own = poolNodes(nodes, storageName);
	const stream = (name: string) => own.find((n) => n.path.length === 1 && n.path[0] === name)?.data;
	const packed = stream(PACKAGE);
	if (packed) return Object.freeze({ type: typeOf(packed), name: undefined, data: new Uint8Array(packed) });
	const native = stream(NATIVE);
	const inner = native && readNative(native);
	if (inner) return Object.freeze({ type: typeOf(inner.data), ...inner });
	const kept = own.filter((n) => !BOOKKEEPING.has(n.path[0]!));
	if (!kept.some((n) => n.data && n.path[0] !== COMP_OBJ) || stream('\u0003OCXNAME') || stream('\u0003OCXDATA')) return undefined;
	const storage = nodes.find((n) => n.path.length === 2 && isPool(n) && n.path[1] === storageName);
	return Object.freeze({ type: 'compound', name: undefined, data: buildCompoundFile(kept, storage?.clsid ? { rootClsid: storage.clsid } : {}) });
}

/** The chart stream of a Microsoft Graph object. */
export function graphStream(document: Uint8Array, object: { storageName: string; clsid: string | undefined }): Uint8Array | undefined {
	return object.clsid === '00020803-0000-0000-c000-000000000046' ? readCompoundFileStream(document, ['ObjectPool', object.storageName, 'Workbook']) : undefined;
}

/** A Microsoft Graph file around its chart stream. */
export const graphFile = (stream: Uint8Array): Uint8Array => buildCompoundFile([{ path: ['Workbook'], data: stream }], { rootClsid: hex(GRAPH.clsid) });

/** Whether the object is shown as an icon (fIcon, [MS-DOC] 2.9.166). */
export function isIcon(file: ReturnType<typeof parseOle2>, entry: Ole2DirectoryEntry): boolean {
	try {
		return ((file.getStreamByPath([...entry.path!, OBJ_INFO])?.[0] ?? 0) & 0x40) !== 0;
	} catch {
		return false;
	}
}
