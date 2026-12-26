/** Document properties of a compound file: built-in, custom and raw property sets. */
import { ENTRY_TYPE_STORAGE, type Ole2File } from './ole2-parser-types.js';
import { parseOle2 } from './ole2-parser-read.js';
import { readCompoundFileStream, replaceCompoundFileStream } from './ole2-stream-edit.js';
import { resizeCompoundFileStream, type CompoundFileStreamResizeOptions } from './ole2-stream-resize.js';
import { buildCompoundFile, listCompoundFile, repairCompoundFile, type CompoundFileRepairReport } from './ole2-tree-write.js';
import { createOlePropertySetStream, PROPERTY_SET_CONTENTS, editOlePropertySets, LINKED_PROPERTY_BIT, readOlePropertySets } from './ole-property-sets.js';
import {
	FMTID_DOCUMENT_SUMMARY_INFORMATION,
	FMTID_SUMMARY_INFORMATION,
	FMTID_USER_DEFINED_PROPERTIES,
	type OlePropertyEdit,
	type OlePropertyEditFailure,
	type OlePropertyEditOptions,
	type OlePropertyReadOptions,
	type OlePropertySetStream,
	type OlePropertyValue,
} from './ole-property-types.js';

export type OlePropertyStreamKind = 'summary' | 'document-summary';
const STREAMS: Record<OlePropertyStreamKind, { name: string; fmtid: string }> = {
	summary: { name: '\u0005SummaryInformation', fmtid: FMTID_SUMMARY_INFORMATION },
	'document-summary': { name: '\u0005DocumentSummaryInformation', fmtid: FMTID_DOCUMENT_SUMMARY_INFORMATION },
};

/** The stream of a property set, which is inside a storage of that name when values of the set need elements of their own ([MS-OLEPS] 2.22). */
function streamPath(file: Ole2File, name: string): readonly string[] {
	return file.findEntry([name])?.type === ENTRY_TYPE_STORAGE ? [name, PROPERTY_SET_CONTENTS] : [name];
}

/** Thumbnail bytes with their clipboard tag; see `OlePropertyScalar`. */
export interface OleThumbnail { readonly format: number; readonly data: Uint8Array }

type Kind = 'text' | 'integer' | 'boolean' | 'date' | 'duration' | 'thumbnail' | 'texts' | 'headings';
const define = <K extends Kind>(stream: OlePropertyStreamKind, id: number, kind: K) => ({ stream, id, kind });
const summary = <K extends Kind>(id: number, kind: K) => define('summary', id, kind);
const extended = <K extends Kind>(id: number, kind: K) => define('document-summary', id, kind);
/** [MS-OLEPS] 2.25.1 PIDSI and [MS-OSHARED] 2.3.3.2.2.1 PIDDSI. */
const BUILT_IN = {
	title: summary(2, 'text'), subject: summary(3, 'text'), author: summary(4, 'text'), keywords: summary(5, 'text'),
	comments: summary(6, 'text'), template: summary(7, 'text'), lastAuthor: summary(8, 'text'), revision: summary(9, 'text'),
	editingTime: summary(10, 'duration'), lastPrinted: summary(11, 'date'), created: summary(12, 'date'), lastSaved: summary(13, 'date'),
	pageCount: summary(14, 'integer'), wordCount: summary(15, 'integer'), characterCount: summary(16, 'integer'),
	thumbnail: summary(17, 'thumbnail'), application: summary(18, 'text'), security: summary(19, 'integer'),
	category: extended(2, 'text'), presentationFormat: extended(3, 'text'), byteCount: extended(4, 'integer'),
	lineCount: extended(5, 'integer'), paragraphCount: extended(6, 'integer'), slideCount: extended(7, 'integer'),
	noteCount: extended(8, 'integer'), hiddenSlideCount: extended(9, 'integer'), multimediaClipCount: extended(10, 'integer'),
	scaleCrop: extended(11, 'boolean'), headingPairs: extended(12, 'headings'), documentParts: extended(13, 'texts'),
	manager: extended(14, 'text'), company: extended(15, 'text'), linksDirty: extended(16, 'boolean'),
	characterCountWithSpaces: extended(17, 'integer'), sharedDocument: extended(19, 'boolean'), hyperlinksChanged: extended(22, 'boolean'),
	applicationVersion: extended(23, 'integer'), contentType: extended(26, 'text'), contentStatus: extended(27, 'text'),
	language: extended(28, 'text'), documentVersion: extended(29, 'text'),
};
interface KindValues {
	text: string;
	integer: number;
	boolean: boolean;
	date: Date;
	/** Milliseconds. */
	duration: number;
	thumbnail: OleThumbnail;
	texts: readonly string[];
	headings: readonly { readonly heading: string; readonly count: number }[];
}
export type OleBuiltInPropertyName = keyof typeof BUILT_IN;
export type OleBuiltInPropertyValues = { readonly [K in OleBuiltInPropertyName]: KindValues[(typeof BUILT_IN)[K]['kind']] };
/** `headingPairs` and `documentParts` describe the content and are edited together through `editPropertySets`. */
export type OleEditableBuiltInPropertyName = Exclude<OleBuiltInPropertyName, 'headingPairs' | 'documentParts'>;

export type OleCustomPropertyInput = string | number | boolean | Date;
export interface OleCustomProperty {
	readonly name: string;
	/** Undefined for a type without a plain JavaScript form; see `property`. */
	readonly value: OleCustomPropertyInput | undefined;
	readonly property: OlePropertyValue;
	/** Bookmark, named range or other content the host refreshes this value from. */
	readonly linkSource?: string;
}

export type OleDocumentPropertyEdit =
	| { readonly [K in OleEditableBuiltInPropertyName]: { readonly builtIn: K; readonly value: OleBuiltInPropertyValues[K] | undefined } }[OleEditableBuiltInPropertyName]
	/** `undefined` deletes. Pass an `OlePropertyValue` to choose the stored type. */
	| { readonly custom: string; readonly value: OleCustomPropertyInput | OlePropertyValue | undefined }
	/** Raw access to either stream. */
	| { readonly stream: OlePropertyStreamKind; readonly edit: OlePropertyEdit };

export type OleDocumentPropertyFailure = OlePropertyEditFailure | 'encrypted-document' | 'unreadable-property-stream' | 'container-edit-refused';
export type OleDocumentPropertyResult =
	/** `repaired` is set when the container was rebuilt before the edit. */
	| { ok: true; bytes: Uint8Array; repaired?: CompoundFileRepairReport }
	| { ok: false; bytes: Uint8Array; reason: OleDocumentPropertyFailure };
/** `repair` rebuilds an irregular container first, as in `resizeCompoundFileStream`. */
export type OleDocumentPropertyEditOptions = OlePropertyEditOptions & CompoundFileStreamResizeOptions;

const EPOCH_MS = 11_644_473_600_000n, TICKS = 10_000n, MAX_TICKS = 0xffffffffffffffffn;
function dateOf(ticks: bigint): Date | undefined {
	// Office writes zero for "never".
	if (ticks === 0n) return undefined;
	const date = new Date(Number(ticks / TICKS - EPOCH_MS));
	return Number.isNaN(date.getTime()) ? undefined : date;
}
function ticksOf(date: Date): bigint | undefined {
	const time = date instanceof Date ? date.getTime() : NaN;
	if (!Number.isFinite(time)) return undefined;
	const ticks = (BigInt(time) + EPOCH_MS) * TICKS;
	return ticks > 0n && ticks <= MAX_TICKS ? ticks : undefined;
}

const isText = (value: OlePropertyValue): value is { type: 'lpstr' | 'bstr' | 'lpwstr'; value: string } =>
	value.type === 'lpstr' || value.type === 'lpwstr' || value.type === 'bstr';
const INTEGERS = new Set(['i1', 'i2', 'i4', 'int', 'ui1', 'ui2', 'ui4', 'uint']);

function builtInValue(kind: Kind, value: OlePropertyValue): KindValues[Kind] | undefined {
	switch (kind) {
		case 'text': return isText(value) ? value.value : undefined;
		case 'integer': return INTEGERS.has(value.type) ? (value as { value: number }).value : undefined;
		case 'boolean': return value.type === 'bool' ? value.value : undefined;
		case 'date': return value.type === 'filetime' ? dateOf(value.value) : undefined;
		case 'duration': return value.type === 'filetime' ? Number(value.value) / 10_000 : undefined;
		case 'thumbnail': return value.type === 'clipboard' ? { format: value.format, data: value.value } : undefined;
		case 'texts': return value.type === 'vector' && value.value.every(isText) ? value.value.map((item) => (item as { value: string }).value) : undefined;
		case 'headings': {
			if (value.type !== 'vector' || value.value.length % 2) return undefined;
			const pairs: { heading: string; count: number }[] = [];
			for (let i = 0; i < value.value.length; i += 2) {
				const heading = value.value[i]!, count = value.value[i + 1]!;
				if (!isText(heading) || count.type !== 'i4') return undefined;
				pairs.push({ heading: heading.value, count: count.value });
			}
			return pairs;
		}
	}
}

const INVALID = Symbol('invalid');
function builtInProperty(kind: Kind, input: unknown, current?: OlePropertyValue): OlePropertyValue | typeof INVALID {
	switch (kind) {
		case 'text': return typeof input === 'string' ? { type: current?.type === 'lpwstr' ? 'lpwstr' : 'lpstr', value: input } : INVALID;
		case 'integer': return typeof input === 'number' ? { type: 'i4', value: input } : INVALID;
		case 'boolean': return typeof input === 'boolean' ? { type: 'bool', value: input } : INVALID;
		case 'date': {
			const value = ticksOf(input as Date);
			return value === undefined ? INVALID : { type: 'filetime', value };
		}
		case 'duration': return typeof input === 'number' && input >= 0 && input <= Number.MAX_SAFE_INTEGER / 10_000
			? { type: 'filetime', value: BigInt(Math.round(input * 10_000)) } : INVALID;
		case 'thumbnail': {
			const { format, data } = (input ?? {}) as OleThumbnail;
			return data instanceof Uint8Array ? { type: 'clipboard', format, value: data } : INVALID;
		}
		default: return INVALID;
	}
}

function customValue(value: OlePropertyValue): OleCustomPropertyInput | undefined {
	if (isText(value) || value.type === 'bool') return value.value;
	if (INTEGERS.has(value.type) || value.type === 'r4' || value.type === 'r8') return (value as { value: number }).value;
	return value.type === 'filetime' ? dateOf(value.value) : undefined;
}
/** Office reads and writes these five types for custom properties. */
function customProperty(input: OleCustomPropertyInput | OlePropertyValue, current?: OlePropertyValue): OlePropertyValue | typeof INVALID {
	switch (typeof input) {
		case 'string': return { type: current?.type === 'lpwstr' ? 'lpwstr' : 'lpstr', value: input };
		case 'boolean': return { type: 'bool', value: input };
		case 'number': {
			if (!Number.isFinite(input)) return INVALID;
			// A property that already holds a float stays one when given a whole number.
			const whole = Number.isInteger(input) && input >= -0x80000000 && input <= 0x7fffffff && !Object.is(input, -0);
			return { type: whole && current?.type !== 'r8' ? 'i4' : 'r8', value: input };
		}
		case 'object': {
			if (input === null) return INVALID;
			if (!(input instanceof Date)) return input;
			const value = ticksOf(input);
			return value === undefined ? INVALID : { type: 'filetime', value };
		}
		default: return INVALID;
	}
}

/** Raw typed contents of one property-set stream; undefined when absent or malformed. */
export function readOlePropertySetStream(bytes: Uint8Array, stream: OlePropertyStreamKind, options?: OlePropertyReadOptions): OlePropertySetStream | undefined {
	const { name } = STREAMS[stream], content = readCompoundFileStream(bytes, [name]) ?? readCompoundFileStream(bytes, [name, PROPERTY_SET_CONTENTS]);
	return content && readOlePropertySets(content, options);
}

export interface OleDocumentPropertyValues {
	readonly builtIn: Partial<OleBuiltInPropertyValues>;
	readonly custom: readonly OleCustomProperty[];
}

/** Read built-in and custom document properties of any compound file, including PUB. */
export function readOleDocumentProperties(bytes: Uint8Array, options?: OlePropertyReadOptions): OleDocumentPropertyValues {
	const builtIn: Record<string, unknown> = {}, custom: OleCustomProperty[] = [];
	for (const stream of ['summary', 'document-summary'] as const) {
		const sets = readOlePropertySetStream(bytes, stream, options)?.propertySets ?? [];
		const main = new Map(sets.find((set) => set.fmtid === STREAMS[stream].fmtid)?.properties.map((item) => [item.id, item.value]));
		for (const [name, entry] of Object.entries(BUILT_IN)) {
			const stored = entry.stream === stream ? main.get(entry.id) : undefined;
			const value = stored && builtInValue(entry.kind, stored);
			if (value !== undefined) builtIn[name] = value;
		}
		if (stream === 'summary') continue;
		const user = sets.find((set) => set.fmtid === FMTID_USER_DEFINED_PROPERTIES)?.properties ?? [];
		const byId = new Map(user.map((item) => [item.id, item.value]));
		for (const { id, name, value } of user) {
			if (name === undefined) continue;
			const link = byId.get((id | LINKED_PROPERTY_BIT) >>> 0);
			custom.push({ name, value: customValue(value), property: value, ...(link && isText(link) ? { linkSource: link.value } : {}) });
		}
	}
	return { builtIn: builtIn as Partial<OleBuiltInPropertyValues>, custom };
}

/** Store a changed stream in place, or add a missing one with a canonical rebuild. */
function storeStream(bytes: Uint8Array, path: readonly string[], content: Uint8Array, exists: boolean): OleDocumentPropertyResult {
	if (exists) {
		const result = resizeCompoundFileStream(bytes, path, content);
		return result.ok ? result : { ok: false, bytes, reason: 'container-edit-refused' };
	}
	try {
		const { nodes, options } = listCompoundFile(bytes, { strict: true });
		// The in-place validator also recognizes encrypted and overlapping content.
		const probe = nodes.find((node) => node.data?.length);
		if (probe && replaceCompoundFileStream(bytes, probe.path, probe.data!) === bytes) return { ok: false, bytes, reason: 'container-edit-refused' };
		const output = buildCompoundFile([...nodes, { path: [...path], data: content }], options);
		listCompoundFile(output, { strict: true });
		return { ok: true, bytes: output };
	} catch {
		return { ok: false, bytes, reason: 'container-edit-refused' };
	}
}

/**
 * Create, change and delete document properties in one transaction. An
 * existing property stream is resized in place. A missing one is created by a
 * version-preserving canonical rebuild, which drops sector padding and slack.
 * Refusal returns the original bytes and a reason. Works on any compound file.
 */
export function editOleDocumentProperties(bytes: Uint8Array, edits: readonly OleDocumentPropertyEdit[], options: OleDocumentPropertyEditOptions = {}): OleDocumentPropertyResult {
	const result = editProperties(bytes, edits, options);
	if (result.ok || !options.repair || (result.reason !== 'container-edit-refused' && result.reason !== 'unreadable-property-stream')) return result;
	try {
		const dropUnreadable = typeof options.repair === 'object' && options.repair.dropUnreadable === true;
		const { bytes: rebuilt, warnings, dropped } = repairCompoundFile(bytes, { keepVersion: true, dropUnreadable });
		const repaired = editProperties(rebuilt, edits, options);
		return repaired.ok ? { ...repaired, repaired: { warnings, dropped } } : { ok: false, bytes, reason: repaired.reason };
	} catch {
		return result;
	}
}

function editProperties(bytes: Uint8Array, edits: readonly OleDocumentPropertyEdit[], options: OlePropertyEditOptions): OleDocumentPropertyResult {
	const refuse = (reason: OleDocumentPropertyFailure): OleDocumentPropertyResult => ({ ok: false, bytes, reason });
	const pending: Record<OlePropertyStreamKind, OlePropertyEdit[]> = { summary: [], 'document-summary': [] };
	const stored = (stream: OlePropertyStreamKind, fmtid: string) =>
		(edits.length ? readOlePropertySetStream(bytes, stream, { allowDamaged: options.dropDamaged }) : undefined)?.propertySets.find((set) => set.fmtid === fmtid)?.properties ?? [];
	const user = stored('document-summary', FMTID_USER_DEFINED_PROPERTIES);
	const main = { summary: stored('summary', FMTID_SUMMARY_INFORMATION), 'document-summary': stored('document-summary', FMTID_DOCUMENT_SUMMARY_INFORMATION) };
	for (const edit of edits) {
		if ('stream' in edit) {
			if (!Object.hasOwn(STREAMS, edit.stream)) return refuse('unsupported-property-set');
			pending[edit.stream].push(edit.edit);
			continue;
		}
		let value: OlePropertyValue | typeof INVALID | undefined;
		if ('builtIn' in edit) {
			if (!Object.hasOwn(BUILT_IN, edit.builtIn)) return refuse('invalid-property-name');
			const entry = BUILT_IN[edit.builtIn];
			value = edit.value === undefined ? undefined : builtInProperty(entry.kind, edit.value, main[entry.stream].find((item) => item.id === entry.id)?.value);
			if (value === INVALID) return refuse('invalid-property-value');
			pending[entry.stream].push({ fmtid: STREAMS[entry.stream].fmtid, id: entry.id, value });
			continue;
		}
		if (typeof edit.custom !== 'string') return refuse('invalid-property-name');
		const current = user.find((item) => item.name?.toUpperCase() === edit.custom.toUpperCase())?.value;
		value = edit.value === undefined ? undefined : customProperty(edit.value, current);
		if (value === INVALID) return refuse('invalid-property-value');
		pending['document-summary'].push({ fmtid: FMTID_USER_DEFINED_PROPERTIES, name: edit.custom, value });
	}
	let output = bytes;
	for (const stream of ['summary', 'document-summary'] as const) {
		if (!pending[stream].length) continue;
		const { name, fmtid } = STREAMS[stream];
		let file;
		try { file = parseOle2(output); } catch { return refuse('container-edit-refused'); }
		// Encrypted documents keep the real properties elsewhere ([MS-OFFCRYPTO] 2.3.5.4).
		if (['EncryptedSummary', 'EncryptedPackage', 'EncryptionInfo'].some((item) => file.findEntry([item]))) return refuse('encrypted-document');
		const path = streamPath(file, name), exists = file.findEntry(path) !== undefined, stored = readCompoundFileStream(output, path);
		if (exists && !stored) return refuse('unreadable-property-stream');
		// Some writers leave an empty stream behind.
		const content = stored?.length ? stored : createOlePropertySetStream(fmtid);
		const edited = editOlePropertySets(content, pending[stream], options);
		if (!edited.ok) return refuse(edited.reason);
		if (edited.bytes === content) continue;
		const result = storeStream(output, path, edited.bytes, exists);
		if (!result.ok) return refuse(result.reason);
		output = result.bytes;
	}
	return { ok: true, bytes: output };
}

/** Live view of a document's properties. Reads are detached snapshots; each
 * edit is one transaction and one document revision. */
export class OleDocumentProperties {
	readonly #read: () => Uint8Array;
	readonly #apply: (edits: readonly OleDocumentPropertyEdit[], options?: OlePropertyEditOptions) => void;
	constructor(read: () => Uint8Array, apply: (edits: readonly OleDocumentPropertyEdit[], options?: OlePropertyEditOptions) => void) {
		this.#read = read; this.#apply = apply; Object.freeze(this);
	}
	/** Built-in properties that are present and hold their documented type. */
	get builtIn(): Partial<OleBuiltInPropertyValues> { return readOleDocumentProperties(this.#read()).builtIn; }
	get custom(): readonly OleCustomProperty[] { return readOleDocumentProperties(this.#read()).custom; }
	/** Every stored property of a stream with its exact type. */
	propertySets(stream: OlePropertyStreamKind, options?: OlePropertyReadOptions): OlePropertySetStream | undefined { return readOlePropertySetStream(this.#read(), stream, options); }
	/** `builtIn` and `custom` together; `allowDamaged` also reads what is left of damaged streams. */
	read(options?: OlePropertyReadOptions): OleDocumentPropertyValues { return readOleDocumentProperties(this.#read(), options); }
	/** Create or change a built-in property; `undefined` deletes it. */
	setBuiltIn<K extends OleEditableBuiltInPropertyName>(name: K, value: OleBuiltInPropertyValues[K] | undefined): void {
		this.#apply([{ builtIn: name, value } as OleDocumentPropertyEdit]);
	}
	/** Create or change a custom property; `undefined` deletes it. Names compare without case. */
	setCustom(name: string, value: OleCustomPropertyInput | OlePropertyValue | undefined): void { this.#apply([{ custom: name, value }]); }
	/** Exact-type access by FMTID and property id or name. */
	editPropertySets(stream: OlePropertyStreamKind, edits: readonly OlePropertyEdit[], options?: OlePropertyEditOptions): void { this.#apply(edits.map((edit) => ({ stream, edit })), options); }
	/** Apply several edits as one transaction. */
	update(edits: readonly OleDocumentPropertyEdit[], options?: OlePropertyEditOptions): void { this.#apply(edits, options); }
}
