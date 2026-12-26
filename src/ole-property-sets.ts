/**
 * [MS-OLEPS] property-set streams: SummaryInformation,
 * DocumentSummaryInformation and its user-defined section.
 *
 * Editing moves whole property slots and rewrites the offsets that point at
 * them. Properties that are not edited, including types this package cannot
 * decode, keep their stored bytes.
 *
 * @module ole-property-sets
 */
import {
	decodeCodePageText,
	decodePropertySlot,
	encodeCodePageText,
	encodePropertySlot,
	MAX_VECTOR_ELEMENTS,
	needsVersion1,
	referencedElement,
	usesCodePage,
	type VectorBudget,
} from './ole-property-codec.js';
import {
	FMTID_DOCUMENT_SUMMARY_INFORMATION,
	FMTID_SUMMARY_INFORMATION,
	FMTID_USER_DEFINED_PROPERTIES,
	formatGuid,
	OlePropertyError,
	parseGuid,
	type OleProperty,
	type OlePropertyDamage,
	type OlePropertyEdit,
	type OlePropertyEditOptions,
	type OlePropertyReadOptions,
	type OlePropertyEditResult,
	type OlePropertySetStream,
	type OlePropertyValue,
} from './ole-property-types.js';

/** [MS-OLEPS] 2.21: recommended limit for a whole property-set stream. */
export const MAX_PROPERTY_SET_STREAM = 2_097_152;
/** Stream of a property set that is a storage. */
export const PROPERTY_SET_CONTENTS = 'CONTENTS';
/** [MS-OSHARED] 2.3.3.2.3.3: a linked property's source is stored under its id combined with this bit. */
export const LINKED_PROPERTY_BIT = 0x01000000;
/** [MS-OLEPS] 2.18.3: the language of the set, as a ui4 language code. */
const LOCALE = 0x80000000;
const DICTIONARY = 0, CODE_PAGE = 1, UTF16 = 1200, UTF8 = 65001;
const HEADER = 28, SECTION_HEADER = 20;

interface Entry { id: number; raw: Uint8Array; offset: number }
interface Name { id: number; name: string }
interface Section {
	fmtid: string;
	start: number;
	end: number;
	/** Bytes between the property table and the first property. */
	lead: Uint8Array;
	/** In table order; `offset` keeps the physical order. */
	entries: Entry[];
	/** Undefined while the stored section bytes are still current. */
	layout?: 'patched' | 'moved';
}
interface Parsed { header: Uint8Array; sections: Section[]; damage: OlePropertyDamage[] }

const align = (value: number) => (value + 3) & ~3;
const u32At = (bytes: Uint8Array, at: number) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(at, true);

/** Damage stays with the property or set it is in: what can be told apart is still read. */
function parseSection(bytes: Uint8Array, fmtid: string, start: number, limit: number, damage: OlePropertyDamage[]): Section {
	const stored = u32At(bytes, start), sound = stored >= 8 && start + stored <= limit, size = sound ? stored : limit - start;
	const count = u32At(bytes, start + 4), section = bytes.subarray(start, start + size);
	if (!sound || count > (size - 8) / 8) damage.push({ fmtid, reason: 'set-size' });
	const listed = count > (size - 8) / 8 ? 0 : count, table = 8 + listed * 8;
	const ids = new Set<number>(), offsets = new Set<number>(), entries: Entry[] = [];
	for (let i = 0; i < listed; i++) {
		const id = u32At(section, 8 + i * 8), offset = u32At(section, 12 + i * 8);
		// Office stores unaligned offsets after vectors of unpadded strings.
		if (offset < table || offset + 4 > size) damage.push({ fmtid, id, reason: 'property-offset' });
		else if (ids.has(id)) damage.push({ fmtid, id, reason: 'duplicate-id' });
		else {
			if (offsets.has(offset)) damage.push({ fmtid, id, reason: 'shared-value' });
			ids.add(id);
			offsets.add(offset);
			entries.push({ id, offset, raw: section });
		}
	}
	const starts = [...offsets].sort((a, b) => a - b), ends = new Map(starts.map((offset, index) => [offset, starts[index + 1] ?? size]));
	const readable = entries.filter((entry) => {
		entry.raw = section.subarray(entry.offset, ends.get(entry.offset));
		if (entry.raw.length >= 4) return true;
		damage.push({ fmtid, id: entry.id, reason: 'property-offset' });
		return false;
	});
	return { fmtid, start, end: start + size, lead: section.subarray(table, starts[0] ?? size), entries: readable };
}

function parse(bytes: Uint8Array): Parsed | undefined {
	if (bytes.length < HEADER + SECTION_HEADER || bytes.length > MAX_PROPERTY_SET_STREAM) return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const count = view.getUint32(24, true), headerEnd = HEADER + count * SECTION_HEADER;
	if (view.getUint16(0, true) !== 0xfffe || view.getUint16(2, true) > 1 || count < 1 || count > 2 || headerEnd > bytes.length) return undefined;
	const listed = Array.from({ length: count }, (_, i) => {
		const at = HEADER + i * SECTION_HEADER;
		return { fmtid: formatGuid(bytes.subarray(at, at + 16)), start: view.getUint32(at + 16, true) };
	});
	const sections: Section[] = [], damage: OlePropertyDamage[] = [];
	for (const { fmtid, start } of listed) {
		if (start >= headerEnd && start + 8 <= bytes.length && !sections.some((other) => other.fmtid === fmtid || (start >= other.start && start < other.end))) {
			// A set whose size is wrong ends at the next one at the latest.
			const limit = listed.reduce((end, other) => other.start > start ? Math.min(end, other.start) : end, bytes.length);
			if (limit - start >= 8) {
				sections.push(parseSection(bytes, fmtid, start, limit, damage));
				continue;
			}
		}
		damage.push({ fmtid, reason: 'set-position' });
	}
	return sections.length ? { header: bytes.subarray(0, HEADER), sections, damage } : undefined;
}

const find = (section: Section, id: number) => section.entries.find((entry) => entry.id === id);
function codePageOf(section: Section): number | undefined {
	const raw = find(section, CODE_PAGE)?.raw;
	return raw && raw.length >= 6 && u32At(raw, 0) === 2 ? raw[4]! | (raw[5]! << 8) : undefined;
}

/** Undefined for a dictionary that cannot be decoded completely. */
function readDictionary(section: Section): Name[] | undefined {
	const raw = find(section, DICTIONARY)?.raw;
	if (!raw) return [];
	const codePage = codePageOf(section), count = u32At(raw, 0), names: Name[] = [];
	if (count > (raw.length - 4) / 8) return undefined;
	let at = 4;
	for (let i = 0; i < count; i++) {
		if (at + 8 > raw.length) return undefined;
		const id = u32At(raw, at), length = u32At(raw, at + 4) * (codePage === UTF16 ? 2 : 1);
		at += 8;
		if (length > raw.length - at) return undefined;
		const text = decodeCodePageText(raw.subarray(at, at + length), codePage);
		if (text === undefined) return undefined;
		names.push({ id, name: text.replace(/\0+$/, '') });
		at += codePage === UTF16 ? align(length) : length;
	}
	return names;
}

function encodeDictionary(names: readonly Name[], codePage: number | undefined): Uint8Array {
	const parts = names.map(({ id, name }) => {
		if (codePage === undefined) throw new OlePropertyError('missing-code-page');
		const text = encodeCodePageText(`${name}\0`, codePage);
		if (!text) throw new OlePropertyError('unencodable-text');
		const part = new Uint8Array(8 + (codePage === UTF16 ? align(text.length) : text.length)), view = new DataView(part.buffer);
		view.setUint32(0, id, true);
		view.setUint32(4, codePage === UTF16 ? text.length / 2 : text.length, true);
		part.set(text, 8);
		return part;
	});
	const raw = new Uint8Array(align(4 + parts.reduce((sum, part) => sum + part.length, 0)));
	new DataView(raw.buffer).setUint32(0, names.length, true);
	let at = 4;
	for (const part of parts) { raw.set(part, at); at += part.length; }
	return raw;
}

/** Decode every property of a raw property-set stream. Undefined when its structure is malformed.
 * With `allowDamaged` the properties that a defect does not concern are still read. */
export function readOlePropertySets(bytes: Uint8Array, options: OlePropertyReadOptions = {}): OlePropertySetStream | undefined {
	const parsed = parse(bytes);
	if (!parsed || (parsed.damage.length && !options.allowDamaged)) return undefined;
	const budget: VectorBudget = { remaining: MAX_VECTOR_ELEMENTS };
	return {
		version: parsed.header[2]!,
		systemIdentifier: u32At(parsed.header, 4),
		clsid: formatGuid(parsed.header.subarray(8, 24)),
		propertySets: parsed.sections.map((section) => {
			const codePage = codePageOf(section), names = new Map<number, string>();
			for (const { id, name } of readDictionary(section) ?? []) if (!names.has(id)) names.set(id, name);
			const properties: OleProperty[] = [];
			for (const entry of section.entries) {
				if (entry.id === DICTIONARY) continue;
				const name = names.get(entry.id), { value } = decodePropertySlot(entry.raw, codePage, budget);
				properties.push(name === undefined ? { id: entry.id, value } : { id: entry.id, name, value });
			}
			return { fmtid: section.fmtid, ...(codePage === undefined ? {} : { codePage }), properties };
		}),
		...(parsed.damage.length ? { damage: parsed.damage } : {}),
	};
}

/** A replacement that fits keeps the old slot size, so nothing else moves. */
function replace(section: Section, entry: Entry, raw: Uint8Array): void {
	if (raw.length > entry.raw.length) {
		section.layout = 'moved';
		entry.raw = raw;
		return;
	}
	const slot = new Uint8Array(entry.raw.length);
	slot.set(raw);
	entry.raw = slot;
	section.layout ??= 'patched';
}
function store(section: Section, id: number, raw: Uint8Array, first = false): void {
	const entry = find(section, id);
	if (entry) return replace(section, entry, raw);
	const offsets = section.entries.map((item) => item.offset);
	// New slots sort after (or, for a dictionary, before) every stored one.
	const added = { id, raw, offset: offsets.length ? (first ? offsets.reduce((a, b) => Math.min(a, b)) - 1 : offsets.reduce((a, b) => Math.max(a, b)) + 1) : 0 };
	if (first) section.entries.unshift(added); else section.entries.push(added);
	section.layout = 'moved';
}
function drop(section: Section, id: number): void {
	const index = section.entries.findIndex((entry) => entry.id === id);
	if (index < 0) return;
	section.entries.splice(index, 1);
	section.layout = 'moved';
}

/** Re-encode every code page string as UTF-8, which is how Office 16 itself
 * stores text its previous code page cannot represent. */
function convertToUtf8(section: Section): void {
	const codePage = codePageOf(section), names = readDictionary(section);
	if (codePage === undefined) throw new OlePropertyError('missing-code-page');
	if (codePage === UTF8 || codePage === UTF16 || !names) throw new OlePropertyError('unencodable-text');
	const converted = new Map<Entry, Uint8Array>();
	const budget: VectorBudget = { remaining: MAX_VECTOR_ELEMENTS };
	for (const entry of section.entries) {
		if (entry.id === DICTIONARY || entry.id === CODE_PAGE) continue;
		const { value, packed } = decodePropertySlot(entry.raw, codePage, budget), uses = usesCodePage(value);
		// Text that cannot be read in the old code page would become wrong text.
		if (uses === undefined) throw new OlePropertyError('unencodable-text');
		if (!uses) continue;
		try { converted.set(entry, encodePropertySlot(value, UTF8, packed ?? false)); }
		catch { throw new OlePropertyError('unencodable-text'); }
	}
	for (const [entry, raw] of converted) replace(section, entry, raw);
	if (find(section, DICTIONARY)) store(section, DICTIONARY, encodeDictionary(names, UTF8));
	const page = new Uint8Array(find(section, CODE_PAGE)!.raw);
	new DataView(page.buffer).setUint16(4, UTF8, true);
	store(section, CODE_PAGE, page);
}
/** Run an encoder, converting the section to UTF-8 once if its text does not fit. */
function encodeIn(section: Section, encode: (codePage: number | undefined) => Uint8Array): Uint8Array {
	try { return encode(codePageOf(section)); }
	catch (error) {
		if (!(error instanceof OlePropertyError) || error.reason !== 'unencodable-text') throw error;
	}
	convertToUtf8(section);
	return encode(UTF8);
}

function newSection(fmtid: string, start: number): Section {
	const section: Section = { fmtid, start, end: start, lead: new Uint8Array(), entries: [], layout: 'moved' };
	const page = new Uint8Array(8), view = new DataView(page.buffer);
	view.setUint32(0, 2, true);
	view.setUint16(4, 1252, true);
	if (fmtid === FMTID_USER_DEFINED_PROPERTIES) store(section, DICTIONARY, encodeDictionary([], 1252));
	store(section, CODE_PAGE, page);
	return section;
}

/** Case-insensitive, as [MS-OLEPS] 2.18.1 requires without a case-sensitive Behavior property. */
const sameName = (a: string, b: string) => a.toUpperCase() === b.toUpperCase();

/** Where the values that a set in a storage refers to are kept: gives the reference its name, or throws. */
export type ElementReference = (edit: OlePropertyEdit, id: number) => OlePropertyValue;

function applyEdit(section: Section, edit: OlePropertyEdit, version: (value: OlePropertyValue) => void, refer?: ElementReference): void {
	const user = section.fmtid === FMTID_USER_DEFINED_PROPERTIES;
	let { id } = edit;
	const locale = id === LOCALE && edit.name === undefined && (edit.value === undefined || edit.value.type === 'ui4');
	if (id !== undefined && !locale && (!Number.isInteger(id) || id < 2 || id > (user ? 0xffffff : 0x7fffffff))) throw new OlePropertyError('invalid-property-id');
	let names: Name[] | undefined;
	if (edit.name !== undefined) {
		const { name } = edit;
		if (typeof name !== 'string' || !name || name.length > 255 || name.includes('\0')) throw new OlePropertyError('invalid-property-name');
		names = readDictionary(section);
		if (!names) throw new OlePropertyError('invalid-property-name');
		const known = names.find((item) => sameName(item.name, name));
		if (known && id !== undefined && known.id !== id) throw new OlePropertyError('invalid-property-name');
		id ??= known?.id;
		if (id === undefined) {
			if (edit.value === undefined) return;
			const used = [...section.entries.map((entry) => entry.id), ...names.map((item) => item.id)].map((value) => value > 0xffffff ? value & 0xffffff : value);
			id = used.reduce((a, b) => Math.max(a, b), 1) + 1;
			if (id > 0xffffff) throw new OlePropertyError('invalid-property-id');
		}
	}
	if (id === undefined) throw new OlePropertyError('invalid-property-id');
	const existing = find(section, id);
	if (edit.value === undefined) {
		if (!existing) return;
		drop(section, id);
		if (user) drop(section, (id | LINKED_PROPERTY_BIT) >>> 0);
		const known = readDictionary(section);
		if (known?.some((item) => item.id === id)) store(section, DICTIONARY, encodeDictionary(known.filter((item) => item.id !== id), codePageOf(section)));
		return;
	}
	// A user-defined property without a name would be unreachable for Office.
	if (user && !existing && !locale && edit.name === undefined) throw new OlePropertyError('invalid-property-name');
	// [MS-OLEPS] 2.10; Office keeps its three property sets in a stream, where such types are not allowed (2.2).
	const element = edit.value && referencedElement(edit.value);
	const value = element !== undefined && refer && !user ? refer(edit, id) : edit.value;
	if (element !== undefined && (!refer || user) && (element !== `prop${id}` || user || section.fmtid === FMTID_SUMMARY_INFORMATION || section.fmtid === FMTID_DOCUMENT_SUMMARY_INFORMATION))
		throw new OlePropertyError('invalid-property-value');
	const codePage = codePageOf(section);
	const before = existing && decodePropertySlot(existing.raw, codePage, { remaining: MAX_VECTOR_ELEMENTS });
	// Strings of a vector are padded ([MS-OLEPS] 2.5), and Windows refuses a set in which they are not. Only the
	// headings and parts of a document are stored without ([MS-OSHARED] 2.3.3.1.5).
	const packed = before?.packed ?? section.fmtid === FMTID_DOCUMENT_SUMMARY_INFORMATION;
	if (names && !names.some((item) => item.id === id)) {
		const next = [...names, { id, name: edit.name! }];
		store(section, DICTIONARY, encodeIn(section, (page) => encodeDictionary(next, page)), true);
	}
	// Assigning a value replaces a link to document content.
	if (user) drop(section, (id | LINKED_PROPERTY_BIT) >>> 0);
	const raw = encodeIn(section, (page) => encodePropertySlot(value, page, packed));
	version(value);
	if (before && before.value.type !== 'unknown') {
		const current = encodeIn(section, (page) => encodePropertySlot(before.value, page, packed));
		if (current.length === raw.length && current.every((byte, index) => byte === raw[index])) return;
	}
	store(section, id, raw);
}

function sectionBytes(source: Uint8Array, section: Section): Uint8Array {
	if (!section.layout) return source.subarray(section.start, section.end);
	if (section.layout === 'patched') {
		const bytes = new Uint8Array(source.subarray(section.start, section.end));
		for (const entry of section.entries) bytes.set(entry.raw, entry.offset);
		return bytes;
	}
	const { entries, lead } = section, table = 8 + entries.length * 8;
	const ordered = [...entries].sort((a, b) => a.offset - b.offset), offsets = new Map<Entry, number>();
	let at = table + lead.length;
	for (const entry of ordered) { at = align(at); offsets.set(entry, at); at += entry.raw.length; }
	const bytes = new Uint8Array(align(at)), view = new DataView(bytes.buffer);
	view.setUint32(0, bytes.length, true);
	view.setUint32(4, entries.length, true);
	entries.forEach((entry, index) => {
		view.setUint32(8 + index * 8, entry.id, true);
		view.setUint32(12 + index * 8, offsets.get(entry)!, true);
		bytes.set(entry.raw, offsets.get(entry)!);
	});
	bytes.set(lead, table);
	return bytes;
}

function assemble(source: Uint8Array, { header, sections }: Parsed, storedSections: number, version: number): Uint8Array {
	const headerEnd = HEADER + sections.length * SECTION_HEADER;
	const parts: { at: number; bytes: Uint8Array }[] = [], starts = new Map<Section, number>();
	let from = HEADER + storedSections * SECTION_HEADER, at = headerEnd;
	const push = (bytes: Uint8Array) => { parts.push({ at, bytes }); at += bytes.length; };
	const ordered = [...sections].sort((a, b) => a.start - b.start);
	for (const section of ordered) {
		if (section.start > from) push(source.subarray(from, section.start));
		if (section.layout === 'moved') at = align(at);
		starts.set(section, at);
		push(sectionBytes(source, section));
		from = Math.max(from, section.end);
	}
	const tail = source.subarray(from);
	let length = at + tail.length;
	// Office pads these streams with zeros to 4096 bytes: growth uses that space first.
	if (tail.every((byte) => byte === 0)) length = Math.max(at, source.length);
	else push(tail);
	if (length > MAX_PROPERTY_SET_STREAM) throw new OlePropertyError('property-set-too-large');
	const bytes = new Uint8Array(length), view = new DataView(bytes.buffer);
	bytes.set(header);
	view.setUint16(2, version, true);
	view.setUint32(24, sections.length, true);
	sections.forEach((section, index) => {
		bytes.set(parseGuid(section.fmtid)!, HEADER + index * SECTION_HEADER);
		view.setUint32(HEADER + index * SECTION_HEADER + 16, starts.get(section)!, true);
	});
	for (const part of parts) bytes.set(part.bytes, part.at);
	return bytes;
}

/**
 * Apply edits to a raw property-set stream as one transaction. Properties can
 * be added, grown, shrunk, retyped and deleted; every other slot keeps its
 * bytes. Text the property set's code page cannot represent converts that set
 * to UTF-8. A missing user-defined section is added to a
 * DocumentSummaryInformation stream. Unchanged input is returned by reference.
 * A damaged stream is refused unless `dropDamaged` is set.
 */
export function editOlePropertySets(bytes: Uint8Array, edits: readonly OlePropertyEdit[], options: OlePropertyEditOptions = {}): OlePropertyEditResult {
	return editSets(bytes, edits, options);
}
/** `editOlePropertySets` for a set that is a storage, when `refer` is given. */
export function editSets(bytes: Uint8Array, edits: readonly OlePropertyEdit[], options: OlePropertyEditOptions, refer?: ElementReference): OlePropertyEditResult {
	const parsed = parse(bytes);
	if (!parsed || (parsed.damage.length && !options.dropDamaged)) return { ok: false, bytes, reason: 'invalid-property-set' };
	const stored = parsed.sections.length;
	if (parsed.damage.length && edits.length) for (const section of parsed.sections) section.layout = 'moved';
	try {
		let version = parsed.header[2]!;
		for (const edit of edits) {
			const guid = parseGuid(String(edit.fmtid));
			const fmtid = guid ? formatGuid(guid) : '';
			let section = parsed.sections.find((item) => item.fmtid === fmtid);
			if (!section) {
				if (edit.value === undefined && fmtid) continue;
				if (fmtid !== FMTID_USER_DEFINED_PROPERTIES || parsed.sections.length !== 1 || parsed.sections[0]!.fmtid !== FMTID_DOCUMENT_SUMMARY_INFORMATION)
					throw new OlePropertyError('unsupported-property-set');
				section = newSection(fmtid, parsed.sections[0]!.end);
				parsed.sections.push(section);
			}
			applyEdit(section, edit, (value) => {
				if (!needsVersion1(value)) return;
				// [MS-OSHARED] 2.3.3.2.3 fixes streams with user-defined properties at version 0.
				if (parsed.sections.some((item) => item.fmtid === FMTID_USER_DEFINED_PROPERTIES)) throw new OlePropertyError('invalid-property-value');
				version = 1;
			}, refer);
		}
		if (parsed.sections.every((section) => !section.layout)) return { ok: true, bytes };
		// Bytes outside the sets of a damaged stream are what is left of the damage.
		const output = parsed.damage.length ? assemble(new Uint8Array(), parsed, 0, version) : assemble(bytes, parsed, stored, version);
		if (!readOlePropertySets(output)) return { ok: false, bytes, reason: 'invalid-property-set' };
		return { ok: true, bytes: output };
	} catch (error) {
		if (error instanceof OlePropertyError) return { ok: false, bytes, reason: error.reason };
		throw error;
	}
}

/** An empty property-set stream (code page 1252) to pass to `editOlePropertySets`. */
export function createOlePropertySetStream(fmtid: string = FMTID_SUMMARY_INFORMATION): Uint8Array {
	const guid = parseGuid(fmtid);
	if (!guid) throw new TypeError('Invalid property-set FMTID');
	const header = new Uint8Array(HEADER), view = new DataView(header.buffer);
	view.setUint16(0, 0xfffe, true);
	// PropertySetSystemIdentifier ([MS-OSHARED] 2.3.3.1.1): Windows, version 10.0, as Office 16 writes it.
	view.setUint32(4, 0x0002000a, true);
	const start = HEADER + SECTION_HEADER;
	return assemble(new Uint8Array(start), { header, sections: [newSection(formatGuid(guid), start)], damage: [] }, 1, 0);
}
