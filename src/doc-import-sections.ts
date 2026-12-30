/**
 * Section breaks that come along with text of another document. Each brings the
 * page setup of the section it ends, with its headers and footers; the text
 * after the last break stands in the section that was there.
 *
 * @module doc-import-sections
 */
import type { TableUpdates } from './doc-edit-cp.js';
import { refuse } from './doc-edit-error.js';
import { writeParts } from './doc-edit-parts.js';
import { concatBytes, filterPrls } from './doc-edit-prl.js';
import { createHeaderStory, HEADERS, headerStarts, headerTable, plcBytes, SECTIONS, sectionTable, SEPARATORS, SLOTS } from './doc-edit-sections.js';
import { tailOffset, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import { importDrawings } from './doc-import-drawings.js';
import type { Companion, Place, Step } from './doc-import-notes.js';
import type { TextImport } from './doc-import-text.js';

/** Offset of the place of the properties in a Sed. */
const PROPERTIES = 2;
const NO_PROPERTIES = 0xffffffff;
/** The number of the editing session, which Word leaves out. */
const SESSION = 0x703a;
/** Page setup that a tracked change has set names its author by number. */
const TRACKED: ReadonlySet<number> = new Set([0xd227, 0xd243]);

const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);

/** Index of the first of the sections that end in `[start, end)`, and how many there are. */
export function sectionsIn(src: EditSource, start: number, end: number): { first: number; count: number } {
	const own = src.structure.sections.slice(0, -1).filter((s) => s.end > start && s.end <= end);
	return { first: own[0]?.index ?? 0, count: own.length };
}

/** The properties of a section as they are stored, without their length. */
function properties(other: EditSource, sed: Uint8Array): Uint8Array | undefined {
	const { word } = other.ctx, at = view(sed).getUint32(PROPERTIES, true);
	if (at === NO_PROPERTIES) return undefined;
	const size = at + 2 <= word.length ? view(word).getUint16(at, true) : skip('unsupported-content');
	if (at + 2 + size > word.length) return skip('unsupported-content');
	const grpprl = word.slice(at + 2, at + 2 + size);
	if (filterPrls(grpprl, (op) => TRACKED.has(op)).length) return skip('unsupported-content');
	return filterPrls(grpprl, (op) => op !== SESSION);
}

/** Text, fields and drawings in the headers and footers of the sections, all in one piece. */
function headerText(from: TextImport, first: number, count: number) {
	const { other } = from, starts = headerStarts(other)?.slice(SEPARATORS + SLOTS * first, SEPARATORS + SLOTS * (first + count) + 1);
	if (!starts || starts[0] === starts.at(-1)) return undefined;
	const base = other.ctx.extents.headers.start, start = base + starts[0]!, end = base + starts.at(-1)!;
	const shapes = other.objects.floatingShapes.filter((x) => x.cp >= start && x.cp < end).map((x) => x.cp);
	return {
		...from.story(start, end, { known: new Set(shapes), dropped: new Set() }),
		starts: starts.map((cp) => cp - starts[0]!),
		drawings: shapes.length ? importDrawings(from, 'headers', start, end, (cp) => cp - start, 'headers') : undefined,
	};
}

/** Sections that end in `[start, end)` of the other document. */
export function importSections(from: TextImport, start: number, end: number, place: Place): Companion | undefined {
	const { other } = from, { first, count } = sectionsIn(other, start, end);
	if (!count) return undefined;
	const theirs = sectionTable(other), own = Array.from({ length: count }, (_, i) => first + i);
	const setups = own.map((i) => ({ sed: theirs.data[i]!, properties: properties(other, theirs.data[i]!), end: other.structure.sections[i]!.end }));
	const headers = headerText(from, first, count);
	/** Where the properties are stored, once they are. */
	const places: number[] = [];
	const at = (s: EditSource, cp: number) => {
		const index = s.structure.sections.findIndex((x) => cp >= x.start && cp < x.end);
		return index < 0 ? refuse('no-sections') : index;
	};
	const store: Step = (s) => {
		let next = tailOffset(s.ctx);
		places.length = 0;
		const stored = setups.map(({ properties: grpprl }) => {
			places.push(grpprl ? next : NO_PROPERTIES);
			if (!grpprl) return new Uint8Array(0);
			const size = 2 + grpprl.length, bytes = new Uint8Array(size + (size & 1));
			view(bytes).setUint16(0, grpprl.length, true);
			bytes.set(grpprl, 2);
			next += bytes.length;
			return bytes;
		});
		return { bytes: writeEdit(s, { tail: concatBytes(stored) }), text: s.ctx.text, moves: [] };
	};
	/** Fill the empty slots of the sections, the first of which is the one with the text at `cp`. */
	const fill = (cp: number): Step => (s) => {
		const { block, fieldMarks, starts, drawings } = headers!, slots = headerStarts(s) ?? refuse('no-header-story');
		const slot = SEPARATORS + SLOTS * at(s, cp), length = block.text.length, to = s.ctx.extents.headers.start + slots[slot]!;
		const next = [...slots.slice(0, slot), ...starts.map((x) => slots[slot]! + x), ...slots.slice(slot + SLOTS * count + 1).map((x) => x + length)];
		const references = drawings?.references?.(s, to);
		const tables: TableUpdates = new Map([[HEADERS, headerTable(next)], ...(drawings?.tables?.(s, to, length) ?? [])]);
		const change = { at: to, removed: 0, inserted: length, fieldMarks, skip: new Set([HEADERS]), ...(references ? { references } : {}) };
		return writeParts(s, [{ from: to, to, block, change }], tables);
	};
	return {
		items: { ...headers?.drawings?.items, pictures: (headers?.pictures ?? 0) + (headers?.drawings?.items.pictures ?? 0) },
		before: () => [store, ...(headers ? [(s: EditSource) => (headerStarts(s) ? { bytes: s.bytes, text: s.ctx.text, moves: [] } : createHeaderStory(s, false))] : [])],
		tables(s, cp, moved) {
			const table = sectionTable(s), index = at(s, cp), slots = headerStarts(s);
			const added = setups.map(({ sed }, i) => {
				const copy = sed.slice();
				view(copy).setUint32(PROPERTIES, places[i]!, true);
				return copy;
			});
			const tables: TableUpdates = new Map([[SECTIONS, plcBytes(
				[...table.cps.slice(0, index + 1), ...setups.map((x) => cp + place(x.end)), ...table.cps.slice(index + 1).map((x) => x + moved)],
				[...table.data.slice(0, index), ...added, ...table.data.slice(index)],
			)]]);
			if (slots) {
				const slot = SEPARATORS + SLOTS * index;
				tables.set(HEADERS, headerTable([...slots.slice(0, slot), ...Array.from({ length: SLOTS * count }, () => slots[slot]!), ...slots.slice(slot)]));
			}
			return tables;
		},
		after: (cp) => [
			(s) => ({ bytes: s.bytes, text: s.ctx.text, moves: [], items: { sections: count, headersFooters: headerStarts(s) ? SLOTS * count : 0 } }),
			...(headers ? [...(headers.drawings?.before?.(0) ?? []), fill(cp)] : []),
		],
	};
}
