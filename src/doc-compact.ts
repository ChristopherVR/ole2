/**
 * Write a document anew from what it still uses. Edits append to the streams
 * and leave what they replace behind as unreferenced bytes; here the document,
 * table and `Data` streams are laid out again with only the text, formatting
 * and pictures that can be reached from the file information block, in a new
 * compound file without old sectors.
 *
 * @module doc-compact
 */
import { damagedTables } from './doc-compact-damage.js';
import type { DocCompactLoss } from './doc-compact-damage.js';
import { unusedNames } from './doc-compact-names.js';
import { fibSize, hasAutoText, swapDocuments } from './doc-autotext.js';
import { assertKnownTables, isDiscardable } from './doc-edit-cp.js';
import { DrawingEditor, DRAWINGS } from './doc-edit-drawing.js';
import type { ArtNode } from './doc-edit-drawing.js';
import { refuse } from './doc-edit-error.js';
import { listLevelBytes } from './doc-edit-lists.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, joinPrls, prl, splitPrls } from './doc-edit-prl.js';
import type { RawPrl } from './doc-edit-prl.js';
import { DataStore, openEditSource, PrcList, readBlock, storeBlock } from './doc-edit-source.js';
import type { EditBlock, EditParagraph, EditRun, EditSource, StoredBlock } from './doc-edit-source.js';
import { ART, readArtRecord } from './doc-officeart.js';
import { firstRunEndingAfter } from './doc-fkp-runs.js';
import { buildBteTableBytes } from './ole-document-doc-fkp.js';
import { buildClxBytes } from './ole-document-doc-pieces.js';
import { listCompoundFile, buildCompoundFile } from './ole2-tree-write.js';
import { wholeSectors } from './ole-document-doc-cfb.js';

const PAGE = 512;
const PAIRS = 154;
/** A FILETIME instead of a place ([MS-DOC] 2.5.6 dwLowDateTime). */
const TIME = 87;
/** A piece number needs 22 bits, a second block 16 ([MS-DOC] 2.5.2 pnNext). */
const MAX_WORD = 0x3fffff * PAGE;
const [STYLES, SECTIONS, CHARACTER_PAGES, PARAGRAPH_PAGES, CLX, FONT_FILES, LISTS] = [1, 6, 12, 13, 33, 61, 73];
/** The place of the original style sheet and another pair without a meaning. */
const IGNORED = new Set([0, 95]);
/** Pairs without a meaning in [MS-DOC], where Word keeps the theme. */
const THEME = new Set([181, 182]);
const COMMENTS = 4, BOOKMARKS = 22, COMMENT_STARTS = 42;
const PICTURE = 0x6a03, FORM_DATA = 0x0806, OLE = 0x080a, OBJECT = 0x680e, TABLE_PROPERTIES = 0x646b, STYLE = 0x4600;

const viewOf = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const u32 = (v: number) => [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, v >>> 24];
const operand = (p: RawPrl) => viewOf(p.bytes).getUint32(2, true);
const even = (n: number) => n + (n & 1);

/** Records of the old `Data` stream moved to the new one, each only once. */
class DataRecords {
	readonly store = new DataStore(undefined);
	readonly #old: Uint8Array | undefined;
	readonly #moved = new Map<number, number>();
	constructor(old: Uint8Array | undefined) {
		this.#old = old;
	}

	/** New offset of the record at `at`, or undefined when there is none. */
	move(at: number, kind: 'picture' | 'properties'): number | undefined {
		const known = this.#moved.get(at);
		if (known !== undefined) return known;
		const old = this.#old, header = kind === 'picture' ? 6 : 2;
		if (!old || at + header > old.length) return undefined;
		// PICFAndOfficeArtData and NilPICFAndBinData start with their size, a PrcData with that of its grpprl.
		const size = kind === 'picture' ? viewOf(old).getInt32(at, true) : 2 + viewOf(old).getUint16(at, true);
		if (size < header || size > old.length - at) return undefined;
		const place = this.store.add(old.subarray(at, at + size));
		this.#moved.set(at, place);
		return place;
	}
}

/** How many damaged records were left out. */
type Lost = Record<'picture' | 'form-data', number>;

/** Character formatting with its picture moved; a location that no character uses becomes 0, as Word writes it for field marks. */
function moveCharacter(run: EditRun, text: string, records: DataRecords, storages: Set<string>, lost?: Lost): Uint8Array {
	const prls = splitPrls(run.grpprl);
	if (!prls.some((p) => p.opcode === PICTURE || p.opcode === OBJECT)) return run.grpprl;
	const ole = prls.filter((p) => p.opcode === OLE).at(-1)?.bytes[2] === 1;
	const picture = text.includes('\u0001');
	const form = prls.filter((p) => p.opcode === FORM_DATA).at(-1)?.bytes[2] === 1;
	const last = prls.filter((p) => p.opcode === PICTURE).at(-1);
	return joinPrls(prls.flatMap((p) => {
		if (p.opcode === OBJECT) storages.add(`_${operand(p)}`);
		if (p.opcode !== PICTURE) return [p];
		if (p !== last) return [];
		const none = { opcode: PICTURE, bytes: prl(PICTURE, 0, 0, 0, 0) };
		// With sprmCFOle2 the number names a storage, except on the picture character.
		if (ole) storages.add(`_${operand(p)}`);
		if (!picture) return [ole ? p : none];
		const at = records.move(operand(p), 'picture');
		if (at === undefined && !ole && lost) {
			lost[form ? 'form-data' : 'picture']++;
			return [];
		}
		if (at === undefined) return ole ? [p] : refuse('invalid-picture');
		return [{ opcode: PICTURE, bytes: prl(PICTURE, ...u32(at)) }];
	}));
}

function moveParagraph(p: EditParagraph, records: DataRecords): EditParagraph {
	const { istd, grpprl } = p.expanded ?? p;
	let prls = splitPrls(grpprl);
	// Formatting kept in the Data stream starts with the style, which is written on its own again.
	if (p.expanded && prls[0]?.opcode === STYLE) prls = prls.slice(1);
	// A pointer the reader could not follow.
	if (prls.some((x) => x.opcode === 0x6646 || x.opcode === 0x6645)) refuse('opaque-formatting');
	return {
		length: p.length, istd,
		grpprl: joinPrls(prls.map((x) => {
			if (x.opcode !== TABLE_PROPERTIES) return x;
			const at = records.move(operand(x), 'properties') ?? refuse('opaque-formatting');
			return { opcode: TABLE_PROPERTIES, bytes: prl(TABLE_PROPERTIES, ...u32(at)) };
		})),
	};
}

/** The whole text with its formatting, including the mark after the last story. */
function readAll(src: EditSource): EditBlock {
	const { ctx } = src;
	const stories = Object.values(ctx.extents).reduce((n, e) => n + e.length, 0);
	const block = readBlock(src, 0, stories);
	if (ctx.text.length === stories) return block;
	const piece = ctx.pieceAt(stories) ?? refuse('invalid-document');
	if (ctx.text[stories] !== '\r') return refuse('invalid-document');
	const fc = piece.fc + (stories - piece.cpStart) * (piece.compressed ? 1 : 2);
	const at = (kind: 'chpx' | 'papx') => {
		const runs = ctx.fkpRuns(kind), run = runs[firstRunEndingAfter(runs, fc)];
		return run && run.fcStart <= fc ? run : undefined;
	};
	const paragraph = at('papx');
	return {
		text: `${block.text}\r`,
		runs: [...block.runs, { length: 1, grpprl: at('chpx')?.grpprl ?? new Uint8Array(0) }],
		paragraphs: [...block.paragraphs, paragraph?.stored
			? { length: 1, istd: 0, grpprl: paragraph.stored, expanded: { istd: paragraph.istd ?? 0, grpprl: paragraph.grpprl } }
			: { length: 1, istd: paragraph?.istd ?? 0, grpprl: paragraph?.grpprl ?? new Uint8Array(0) }],
	};
}

/** Records of the document stream outside text and formatting pages: section formatting, pictures and fonts. */
class Tail {
	readonly #parts: Uint8Array[] = [];
	readonly #moved = new Map<number, number>();
	readonly #word: Uint8Array;
	end: number;
	constructor(word: Uint8Array, at: number) {
		this.#word = word;
		this.end = at;
	}
	move(at: number, size: number, reason: string): number {
		const known = this.#moved.get(at);
		if (known !== undefined) return known;
		if (size <= 0 || at > this.#word.length || size > this.#word.length - at) return refuse(reason);
		const place = this.end;
		this.#parts.push(this.#word.subarray(at, at + size), new Uint8Array(size & 1));
		this.end += even(size);
		this.#moved.set(at, place);
		return place;
	}
	bytes(): Uint8Array { return concatBytes(this.#parts); }
}

const outside = ({ pair, table }: EditSource['ctx'], index: number): boolean => pair(index).fc > table.length || pair(index).lcb > table.length - pair(index).fc;

/** Comments (ATRDPre10, [MS-DOC] 2.9.7) that name no range. */
function withoutRanges(comments: Uint8Array): Uint8Array {
	const out = comments.slice(), count = Math.floor((out.length - 4) / 34);
	for (let i = 0; i < count; i++) out.fill(255, (count + 1) * 4 + i * 30 + 26, (count + 1) * 4 + i * 30 + 30);
	return out;
}

function moveSections(ctx: EditSource['ctx'], tail: Tail): Uint8Array {
	const { fc, lcb } = ctx.pair(SECTIONS);
	const out = new Uint8Array(ctx.table.subarray(fc, fc + lcb)), count = (lcb - 4) / 16;
	if (!Number.isInteger(count)) return refuse(`invalid-table-${SECTIONS}`);
	for (let i = 0; i < count; i++) {
		const at = (count + 1) * 4 + i * 12 + 2;
		const place = viewOf(out).getUint32(at, true);
		// fcMpr of an old Macintosh writer is meaningless.
		viewOf(out).setUint32(at + 6, 0xffffffff, true);
		if (place === 0xffffffff) continue;
		if (place + 2 > ctx.word.length) refuse('invalid-section');
		viewOf(out).setUint32(at, tail.move(place, 2 + viewOf(ctx.word).getUint16(place, true), 'invalid-section'), true);
	}
	return out;
}

function movePictures(src: EditSource, tail: Tail, lost?: Lost): Uint8Array {
	const { word } = src.ctx;
	const drawings = new DrawingEditor(src);
	drawings.packStore((entry: ArtNode) => {
		if (entry.type !== ART.fbse || entry.data.length < 36) return;
		const data = viewOf(entry.data), at = data.getUint32(28, true);
		if (at === 0xffffffff || data.getUint32(20, true) === 0) return;
		const record = readArtRecord(word, at, word.length);
		if (!record || record.end > word.length) {
			if (!lost) return refuse('invalid-picture');
			lost.picture++;
			data.setUint32(28, 0xffffffff, true);
			data.setUint32(20, 0, true);
			return;
		}
		data.setUint32(28, tail.move(at, record.end - at, 'invalid-picture'), true);
	});
	return drawings.bytes();
}

/** Embedded TrueType fonts start with their size ([MS-DOC] 2.9.296, 2.9.331). */
function moveFonts(ctx: EditSource['ctx'], tail: Tail): Uint8Array {
	const { fc, lcb } = ctx.pair(FONT_FILES);
	const out = new Uint8Array(ctx.table.subarray(fc, fc + lcb)), v = viewOf(out);
	const bad = () => refuse(`invalid-table-${FONT_FILES}`);
	// SttbW6: the number of fonts in its second word, then a Ttmbd of 12 bytes for each.
	const count = lcb < 10 ? bad() : v.getUint16(2, true);
	if (10 + count * 12 !== lcb) return bad();
	for (let at = 10; at < lcb; at += 12) {
		const place = v.getUint32(at, true);
		if (place + 4 > ctx.word.length) return bad();
		v.setUint32(at, tail.move(place, viewOf(ctx.word).getUint32(place, true), 'invalid-font'), true);
	}
	return out;
}

interface Part {
	readonly src: EditSource;
	/** Where its file information block goes. */
	readonly fib: number;
	readonly block: EditBlock;
}

export interface DocCompactOptions {
	/**
	 * Also drop the styles and fonts that nothing uses, the names of authors who have no comment or tracked
	 * change left, and the list of who saved the document where. Default false, because a style that no
	 * text has yet may still be wanted.
	 */
	readonly dropUnused?: boolean;
	/**
	 * Leave out what is damaged instead of refusing, as far as the text does not depend on it: bookmarks, ranges
	 * of comments, smart tags, pictures, spelling states, printer settings and the like. `compact()` returns the
	 * list. Damaged text, formatting, notes, fields and lists still refuse. Default false.
	 */
	readonly dropDamaged?: boolean;
}

/** pnChpFirst, cpnBteChp, pnPapFirst, cpnBtePap, pnLvcFirst and cpnBteLvc ([MS-DOC] 2.5.4 calls them reserved). */
const PAGE_COUNTS = [112, 116, 124, 128, 136, 140];

/** The document rebuilt from what it uses. */
export function compactDocument(src: EditSource, { dropUnused = false, dropDamaged = false }: DocCompactOptions = {}): EditOutcome & { losses: readonly DocCompactLoss[] } {
	const sources = [src, ...(hasAutoText(src) ? [openEditSource(swapDocuments(src.bytes))] : [])];
	const records = new DataRecords(src.ctx.data);
	const storages = new Set<string>();
	const size = fibSize(viewOf(src.ctx.word), 0);
	const page = Math.ceil(size / PAGE) * PAGE;
	const read = sources.map((own) => {
		if (!dropDamaged) assertKnownTables(own.ctx);
		return { src: own, block: readAll(own) };
	});
	const losses = dropDamaged ? sources.map((own) => damagedTables(own)) : [];
	const lost = losses.map((list) => new Set(list.flatMap((x) => x.tables)));
	const pictures = dropDamaged ? { picture: 0, 'form-data': 0 } : undefined;
	const names = dropUnused ? unusedNames(read) : [];
	const parts: Part[] = read.map(({ src: own, block: { text, runs, paragraphs } }, i) => {
		let cp = 0;
		return {
			src: own, fib: i * page,
			block: {
				text, paragraphs: paragraphs.map((p) => moveParagraph(p, records)),
				runs: runs.map((r) => ({ length: r.length, grpprl: moveCharacter(r, text.slice(cp, (cp += r.length)), records, storages, pictures) })),
			},
		};
	});

	const prcs = parts.map(() => new PrcList(new Uint8Array(0)));
	const stored: StoredBlock[] = [];
	let at = parts.length * page;
	parts.forEach(({ block }, i) => {
		stored.push(storeBlock(block, at, 0, records.store, prcs[i]!));
		at = even(stored[i]!.fcEnd);
	});
	const pages: Uint8Array[] = [];
	let pageAt = Math.ceil(at / PAGE);
	const pageBase = pageAt;
	const pageTable = (kind: 'papx' | 'chpx') => {
		const fcs: number[] = [], pns: number[] = [];
		for (const s of stored) {
			fcs.push(...s[kind].starts);
			for (const p of s[kind].pages) { pages.push(p); pns.push(pageAt++); }
		}
		return buildBteTableBytes({ fcs: [...fcs, stored.at(-1)!.fcEnd], pns });
	};
	const paragraphTable = pageTable('papx'), characterTable = pageTable('chpx');
	const tail = new Tail(src.ctx.word, pageAt * PAGE);

	// The table stream: every table of each block, one after the other without gaps. Word refuses
	// the file unless the list instances follow the levels, which are longer than the FIB says.
	const tables: Uint8Array[] = [];
	let tableEnd = 0;
	const add = (bytes: Uint8Array): number => {
		const place = tableEnd;
		tables.push(bytes);
		tableEnd += bytes.length;
		return place;
	};
	/** Tables that both blocks name. */
	const shared = new Map([[CHARACTER_PAGES, { bytes: characterTable, at: -1 }], [PARAGRAPH_PAGES, { bytes: paragraphTable, at: -1 }]]);
	const heads = parts.map(({ src: own, fib }, n) => {
		const { ctx } = own;
		const head = new Uint8Array(page), v = viewOf(head);
		head.set(ctx.word.subarray(0, size));
		v.setUint16(8, n === 0 && parts.length > 1 ? page / PAGE : 0, true);
		// Everything is stored in one go: neither incrementally saved nor with leftovers of earlier versions.
		head[ctx.fib.flags1Offset]! &= ~4;
		v.setUint32(24, stored[n]!.pieces[0]!.piece.fc, true);
		v.setUint32(28, stored[n]!.fcEnd, true);
		// The first formatting pages and their number, which programs before Word 2000 used. Word refuses a file
		// that states more pages than it has; 0, as newer versions write it, leaves them to the page tables.
		for (const at of PAGE_COUNTS) v.setUint32(at, 0, true);
		const content = (index: number): Uint8Array => {
			const cut = names[n]?.get(index);
			if (cut) return cut;
			if (index === CLX) {
				let cp = 0;
				return buildClxBytes(stored[n]!.pieces.map(({ piece, length }) => ({ ...piece, cpStart: cp, cpEnd: (cp += length) })), prcs[n]!.bytes);
			}
			if (index === SECTIONS) return moveSections(ctx, tail);
			if (index === DRAWINGS) return movePictures(own, tail, pictures);
			if (index === FONT_FILES) return moveFonts(ctx, tail);
			const { fc, lcb } = ctx.pair(index);
			if (fc > ctx.table.length || lcb > ctx.table.length - fc) return refuse(`invalid-table-${index}`);
			const bytes = ctx.table.subarray(fc, fc + lcb);
			// The ranges that comments name are gone.
			if (index === COMMENTS && lost[n]?.has(COMMENT_STARTS)) return withoutRanges(bytes);
			return index === LISTS ? concatBytes([bytes, listLevelBytes(own)]) : bytes;
		};
		for (let i = 0; i < ctx.fib.fibRgFcLcbCount; i++) {
			const slot = PAIRS + i * 8;
			const { lcb } = ctx.pair(i);
			if (IGNORED.has(i) || isDiscardable(i) || lost[n]?.has(i) || (THEME.has(i) && outside(ctx, i))) {
				v.setUint32(slot, 0, true);
				v.setUint32(slot + 4, 0, true);
				continue;
			}
			if (i === TIME) continue;
			const known = shared.get(i);
			if (known !== undefined) {
				// Word refuses a file whose table stream starts with one of these, so they keep their usual place.
				if (known.at < 0) known.at = add(known.bytes);
				v.setUint32(slot, known.at, true);
				v.setUint32(slot + 4, known.bytes.length, true);
			} else if (lcb === 0) v.setUint32(slot, tableEnd, true);
			else {
				const bytes = content(i);
				v.setUint32(slot, add(bytes), true);
				v.setUint32(slot + 4, i === LISTS ? lcb : bytes.length, true);
			}
		}
		// The place of the original style sheet, which readers ignore, was that of the current one.
		v.setBigUint64(PAIRS, v.getBigUint64(PAIRS + STYLES * 8, true), true);
		return { head, fib };
	});

	const extra = tail.bytes();
	// From 4096 bytes on the stream has sectors of its own, which Word expects of this one.
	const word = new Uint8Array(Math.max(tail.end, 4096));
	if (word.length > MAX_WORD) refuse('resource-limit');
	for (const { head, fib } of heads) {
		viewOf(head).setUint32(src.ctx.fib.cbMacOffset, tail.end, true);
		word.set(head, fib);
	}
	stored.forEach((s) => word.set(s.bytes, s.pieces[0]!.piece.fc));
	pages.forEach((p, i) => word.set(p, (pageBase + i) * PAGE));
	word.set(extra, pageAt * PAGE);

	const bytes = rebuildContainer(src, word, concatBytes(tables), records.store.data, storages);
	const next = openEditSource(bytes);
	assertSame(src, next);
	return {
		bytes, base: bytes, text: next.ctx.text, moves: [], items: { bookmarks: next.bookmarks.length - (lost[0]?.has(BOOKMARKS) ? src.bookmarks.length : next.bookmarks.length) },
		losses: Object.freeze([...losses.flat(), ...Object.entries(pictures ?? {}).flatMap(([what, count]) => (count ? [{ what, tables: [], count }] : []))]),
	};
}

/** A new compound file with the new streams, without the unused table stream and the storages of deleted objects. */
function rebuildContainer(src: EditSource, word: Uint8Array, table: Uint8Array, data: Uint8Array | undefined, storages: ReadonlySet<string>): Uint8Array {
	const { nodes, options } = listCompoundFile(wholeSectors(src.bytes), { strict: true });
	const own = src.ctx.fib.tableStreamName;
	const other = own === '1Table' ? '0Table' : '1Table';
	return buildCompoundFile(nodes.flatMap((node) => {
		const [name, storage] = node.path;
		if (name!.toLowerCase() === 'objectpool' && storage && /^_\d+$/u.test(storage) && !storages.has(storage)) return [];
		if (node.path.length > 1) return [node];
		if (name === other) return [];
		if (name === 'WordDocument') return [{ ...node, data: word }];
		if (name === own) return [{ ...node, data: table }];
		if (name === 'Data') return data ? [{ ...node, data }] : [];
		return [node];
	}), options);
}

/** Content and formatting must read as before. */
function assertSame(src: EditSource, next: EditSource): void {
	const paragraphs = (s: EditSource) => JSON.stringify(s.paragraphs.map((p) => {
		// Neighbours with equal formatting are stored as one run.
		const runs = new Map<number, string>();
		let last = -1;
		for (const r of p.runs) {
			const props = JSON.stringify(r.props);
			if (runs.get(last) === props) runs.delete(last);
			runs.set((last = r.cpEnd), props);
		}
		return [p.cpEnd, p.style, p.props, p.markProps, [...runs]];
	}));
	const objects = ({ objects: o }: EditSource) => JSON.stringify([
		o.inlinePictures.map((p) => [p.cp, p.blip?.data.length]), o.oleObjects.map((x) => [x.cp, x.storageName, x.preview?.blip?.data.length]),
		o.floatingShapes.map((s) => [s.spid, s.blip?.data.length]),
	]);
	if (paragraphs(src) !== paragraphs(next)) refuse('verification-formatting');
	if (objects(src) !== objects(next)) refuse('verification-objects');
}
