/**
 * Build formatted disk pages holding many runs ([MS-DOC] 2.9.33 ChpxFkp,
 * 2.9.174 PapxFkp, 2.9.175 PapxInFkp) for text appended by the edit engine.
 *
 * @module doc-edit-fkp
 */
import { refuse } from './doc-edit-error.js';

const PAGE = 512;
/** Blobs end at the last even offset before the run count. */
const BLOB_END = 510;

/** A run of appended text: byte range and its serialized Chpx or PapxInFkp (empty for defaults). */
export interface FkpRow {
	readonly fcStart: number;
	readonly fcEnd: number;
	readonly blob: Uint8Array;
}

export interface FkpPages {
	readonly pages: readonly Uint8Array[];
	/** First byte covered by each page. */
	readonly starts: readonly number[];
}

/** Chpx: a length byte and the grpprl. */
export function chpxBlob(grpprl: Uint8Array): Uint8Array {
	if (grpprl.length === 0) return grpprl;
	if (grpprl.length > 255) refuse('formatting-too-large');
	const out = new Uint8Array(1 + grpprl.length);
	out[0] = grpprl.length;
	out.set(grpprl, 1);
	return out;
}

/** PapxInFkp: the word-counted length in its odd or even form, the istd and the grpprl. */
export function papxBlob(istd: number, grpprl: Uint8Array): Uint8Array {
	if (istd === 0 && grpprl.length === 0) return new Uint8Array(0);
	const size = 2 + grpprl.length;
	const prefix = size % 2 ? [(size + 1) / 2] : [0, size / 2];
	const out = new Uint8Array(prefix.length + size);
	if (out.length > BLOB_END - 22) refuse('formatting-too-large');
	out.set(prefix);
	out[prefix.length] = istd & 255;
	out[prefix.length + 1] = istd >>> 8;
	out.set(grpprl, prefix.length + 2);
	return out;
}

/** Pack rows (ascending, gapless) into as few pages as fit; equal blobs in a page are shared. */
export function buildFkpPages(kind: 'chpx' | 'papx', rows: readonly FkpRow[]): FkpPages {
	const rowSize = kind === 'chpx' ? 1 : 13;
	const maxRows = kind === 'chpx' ? 0x65 : 0x1d;
	const pages: Uint8Array[] = [];
	const starts: number[] = [];
	for (let i = 0; i < rows.length; ) {
		const blobs = new Map<string, Uint8Array>();
		let used = 0;
		let count = 0;
		while (i + count < rows.length && count < maxRows) {
			const blob = rows[i + count]!.blob;
			const key = blob.join();
			const extra = blob.length && !blobs.has(key) ? blob.length + (blob.length & 1) : 0;
			const header = (count + 2) * 4 + (count + 1) * rowSize;
			if (header + (header & 1) + used + extra > BLOB_END) break;
			if (extra) blobs.set(key, blob);
			used += extra;
			count++;
		}
		if (count === 0) refuse('formatting-too-large');
		pages.push(writePage(rows.slice(i, i + count), blobs, rowSize));
		starts.push(rows[i]!.fcStart);
		i += count;
	}
	return { pages, starts };
}

function writePage(rows: readonly FkpRow[], blobs: ReadonlyMap<string, Uint8Array>, rowSize: number): Uint8Array {
	const page = new Uint8Array(PAGE);
	const view = new DataView(page.buffer);
	rows.forEach((r, i) => view.setUint32(i * 4, r.fcStart, true));
	view.setUint32(rows.length * 4, rows.at(-1)!.fcEnd, true);
	const offsets = new Map<string, number>();
	let end = BLOB_END;
	for (const [key, blob] of blobs) {
		end -= blob.length;
		end -= end & 1;
		page.set(blob, end);
		offsets.set(key, end / 2);
	}
	const table = (rows.length + 1) * 4;
	rows.forEach((r, i) => {
		page[table + i * rowSize] = r.blob.length ? offsets.get(r.blob.join())! : 0;
	});
	page[PAGE - 1] = rows.length;
	return page;
}
