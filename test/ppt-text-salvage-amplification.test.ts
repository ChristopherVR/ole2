import { describe, expect, it } from 'vitest';
import { salvagePptText } from '../src/legacy-ppt-text-salvage.js';
import { PptTextError } from '../src/legacy-ppt-text.js';
import { buildOle2 } from '../src/ole2-parser-write.js';

const cat = (parts: Uint8Array[]) => {
	const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) { out.set(part, at); at += part.length; }
	return out;
};
const rec = (ver: number, type: number, body: Uint8Array) => {
	const out = new Uint8Array(8 + body.length);
	const view = new DataView(out.buffer);
	view.setUint16(0, ver, true); view.setUint16(2, type, true); view.setUint32(4, body.length, true);
	out.set(body, 8);
	return out;
};

/**
 * A deck with no Current User stream whose SlideListWithText names one slide `atoms` times.
 * With `distinctIds` every atom names a different persist id, all mapped to the one slide offset.
 */
function aliasedSlides(atoms: number, slideBody: Uint8Array, distinctIds = false): Uint8Array {
	const slide = rec(0xf, 0x3ee, slideBody);
	const persistAtom = (id: number) => {
		const persist = new Uint8Array(20);
		new DataView(persist.buffer).setUint32(0, id, true);
		return rec(0, 0x3f3, persist);
	};
	const doc = rec(0xf, 0x3e8, rec(0xf, 0x0ff0, cat(Array.from({ length: atoms }, (_, i) => persistAtom(distinctIds ? 2 + i : 2)))));
	const ids = distinctIds ? atoms : 1;
	const directory = new Uint8Array(4 + 4 * (ids + 1));
	const dv = new DataView(directory.buffer);
	dv.setUint32(0, 1 | ((ids + 1) << 20), true); dv.setUint32(4, slide.length, true);
	// Persist ids 2.. all resolve to the slide at offset 0 (the rest of the directory is zeroed).
	const dirAtom = rec(0, 0x1772, directory);
	const edit = new Uint8Array(0x1c);
	const ev = new DataView(edit.buffer);
	ev.setUint8(7, 3); ev.setUint32(12, slide.length + doc.length, true); ev.setUint32(16, 1, true);
	const stream = cat([slide, doc, dirAtom, rec(0, 0xff5, edit)]);
	return new Uint8Array(buildOle2(new Map([['PowerPoint Document', stream]])));
}

describe('PPT text salvage amplification', () => {
	it('extracts an aliased slide once however many persist atoms name it', () => {
		// Unfixed, 4,000 atoms x 100,000 characters took ~11 s and grew linearly with the atom count.
		const result = salvagePptText(aliasedSlides(4000, rec(0, 0x0fa0, new Uint8Array(200_000).fill(0x41))));
		expect(result.mode).toBe('persist-scan');
		expect(result.slides).toHaveLength(4000);
		expect(result.slides[3999]?.[0]).toHaveLength(100_000);
	});

	it('extracts one slide once when distinct persist ids alias its offset', () => {
		// Unfixed, 2,000 ids x one 100,000-character slide took ~5 s: the cache was keyed by id.
		const result = salvagePptText(aliasedSlides(2000, rec(0, 0x0fa0, new Uint8Array(200_000).fill(0x41)), true));
		expect(result.mode).toBe('persist-scan');
		expect(result.slides).toHaveLength(2000);
		expect(result.slides[1999]?.[0]).toBe(result.slides[0]?.[0]);
	});

	it('refuses output beyond the salvage budget', () => {
		// 1,100 atoms x 1,000 text blocks is 1.1 million blocks from a ~120 KB file.
		const body = cat(Array.from({ length: 1000 }, () => rec(0, 0x0fa0, new Uint8Array(2).fill(0x41))));
		expect(() => salvagePptText(aliasedSlides(1100, body))).toThrow(PptTextError);
	});
});

/** `edits` chained UserEditAtoms, each with an empty PersistDirectoryAtom and no document persist id. */
function editChain(edits: number): Uint8Array {
	const parts: Uint8Array[] = [];
	let at = 0;
	let previous = 0;
	for (let i = 0; i < edits; i++) {
		const dirAtom = rec(0, 0x1772, new Uint8Array(0));
		const edit = new Uint8Array(0x1c);
		const ev = new DataView(edit.buffer);
		ev.setUint8(7, 3); ev.setUint32(8, previous, true); ev.setUint32(12, at, true); ev.setUint32(16, 1, true);
		previous = at + dirAtom.length;
		parts.push(dirAtom, rec(0, 0xff5, edit));
		at += dirAtom.length + 8 + edit.length;
	}
	return new Uint8Array(buildOle2(new Map([['PowerPoint Document', cat(parts)]])));
}

describe('PPT text salvage persist scan', () => {
	it('tries only the newest UserEditAtom candidates of a long chain', () => {
		// Unfixed, every candidate re-walked its whole chain: 20,000 edits (888 KB) took ~7 s.
		const result = salvagePptText(editChain(2000));
		expect(result.mode).toBe('record-scan');
		const tried = result.diagnostics.filter((line) => line.startsWith('UserEditAtom at '));
		expect(tried.length).toBeLessThanOrEqual(64);
		expect(result.diagnostics.some((line) => line.includes('newest 64 of 2000'))).toBe(true);
	});

	it('shares one work allowance across candidates that re-walk a large shared suffix', () => {
		// One base edit whose directory holds 300,000 entries (1.2 MB), then 64 more edits. Every
		// candidate re-walks the base, so unfixed that is 64 full parses (scaled to 1M entries, 12-29 s).
		const pad = rec(0, 0x1000, new Uint8Array(0));
		const runs = Array.from({ length: 74 }, (_, run) => {
			const part = new Uint8Array(4 + 4 * 4000);
			new DataView(part.buffer).setUint32(0, (run * 4000 + 1) | (4000 << 20), true);
			return part;
		});
		const baseDir = rec(0, 0x1772, cat(runs));
		const edits: Uint8Array[] = [pad, baseDir];
		const userEdit = (previous: number, directory: number) => {
			const edit = new Uint8Array(0x1c);
			const ev = new DataView(edit.buffer);
			ev.setUint8(7, 3); ev.setUint32(8, previous, true); ev.setUint32(12, directory, true); ev.setUint32(16, 1, true);
			return rec(0, 0xff5, edit);
		};
		let offset = pad.length + baseDir.length;
		edits.push(userEdit(0, pad.length));
		let last = offset;
		offset += 8 + 0x1c;
		for (let i = 0; i < 64; i++) {
			const dir = rec(0, 0x1772, new Uint8Array(0));
			edits.push(dir, userEdit(last, offset));
			last = offset + dir.length;
			offset = last + 8 + 0x1c;
		}
		const stream = new Uint8Array(buildOle2(new Map([['PowerPoint Document', cat(edits)]])));
		const result = salvagePptText(stream);
		expect(result.mode).toBe('record-scan');
		expect(result.diagnostics.some((line) => line.includes('Persist scan stopped'))).toBe(true);
		expect(result.diagnostics.filter((line) => line.startsWith('UserEditAtom at ')).length).toBeLessThan(16);
	});
});
