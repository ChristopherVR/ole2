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

/** A deck with no Current User stream whose SlideListWithText names one slide `atoms` times. */
function aliasedSlides(atoms: number, slideBody: Uint8Array): Uint8Array {
	const slide = rec(0xf, 0x3ee, slideBody);
	const persist = new Uint8Array(20);
	new DataView(persist.buffer).setUint32(0, 2, true);
	const doc = rec(0xf, 0x3e8, rec(0xf, 0x0ff0, cat(Array.from({ length: atoms }, () => rec(0, 0x3f3, persist)))));
	const directory = new Uint8Array(12);
	const dv = new DataView(directory.buffer);
	dv.setUint32(0, 1 | (2 << 20), true); dv.setUint32(4, slide.length, true); dv.setUint32(8, 0, true);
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

	it('refuses output beyond the salvage budget', () => {
		// 1,100 atoms x 1,000 text blocks is 1.1 million blocks from a ~120 KB file.
		const body = cat(Array.from({ length: 1000 }, () => rec(0, 0x0fa0, new Uint8Array(2).fill(0x41))));
		expect(() => salvagePptText(aliasedSlides(1100, body))).toThrow(PptTextError);
	});
});
