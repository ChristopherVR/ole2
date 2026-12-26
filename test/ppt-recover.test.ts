import { describe, expect, it } from 'vitest';
import { createPpt, parsePpt } from '../src/index.js';
import { recoverPpt } from '../src/legacy-ppt-recover.js';
import { HEADER_TOKEN_ENCRYPTED, RT } from '../src/legacy-ppt-record-types.js';
import { PptTextError } from '../src/legacy-ppt-text.js';
import { readCompoundFileStream, replaceCompoundFileStream } from '../src/ole2-stream-edit.js';
import { fixture } from './ppt-editing-helpers.js';

function edited(bytes: Uint8Array, name: string, change: (view: DataView, stream: Uint8Array) => void): Uint8Array {
	const stream = readCompoundFileStream(bytes, [name])!.slice();
	change(new DataView(stream.buffer), stream);
	return replaceCompoundFileStream(bytes, [name], stream);
}
function records(view: DataView, type: number): number[] {
	const found: number[] = [];
	for (let at = 0; at + 8 <= view.byteLength; at += 8 + view.getUint32(at + 4, true)) if (view.getUint16(at + 2, true) === type) found.push(at);
	return found;
}
/** A presentation that was saved three times. */
function history(): Uint8Array {
	const document = createPpt();
	for (const text of ['First', 'Second']) document.addSlide().addTextBox({ bounds: { x: 0, y: 0, width: 900, height: 300 }, text });
	document.compact();
	let bytes = new Uint8Array(document.serialize());
	for (const text of ['Changed', 'Changed again']) {
		const next = parsePpt(bytes);
		next.slides[1]!.shapes[0]!.text = text;
		bytes = new Uint8Array(next.serialize());
	}
	return bytes;
}
const words = (bytes: Uint8Array): string[] => parsePpt(bytes).slides.map((slide) => slide.texts.map((text) => text.text).join());
const strip = (types: readonly number[], from = 0) => (view: DataView): void => {
	for (const type of types) for (const at of records(view, type).slice(from)) view.setUint16(at + 2, 0x6969, true);
};

describe('recoverPpt', () => {
	it('gives a healthy file back', () => {
		const bytes = fixture('sample-deck.ppt');
		expect(recoverPpt(bytes)).toEqual({ mode: 'intact', data: bytes, skippedSaves: 0, diagnostics: [] });
	});
	it('finds the last save when nothing points at it', () => {
		for (const source of [history(), fixture('sample-deck.ppt')]) {
			const { mode, data, skippedSaves } = recoverPpt(edited(source, 'Current User', (view) => view.setUint32(16, 3, true)));
			expect([mode, skippedSaves]).toEqual(['save', 0]);
			expect(words(data)).toEqual(words(source));
		}
	});
	it('goes back to a complete save when the last one is broken', () => {
		const bytes = edited(history(), 'PowerPoint Document', (view) => view.setUint32(records(view, RT.UserEditAtom).at(-1)! + 20, 0xffffff, true));
		const { mode, data, skippedSaves, diagnostics } = recoverPpt(bytes);
		expect([mode, skippedSaves]).toEqual(['save', 1]);
		expect(diagnostics).toHaveLength(2);
		expect(words(data)).toEqual(['First', 'Changed']);
	});
	it('makes a new save from the lists of objects', () => {
		for (const source of [history(), fixture('sample-deck.ppt'), fixture('ppt/ooxml-copies.ppt')]) {
			const { mode, data } = recoverPpt(edited(source, 'PowerPoint Document', strip([RT.UserEditAtom])));
			expect(mode).toBe('directories');
			expect(words(data)).toEqual(words(source));
			const document = parsePpt(data);
			document.addSlide().addTextBox({ bounds: { x: 0, y: 0, width: 900, height: 300 }, text: 'More' });
			expect(words(new Uint8Array(document.serialize())).at(-1)).toBe('More');
		}
	});
	it('refuses what it cannot repair', () => {
		expect(() => recoverPpt(edited(history(), 'PowerPoint Document', strip([RT.UserEditAtom, RT.PersistDirectoryAtom])))).toThrow(PptTextError);
		expect(() => recoverPpt(edited(history(), 'Current User', (view) => view.setUint32(12, HEADER_TOKEN_ENCRYPTED, true)))).toThrow(/ncrypted/);
	});
	it('stays with clear errors on damaged streams', () => {
		let seed = 5;
		const random = (limit: number): number => (seed = (seed * 48271) % 2147483647) % limit;
		const source = history();
		for (let round = 0; round < 150; round++) {
			const damaged = edited(source, random(4) ? 'PowerPoint Document' : 'Current User', (_view, stream) => { for (let i = 0; i < 6; i++) stream[random(stream.length)] = random(256); });
			try {
				recoverPpt(damaged);
			} catch (error) {
				expect(error).toBeInstanceOf(PptTextError);
			}
		}
	});
});
