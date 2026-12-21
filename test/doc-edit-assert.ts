import { expect } from 'vitest';
import { DocDocument, UnsupportedOle2EditError, readDocFormatting } from '../src/index.js';

const others = (bytes: Uint8Array, index: number) => {
	const all = readDocFormatting(bytes).paragraphs;
	return { texts: all.map((p) => p.text), rest: all.filter((_, i) => i !== index).map((p) => [p.props, p.runs.map((r) => [r.text, r.props])]) };
};

/** An edit of paragraph `index` that has no operand to overwrite: it must change nothing else, whatever the old operands held. */
export function expectWritten(input: Uint8Array, index: number, edit: (doc: DocDocument) => void, read: (doc: DocDocument) => unknown, value: unknown): void {
	const doc = new DocDocument(input), before = others(input, index);
	edit(doc);
	expect(doc.dirty).toBe(true);
	expect(doc.revision).toBe(1);
	expect(read(new DocDocument(doc.serialize()))).toBe(value);
	expect(others(doc.serialize(), index)).toStrictEqual(before);
}

/** A refused edit leaves bytes, revision and dirty state as they were. */
export function expectRefused(input: Uint8Array, edit: (doc: DocDocument) => void, reason?: string): void {
	const doc = new DocDocument(input);
	expect(() => edit(doc)).toThrow(reason ?? UnsupportedOle2EditError);
	expect(Buffer.compare(doc.serialize(), input)).toBe(0);
	expect([doc.dirty, doc.revision]).toStrictEqual([false, 0]);
}
