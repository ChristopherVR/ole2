/** Node's `readFileSync` returns a Buffer, whose `slice` shares memory with the original. */
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as ole2 from '../src/index.js';

const load = (path: string): Buffer => readFileSync(new URL(`./fixtures/${path}`, import.meta.url));
const doc = 'doc/rich-runs.doc', xls = 'xls/workbook-features.xls', ppt = 'ppt/native-text.ppt', vsd = 'vsd/native-visio16-v11.vsd', pub = 'pub/publication.pub';
const summary = (input: Uint8Array) => ole2.readCompoundFileStream(input, ['\u0005SummaryInformation'])!;
const bareWorkbook = () => Buffer.from(ole2.readCompoundFileStream(load(xls), ['Workbook'])!);
const numeric = () => ole2.parseXls(load(xls)).sheets[0]!.cells.find((cell) => cell.type === 'number')!;

const EDITS: [string, () => Buffer, (input: Buffer) => { bytes: Uint8Array } | Uint8Array][] = [
	['writeLegacyOfficeMetadata, shorter', () => load(doc), (b) => ole2.writeLegacyOfficeMetadata(b, 'title', 'T')],
	['writeLegacyOfficeMetadata, longer', () => load(doc), (b) => ole2.writeLegacyOfficeMetadata(b, 'title', 'T'.repeat(300))],
	['editOleDocumentProperties', () => load(xls), (b) => ole2.editOleDocumentProperties(b, [{ builtIn: 'title', value: 'T' }])],
	['editOlePropertySets, patched', () => Buffer.from(summary(load(doc))), (b) => ole2.editOlePropertySets(b, [{ fmtid: ole2.FMTID_SUMMARY_INFORMATION, id: 4, value: { type: 'lpstr', value: 'A' } }])],
	['editOlePropertySets, converted', () => Buffer.from(summary(load(doc))), (b) => ole2.editOlePropertySets(b, [{ fmtid: ole2.FMTID_SUMMARY_INFORMATION, id: 4, value: { type: 'lpstr', value: '\u65e5' } }])],
	['replaceCompoundFileStream', () => load(xls), (b) => ole2.replaceCompoundFileStream(b, ['Workbook'], new Uint8Array(ole2.readCompoundFileStream(b, ['Workbook'])!.length).fill(1))],
	['resizeCompoundFileStream', () => load(ppt), (b) => ole2.resizeCompoundFileStream(b, ['Current User'], new Uint8Array(10))],
	['resizeCompoundFileStream, empty', () => load(ppt), (b) => ole2.resizeCompoundFileStream(b, ['Current User'], new Uint8Array())],
	['editXlsNumericCell', () => load(xls), (b) => ole2.editXlsNumericCell(b, { row: numeric().row, col: numeric().col, value: 5 })],
	['editXlsNumericCell, bare stream', bareWorkbook, (b) => ole2.editXlsNumericCell(b, { row: numeric().row, col: numeric().col, value: 5 })],
	['editXlsPreservedStringCell, bare stream', bareWorkbook, (b) => ole2.editXlsPreservedStringCell(b, { row: numeric().row, col: numeric().col, value: 'x' })],
	['editPptSlideText', () => load(ppt), (b) => ole2.editPptSlideText(b, { slideIndex: 0, textIndex: 0, expectedText: 'Native title fixture', text: 'Native title updated' })],
	['tryWriteOleDocParagraphEdit, same length', () => load(doc), (b) => { const old = ole2.readOleDocParagraphs(b)![0]!; return ole2.tryWriteOleDocParagraphEdit(b, 0, 'x'.repeat(old.length)); }],
	['tryWriteOleDocParagraphEdit, longer', () => load(doc), (b) => ole2.tryWriteOleDocParagraphEdit(b, 0, 'x'.repeat(90))],
	['repairCompoundFile', () => load(ppt), (b) => ole2.repairCompoundFile(b)],
];

describe('byte functions given a Buffer', () => {
	it.each(EDITS)('%s changes the output and not the input', (_name, make, edit) => {
		const input = make(), before = Uint8Array.from(input), result = edit(input);
		const output = result instanceof Uint8Array ? result : result.bytes;
		expect(Buffer.compare(input, before)).toBe(0);
		expect(output).not.toBe(input);
		output.fill(0);
		expect(Buffer.compare(input, before)).toBe(0);
	});
	it.each([['doc', doc], ['xls', xls], ['ppt', ppt], ['vsd', vsd], ['pub', pub]] as const)('a %s document never writes to its input', (_kind, path) => {
		const input = load(path), before = Uint8Array.from(input), document = ole2.parseOle2(input);
		if (document.kind === 'doc') document.paragraphs[0]!.text = 'Changed';
		if (document.kind === 'xls') document.sheets[0]!.setCell(1, 1, 5);
		if (document.kind === 'ppt') document.slides[0]!.texts[0]!.text = 'Changed';
		if (document.kind === 'vsd') document.pages[0]!.shapes.find((shape) => shape.text)!.text = 'World\n\n';
		if (document.kind === 'pub') document.pages[0]!.shapes[0]!.text!.text = 'Changed';
		document.documentProperties.setBuiltIn('title', 'T');
		expect(document.dirty).toBe(true);
		document.serialize().fill(0);
		expect(Buffer.compare(input, before)).toBe(0);
	});
});
