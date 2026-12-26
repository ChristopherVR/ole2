import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, createPpt, createVsd, createXls } from '../src/index.js';
import type { DocDocument } from '../src/doc-document.js';
import { FMTID_DOCUMENT_SUMMARY_INFORMATION } from '../src/ole-property-types.js';
import { parseOle2 } from '../src/ole2-document.js';
import type { PptDocument } from '../src/ppt-document.js';
import type { VbaDocument } from '../src/vba.js';
import type { VsdDocument } from '../src/vsd-document.js';
import type { XlsDocument } from '../src/xls-document.js';

type AnyDocument = DocDocument | PptDocument | VsdDocument | XlsDocument;
const file = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/vba/${name}`, import.meta.url)));
const open = <T extends AnyDocument>(name: string): T => parseOle2(file(name)) as unknown as T;
/** The document as a later reader sees it. */
const again = <T extends AnyDocument>(document: T): T => parseOle2(document.getBytes()) as unknown as T;
const names = (vba: VbaDocument): string[] => vba.modules.map(({ name }) => name);
const CODE = 'Public Function Twice(ByVal n As Long) As Long\r\n    Twice = n * 2\r\nEnd Function\r\n';

describe.each([
	['Excel', 'model-forms.xls', ['ThisWorkbook', 'Chart1', 'shInput', 'Sheet3', 'Module1', 'MainForm', 'EmptyForm']],
	['Word', 'model-word.doc', ['ThisDocument', 'Module1', 'WordForm']],
	['PowerPoint', 'model-slides.ppt', ['Module1', 'Slide1']],
	['Visio', 'model-drawing.vsd', ['ThisDocument', 'Module1']],
])('the macro project of a document of %s', (_, name, modules) => {
	it('lists the modules and gives their code', () => {
		const { vba } = open(name);
		expect(vba.exists).toBe(true);
		expect(names(vba)).toEqual(modules);
		expect(vba.code('module1')).toBe('Sub First()\r\nEnd Sub\r\n');
		expect(() => vba.code('Missing')).toThrow('vba-module-not-found');
	});

	it('adds, changes, renames and removes modules', () => {
		const document = open(name);
		const { vba } = document;
		vba.addModule({ name: 'Extra', code: CODE.replaceAll('\r\n', '\n') });
		vba.addModule({ name: 'Counter', kind: 'class' });
		vba.renameModule('Module1', 'Renamed');
		vba.setCode('Renamed', 'Sub Second()\nEnd Sub');
		vba.removeModule('Counter');
		const next = again(document).vba;
		expect(names(next)).toEqual([...modules.map((item) => (item === 'Module1' ? 'Renamed' : item)), 'Extra']);
		expect(next.code('Extra')).toBe(CODE);
		expect(next.code('Renamed')).toBe('Sub Second()\r\nEnd Sub\r\n');
	});

	it('leaves the document alone when it refuses', () => {
		const document = open(name);
		const { vba } = document;
		const before = document.getBytes();
		expect(() => vba.addModule({ name: 'MODULE1' })).toThrow('vba-module-exists');
		expect(() => vba.addModule({ name: '1st' })).toThrow('vba-');
		expect(() => vba.setCode('Module1', 'Attribute VB_Name = "Other"')).toThrow('vba-invalid-code');
		expect(() => vba.create()).toThrow('vba-project-exists');
		expect(() => vba.edit((project) => void (project.protection = {}))).toThrow('vba-protection-change');
		expect(() => vba.edit(() => { throw new RangeError('stop'); })).toThrow(RangeError);
		const owned = vba.modules.find(({ kind }) => kind === 'document')!;
		expect(() => vba.removeModule(owned.name)).toThrow('vba-document-module');
		expect(document.getBytes()).toEqual(before);
	});

	it('removes the project and creates another', () => {
		const document = open(name);
		document.vba.remove();
		const empty = again(document);
		expect(empty.vba).toMatchObject({ exists: false, name: undefined, modules: [], protection: undefined, signatures: [] });
		expect(empty.vba.read()).toBeUndefined();
		expect(() => empty.vba.addModule({ name: 'Extra' })).toThrow('vba-project-missing');
		empty.vba.create({ name: 'Fresh' });
		empty.vba.addModule({ name: 'Extra', code: CODE });
		const { vba } = again(empty);
		expect(vba.name).toBe('Fresh');
		expect(vba.modules.filter(({ kind }) => kind === 'document').map(({ owner }) => owner)).toEqual(
			open(name).vba.modules.filter(({ kind }) => kind === 'document').map(({ owner }) => owner),
		);
		expect(vba.code('Extra')).toBe(CODE);
	});

	it('changes project settings through a copy', () => {
		const document = open(name);
		document.vba.edit((project) => void (project.info.docString = 'Says "hello"'));
		expect(again(document).vba.read()!.info.docString).toBe('Says "hello"');
	});
});

it.each([['doc', createDoc], ['xls', createXls], ['ppt', createPpt], ['vsd', createVsd]] as const)('creates a project in a new %s', (_, create) => {
	const document = create() as AnyDocument;
	expect(document.vba.exists).toBe(false);
	document.vba.create();
	document.vba.addModule({ name: 'Extra', code: CODE });
	expect(again(document).vba.code('Extra')).toBe(CODE);
});

describe('modules in step with the document', () => {
	it('follows the sheets of a workbook', () => {
		const book = open<XlsDocument>('model-forms.xls');
		const { vba } = book;
		const input = vba.modules.find(({ name }) => name === 'shInput')!.owner!;
		if (input.kind !== 'sheet') throw new Error('No sheet');
		vba.setCode('shInput', "' of the sheet");
		const copy = book.copySheet(input.index);
		const added = book.addSheet('Added');
		const owners = (): Record<string, unknown> => Object.fromEntries(again(book).vba.modules.flatMap(({ name, owner }) => (owner?.kind === 'sheet' ? [[name, owner.index]] : [])));
		expect(owners()).toEqual({ Chart1: 0, shInput: 1, Sheet1: copy.index, Sheet3: 3, Sheet2: added.index });
		expect(vba.code('Sheet1')).toBe("' of the sheet\r\n");
		expect(vba.code('Sheet2')).toBe('');
		vba.renameModule('Sheet2', 'shAdded');
		book.removeSheet(copy.index);
		expect(owners()).toEqual({ Chart1: 0, shInput: 1, Sheet3: 2, shAdded: 3 });
		expect(() => vba.renameModule('shAdded', 'MainForm')).toThrow('vba-');
	});

	it('follows the slides of a presentation', () => {
		const deck = open<PptDocument>('model-slides.ppt');
		const { vba } = deck;
		vba.setCode('Slide1', "' of the slide");
		expect(() => vba.renameModule('Slide1', 'Title')).toThrow('vba-document-module');
		const copy = deck.slides[0]!.duplicate();
		const name = `Slide${copy.slideId - 255}`;
		expect(again(deck).vba.modules.at(-1)).toMatchObject({ name, owner: { kind: 'slide', slideId: copy.slideId } });
		expect(vba.code(name)).toBe("' of the slide\r\n");
		const other = deck.slides.find(({ slideId }) => slideId !== 256 && slideId !== copy.slideId)!;
		expect(vba.addDocumentModule({ kind: 'slide', slideId: other.slideId })).toBe(`Slide${other.slideId - 255}`);
		deck.slides[0]!.delete();
		expect(names(again(deck).vba)).toEqual(['Module1', name, `Slide${other.slideId - 255}`]);
	});

	it('renames the module of a Word document and keeps later text edits', () => {
		const document = open<DocDocument>('model-word.doc');
		document.paragraphs[0]!.text = 'Before';
		document.vba.renameModule('ThisDocument', 'MyDocument');
		document.paragraphs[0]!.text = 'After';
		const next = again(document);
		expect(next.vba.modules[0]).toMatchObject({ name: 'MyDocument', owner: { kind: 'document' } });
		expect(next.paragraphs[0]!.text).toContain('After');
	});
});

describe('signatures of a macro project', () => {
	// Signed data and certificate are made up; only their frame follows [MS-OSHARED] 2.3.2.
	const der = (tag: number, ...parts: (readonly number[])[]): number[] => [tag, parts.flat().length, ...parts.flat()];
	const text = (value: string): number[] => [...new TextEncoder().encode(value)];
	const certificate = der(0x30, der(0x30, der(0xa0, der(2, [2])), der(2, [1]), der(0x30), der(0x30), der(0x30), der(0x30, der(0x31, der(0x30, der(6, [0x55, 4, 3]), der(0x0c, text('Fixture Sigñer')))))));
	const signature = [0x30, 3, 2, 1, 1];
	function blob(): Uint8Array {
		const words = (...values: number[]): number[] => [...new Uint8Array(Uint32Array.from(values).buffer)];
		const store = [...words(0, 0x54524543, 0x20, 1, certificate.length), ...certificate, ...new Array<number>(12).fill(0)];
		const start = 44, body = [...signature, ...store];
		const head = words(36 + body.length, 8, signature.length, start, store.length, start + signature.length, 0, start, 0, 0, start);
		const all = [...head, ...body];
		return Uint8Array.from(all.length % 2 ? [...all, 0] : all);
	}
	const sign = (document: AnyDocument): void => {
		const value = blob();
		if (document.kind === 'doc') {
			const string = Array.from({ length: value.length / 2 }, (_, i) => String.fromCharCode(value[i * 2]! | (value[i * 2 + 1]! << 8))).join('');
			(document as DocDocument).setVariable('SigAgile', string);
		} else document.documentProperties.editPropertySets('document-summary', [{ fmtid: FMTID_DOCUMENT_SUMMARY_INFORMATION, id: 0x18, value: { type: 'blob', value } }]);
	};

	it.each(['model-forms.xls', 'model-word.doc', 'model-slides.ppt'])('reports that of %s and drops it when the project changes', (name) => {
		const document = open(name);
		expect(document.vba.signatures).toEqual([]);
		sign(document);
		const signed = again(document);
		expect(signed.vba.signatures).toEqual([{ kind: name.endsWith('doc') ? 'agile' : 'legacy', signature: Uint8Array.from(signature), certificate: Uint8Array.from(certificate), signer: 'Fixture Sigñer' }]);
		// Neither other edits nor refused ones touch the project.
		signed.documentProperties.setBuiltIn('title', 'Signed');
		expect(() => signed.vba.addModule({ name: 'Module1' })).toThrow('vba-module-exists');
		expect(signed.vba.signatures).toHaveLength(1);
		signed.vba.setCode('Module1', CODE);
		expect(again(signed).vba.signatures).toEqual([]);
		expect(again(signed).documentProperties.builtIn.title).toBe('Signed');
	});

	it('drops it when a sheet or slide brings a module', () => {
		const book = open<XlsDocument>('model-forms.xls');
		sign(book);
		book.addSheet('Added');
		expect(book.vba.signatures).toEqual([]);
		const deck = open<PptDocument>('model-slides.ppt');
		sign(deck);
		deck.slides[0]!.duplicate();
		expect(deck.vba.signatures).toEqual([]);
	});

	it('refuses to read a damaged one', () => {
		const book = open<XlsDocument>('model-forms.xls');
		const value = blob();
		new DataView(value.buffer).setUint32(8, 0x7fffffff, true);
		book.documentProperties.editPropertySets('document-summary', [{ fmtid: FMTID_DOCUMENT_SUMMARY_INFORMATION, id: 0x18, value: { type: 'blob', value } }]);
		expect(() => book.vba.signatures).toThrow('vba-malformed-signature');
	});
});
