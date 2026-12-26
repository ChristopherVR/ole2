import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2 } from '../src/ole2-document.js';
import { decodeVbaText, encodeVbaText, isVbaCodePageSupported } from '../src/vba-codepage.js';
import { createVbaProject, readVbaProject, setVbaProtection, verifyVbaPassword, writeVbaProject } from '../src/vba.js';
import type { XlsDocument } from '../src/xls-document.js';

const open = (name: string): XlsDocument => parseOle2(new Uint8Array(readFileSync(new URL(`./fixtures/vba/${name}`, import.meta.url)))) as unknown as XlsDocument;
const again = (book: XlsDocument): XlsDocument => parseOle2(book.getBytes()) as unknown as XlsDocument;

describe('projects that Excel protected', () => {
	it('compares the password with the one that is given', () => {
		const { vba } = open('model-locked.xls');
		expect(vba.protection).toEqual({ passwordProtected: true, lockedForViewing: true, unlocked: false });
		for (const wrong of ['', 'secret1', 'Secret1 ', 'Secret', '✓']) expect(vba.unlock(wrong)).toBe(false);
		expect(vba.unlock('Secret1')).toBe(true);
		expect(vba.protection!.unlocked).toBe(true);
		expect(open('model-password.xls').vba.unlock('A longer pass w0rd!')).toBe(true);
	});

	it('shows and changes the code of a locked one only after the password', () => {
		const book = open('model-locked.xls');
		const { vba } = book;
		expect(vba.modules.map(({ name }) => name)).toContain('Module1');
		const before = book.getBytes();
		for (const use of [() => vba.code('Module1'), () => vba.read(), () => vba.setCode('Module1', ''), () => vba.addModule({ name: 'M' }), () => vba.removeModule('Module1'), () => vba.renameModule('Module1', 'M'), () => vba.edit(() => undefined), () => vba.addForm({ name: 'F' })]) {
			expect(use).toThrow('vba-project-locked');
		}
		expect(book.getBytes()).toEqual(before);
		vba.unlock('Secret1');
		vba.setCode('Module1', "' changed");
		const next = again(book).vba;
		expect(next.protection).toEqual({ passwordProtected: true, lockedForViewing: true, unlocked: false });
		expect(next.unlock('Secret1')).toBe(true);
		expect(next.code('Module1')).toBe("' changed\r\n");
	});

	it('lets the code of one that is only protected be edited, but not its settings', () => {
		const { vba } = open('model-password.xls');
		expect(vba.protection).toEqual({ passwordProtected: true, lockedForViewing: false, unlocked: false });
		vba.setCode('Module1', "' changed");
		expect(() => vba.edit((project) => void (project.info.name = 'Other'))).toThrow('vba-project-locked');
	});

	it('changes and removes a password only for who knows it', () => {
		const book = open('model-locked.xls');
		const before = book.getBytes();
		for (const change of [{ password: null }, { password: 'new' }, { lockForViewing: false }, { password: null, currentPassword: 'wrong' }]) expect(() => book.vba.setProtection(change)).toThrow('vba-wrong-password');
		expect(book.getBytes()).toEqual(before);
		book.vba.setProtection({ password: 'Größe', currentPassword: 'Secret1' });
		const changed = again(book);
		expect(changed.vba.unlock('Secret1')).toBe(false);
		expect(changed.vba.unlock('Größe')).toBe(true);
		expect(changed.vba.protection!.lockedForViewing).toBe(true);
		changed.vba.setProtection({ password: null, lockForViewing: false });
		const free = again(changed).vba;
		expect(free.protection).toEqual({ passwordProtected: false, lockedForViewing: false, unlocked: true });
		expect(free.read()!.projectId).not.toBe('{00000000-0000-0000-0000-000000000000}');
	});
});

describe('setting a password', () => {
	it('takes what the editor takes', () => {
		const project = createVbaProject({ host: 'excel' });
		for (const password of ['', 'x'.repeat(32), 'a\0b']) expect(() => setVbaProtection(project, { password })).toThrow();
		expect(verifyVbaPassword(project, '')).toBe(true);
		setVbaProtection(project, { password: 'x'.repeat(31), lockForViewing: true });
		const read = readVbaProject(writeVbaProject(project));
		expect(read.protection).toMatchObject({ passwordProtected: true, visible: false });
		expect(verifyVbaPassword(read, 'x'.repeat(31))).toBe(true);
		expect(verifyVbaPassword(read, 'x')).toBe(false);
	});

	it('does not replace protection that it cannot read', () => {
		const project = createVbaProject({ host: 'excel' });
		project.protection = { ...project.protection, dpb: 'ZZ', passwordProtected: undefined };
		expect(verifyVbaPassword(project, '')).toBeUndefined();
		expect(() => setVbaProtection(project, { password: null })).toThrow('cannot be read');
	});
});

describe('text of a project', () => {
	it('reads quotes and line breaks as Office writes them', () => {
		const book = open('model-forms.xls');
		const { info } = book.vba.read()!;
		expect(info).toMatchObject({ docString: 'A "quoted" text\r\nsecond line', helpFile: 'C:\\help "x".chm' });
		book.vba.setCode('Module1', '');
		expect(again(book).vba.read()!.info).toMatchObject({ docString: info.docString, helpFile: info.helpFile });
	});

	// Bytes and text of each page as Windows converts them.
	it.each([
		[437, [0x80, 0xe1, 0xf6], 'Çß÷'],
		[850, [0x80, 0xe1, 0xb5], 'ÇßÁ'],
		[852, [0x88, 0xa5, 0xe7], 'łąš'],
		[737, [0x80, 0x98, 0xe0], 'Ααω'],
		[855, [0xa1, 0xa0], 'Аа'],
		[857, [0x98, 0xa7], 'İğ'],
		[28592, [0xb1, 0xb3], 'ął'],
		[28593, [0xa6, 0xb6], 'Ĥĥ'],
		[10029, [0x88, 0xb8], 'ął'],
	])('knows code page %i', (page, bytes, text) => {
		expect(isVbaCodePageSupported(page)).toBe(true);
		expect(decodeVbaText(Uint8Array.from(bytes), page)).toBe(text);
		expect([...encodeVbaText(text, page)]).toEqual(bytes);
	});

	it('keeps a project of such a page', () => {
		const project = createVbaProject({ host: 'word', codePage: 852, name: 'Projekt' });
		project.info.docString = 'Zażółć';
		project.modules[0]!.source += "' gęślą jaźń\r\n";
		const read = readVbaProject(writeVbaProject(project));
		expect(read.info).toMatchObject({ codePage: 852, docString: 'Zażółć' });
		expect(read.modules[0]!.source).toContain('gęślą jaźń');
		expect(read.diagnostics ?? []).toEqual([]);
	});

	it('says when it does not know a page', () => {
		expect(isVbaCodePageSupported(1361)).toBe(false);
	});
});
