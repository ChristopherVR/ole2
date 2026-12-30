import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { createXls, editVbaForm, parseXls, readVbaForm, readVbaProject } from '../src/index.js';
import type { XlsDocument } from '../src/index.js';
import { testCertificate } from './helpers/test-certificate.js';

const guide = readFileSync(new URL('../docs/formats/vba.md', import.meta.url), 'utf8');

it('runs the examples of the VBA guide', async () => {
	const code = [...guide.matchAll(/```ts\r?\n([\s\S]*?)```/g)].map((match) => match[1]!).join('\n');
	const lines: unknown[][] = [];
	const { certificate, key } = await testCertificate('rsa');
	const library = (file: string) => readVbaProject(new Uint8Array(readFileSync(new URL(`./fixtures/vba/${file}`, import.meta.url))));
	const icon = readVbaForm(library('library-contents.bin'), 'F')!.controls.find(({ name }) => name === 'ImageList1')!.settings!.images![0]!.picture;
	const given = {
		createXls, parseXls, editVbaForm, project: library('library-controls.bin'), openIcon: icon, saveIcon: icon, console: { log: (...items: unknown[]) => lines.push(items) },
		certificateDer: certificate, privateKey: key,
		askServer: async (data: Uint8Array) => new Uint8Array(await crypto.subtle.sign('RSASSA-PKCS1-v1_5', key, new Uint8Array(data))),
		workbook: parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-biff5.xls', import.meta.url)))),
	};
	const AsyncFunction = (async () => {}).constructor as FunctionConstructor;
	const run = new AsyncFunction(...Object.keys(given), `${code}\nreturn { book, locked, lost };`);
	const { book, locked, lost } = (await run(...Object.values(given))) as { book: XlsDocument; locked: XlsDocument; lost: string[] };
	expect(lines.slice(0, 3)).toEqual([
		['ThisWorkbook', 'document', { kind: 'document' }],
		['Sheet1', 'document', { kind: 'sheet', index: 0 }],
		['Sums', 'procedural', undefined],
	]);
	expect(lines.at(-2)).toEqual([5]);
	expect(lines.at(-1)).toEqual([{ passwordProtected: true, lockedForViewing: true, unlocked: false }]);
	expect(book.vba.form('Ask')).toMatchObject({ caption: 'Invoice', controls: [{}, { name: 'Customer', maxLength: 40 }, { name: 'Kind' }, { name: 'Save', default: true }, { name: 'Paid' }, { name: 'Range', className: 'RefEdit', text: 'Sheet1!$A$1:$B$2' }] });
	expect(book.vba.read()!.modules.find(({ name }) => name === 'Sheet1')!.source).toContain('Attribute VB_Control = "Go, 1, 0, MSForms, CommandButton"');
	// Signed again at the end by the function, in two of the three forms.
	expect(await parseXls(book.getBytes()).vba.verifySignatures()).toMatchObject(['agile', 'v3'].map((kind) => ({ kind, contentMatches: true, signatureValid: true })));
	const controls = Object.fromEntries(readVbaForm(given.project, 'F')!.controls.map((control) => [control.name, control]));
	expect(controls['ImageList1']!.settings!.images).toEqual([{ key: 'open', tag: '', picture: icon }, { key: 'save', tag: '', picture: icon }]);
	expect(controls['Toolbar1']!.settings).toMatchObject({ imageList: 'ImageList1', buttons: [{ caption: 'Open', image: 'open' }, { style: 'separator' }, { caption: 'Save', image: 'save' }] });
	expect(lost).toEqual([]);
	expect(given.workbook.workbook.biffVersion).toBe(8);
	expect(locked.vba.protection).toEqual({ passwordProtected: false, lockedForViewing: false, unlocked: true });
});
