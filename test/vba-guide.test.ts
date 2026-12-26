import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { createXls, parseXls } from '../src/index.js';
import type { XlsDocument } from '../src/index.js';

const guide = readFileSync(new URL('../docs/formats/vba.md', import.meta.url), 'utf8');

it('runs the examples of the VBA guide', () => {
	const code = [...guide.matchAll(/```ts\r?\n([\s\S]*?)```/g)].map((match) => match[1]!).join('\n');
	const lines: unknown[][] = [];
	const run = new Function('createXls', 'parseXls', 'console', `${code}\nreturn { book, locked };`);
	const { book, locked } = run(createXls, parseXls, { log: (...items: unknown[]) => lines.push(items) }) as { book: XlsDocument; locked: XlsDocument };
	expect(lines.slice(0, 3)).toEqual([
		['ThisWorkbook', 'document', { kind: 'document' }],
		['Sheet1', 'document', { kind: 'sheet', index: 0 }],
		['Sums', 'procedural', undefined],
	]);
	expect(lines.at(-2)).toEqual([5]);
	expect(lines.at(-1)).toEqual([{ passwordProtected: true, lockedForViewing: true, unlocked: false }]);
	expect(book.vba.form('Ask')).toMatchObject({ caption: 'Invoice', controls: [{}, { name: 'Customer', maxLength: 40 }, { name: 'Kind' }, { name: 'Save', default: true }, { name: 'Paid' }] });
	expect(locked.vba.protection).toEqual({ passwordProtected: false, lockedForViewing: false, unlocked: true });
});
