import { readFileSync } from 'node:fs';
import * as nodeModule from 'node:module';
import { describe, expect, it } from 'vitest';
import * as api from '../src/index.js';
import { editing, fixture, reopen } from './ppt-editing-helpers.js';
import { encodePng } from '../src/utils/png-encoder.js';

const guide = readFileSync(new URL('../docs/formats/powerpoint.md', import.meta.url), 'utf8').replaceAll('\r\n', '\n');
const examples = [...guide.matchAll(/```ts\n([\s\S]*?)```/g)].map((match) => match[1]!);
const strip = (nodeModule as { stripTypeScriptTypes?: (code: string) => string }).stripTypeScriptTypes;

describe('PPT guide examples', () => {
	it('covers every feature section', () => expect(examples.length).toBeGreaterThanOrEqual(5));
	it.skipIf(!strip).each(examples.map((code) => [code.trim().split('\n').find((line) => !line.startsWith('import') && line)!, code]))(
		'runs: %s',
		(_title, code) => {
			const document = editing();
			const scope: Record<string, unknown> = {
				...api,
				document,
				slide: document.slides[0]!,
				pptBytes: /ooxmlCopy|smartArt/.test(code) ? fixture('ppt/ooxml-copies.ppt') : editing().serialize(),
				pngBytes: encodePng(2, 2, new Uint8Array(16).fill(200)),
			};
			// Imported names come from the scope; the last document in use is checked.
			const body = strip!(code.replace(/^import .*$/gm, ''));
			const run = new Function(...Object.keys(scope), `{ ${body}\n; return typeof deck === 'undefined' ? document : deck; }`) as (...values: unknown[]) => api.PptDocument;
			const result = run(...Object.values(scope));
			expect(result.dirty).toBe(true);
			expect(reopen(result).slides.length).toBeGreaterThan(0);
		},
	);
});
