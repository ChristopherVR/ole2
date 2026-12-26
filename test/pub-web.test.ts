import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubFormSettings } from '../src/index.js';

const web = () => parsePub(new Uint8Array(readFileSync(new URL('./fixtures/pub/web.pub', import.meta.url))));
const HTML = '<p class="note">Made &amp; stored</p>\r\n<script>let a = "ä€";</script>';

describe('HTML fragments', () => {
	it('are found and read as Publisher saved them', () => {
		const shapes = web().pages[0]!.shapes;
		expect(shapes.map((shape) => [shape.type, shape.html])).toEqual([['htmlFragment', HTML], ['formControl', undefined], ['formControl', undefined]]);
	});
	it('are changed, copied and moved', () => {
		const document = web();
		const [fragment] = document.pages[0]!.shapes;
		fragment!.setHtml('<hr>');
		fragment!.setFrame({ x: 60 });
		document.pages[0]!.duplicate();
		const after = parsePub(document.serialize());
		expect(after.pages.map((page) => [page.shapes[0]!.html, page.shapes[0]!.frame.x])).toEqual([['<hr>', 60], ['<hr>', 60]]);
	});
	it('refuse what is no code, and other shapes', () => {
		const document = createPub();
		const [page] = document.pages;
		const frame = { x: 10, y: 10, width: 50, height: 50 };
		for (const html of ['', 'a\0b', 5 as unknown as string]) expect(() => page!.addHtmlFragment(html, frame)).toThrow(UnsupportedOle2EditError);
		expect(() => page!.addShape('rectangle', frame).setHtml('<b>')).toThrow(UnsupportedOle2EditError);
	});
});

describe('settings of a web form', () => {
	const stored: PubFormSettings = {
		delivery: 'email', email: 'forms@example.com', subject: 'Orders', fileName: 'orders.csv', fileFormat: 'csv',
		address: '', method: 'get', reply: '', hiddenFields: [{ name: 'shop', value: '7' }],
	};
	it('are read as Publisher saved them', () => {
		expect(web().pages[0]!.formSettings).toEqual(stored);
	});
	it('are changed one by one', () => {
		const document = web();
		document.pages[0]!.setFormSettings({ delivery: 'program', address: 'http://www.example.com/cgi', method: 'post', hiddenFields: [] });
		expect(parsePub(document.serialize()).pages[0]!.formSettings).toEqual({ ...stored, delivery: 'program', address: 'http://www.example.com/cgi', method: 'post', hiddenFields: [] });
	});
	it('refuse unknown values', () => {
		const [page] = createPub().pages;
		for (const change of [{ delivery: 'post' }, { email: 5 }, { hiddenFields: [{ name: 'a' }] }, null])
			expect(() => page!.setFormSettings(change as never)).toThrow(UnsupportedOle2EditError);
	});
});
