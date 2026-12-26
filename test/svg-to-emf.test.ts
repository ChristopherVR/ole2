import { readFileSync, readdirSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { convertSvgToEmf, isSvg, UnsupportedOle2EditError } from '../src/index.js';
import { convertPictureForOffice } from '../src/utils/picture-convert.js';
import { encodePng } from '../src/utils/png-encoder.js';
import records from './fixtures/svg/records.json' with { type: 'json' };
import { emfCounts, emfRecords, emfTexts } from './helpers/emf-records.js';

const folder = new URL('./fixtures/svg/', import.meta.url);
const names = readdirSync(folder).filter((name) => name.endsWith('.svg'));
const file = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(name, folder)));
const svg = (body: string, attributes = 'width="100" height="50"'): string => `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" ${attributes}>${body}</svg>`;
const emf = (body: string, attributes?: string): Uint8Array => convertSvgToEmf(svg(body, attributes));
const RECT = '<rect width="10" height="10"/>';
/** The colours of the brushes, as `rrggbb`. */
const brushes = (bytes: Uint8Array): string[] => emfRecords(bytes).filter(({ type }) => type === 39).map(({ view }) => [16, 17, 18].map((at) => view.getUint8(at).toString(16).padStart(2, '0')).join(''));
/** The corners of every line record in pixels of the picture, after the point where its path starts. */
function points(bytes: Uint8Array, unit = 240): number[][] {
	const list: number[][] = [];
	for (const { type, view } of emfRecords(bytes)) {
		if (type === 27) list.push([view.getInt32(8, true) / unit, view.getInt32(12, true) / unit]);
		if (type === 5 || type === 6) for (let i = 0; i < view.getUint32(24, true) * 2; i++) list.at(-1)!.push(view.getInt32(28 + i * 4, true) / unit);
	}
	return list;
}
const refusal = (source: string | Uint8Array): string => {
	try {
		convertSvgToEmf(source);
	} catch (error) {
		expect(error).toBeInstanceOf(UnsupportedOle2EditError);
		return (error as Error).message.replace(/^.*unsupported-picture: the SVG file has /, '');
	}
	return 'converted';
};

describe('SVG to EMF', () => {
	it.each(names)('converts %s to the records that Office was seen to draw', (name) => {
		expect(emfCounts(convertSvgToEmf(file(name)))).toEqual((records as Record<string, Record<string, number>>)[name]);
	});

	it('gives the picture its size in the units of the file', () => {
		const sizes = (attributes: string): number[] => { const { view } = emfRecords(emf(RECT, attributes))[0]!; return [view.getInt32(32, true), view.getInt32(36, true)]; };
		expect(sizes('width="96" height="48"')).toEqual([2540, 1270]);
		expect(sizes('width="4in" height="25.4mm"')).toEqual([10160, 2540]);
		expect(sizes('viewBox="0 0 96 192"')).toEqual([2540, 5080]);
		expect(sizes('width="96" viewBox="0 0 10 20"')).toEqual([2540, 5080]);
	});

	it('places shapes through the view box and nested transforms', () => {
		expect(points(emf('<path d="M10 0L20 0L20 10z"/>', 'width="100" height="100" viewBox="0 0 50 50"'))).toEqual([[20, 0, 40, 0, 40, 20]]);
		expect(points(emf('<g transform="translate(10 20)"><path transform="rotate(90) scale(2)" d="M0 0h5v5"/></g>', 'width="100" height="100"'))).toEqual([[10, 20, 10, 30, 0, 30]]);
		// Commas as decimal signs give too many numbers: such a transform counts for nothing.
		expect(points(emf('<path transform="translate(0,5, 0,5)" d="M1 1h5v5"/>'))).toEqual([[1, 1, 6, 1, 6, 6]]);
	});

	it('follows the cascade of attributes, style sheets and style attributes', () => {
		const style = '<style>rect{fill:#010203}.a{fill:#040506}#b{fill:#070809!important}g>rect.c{fill:var(--x,red)}@media print{rect{fill:pink}}</style>';
		expect(brushes(emf(`${style}<rect width="5" height="5" fill="blue"/>`))).toEqual(['010203']);
		expect(brushes(emf(`${style}<rect class="a" width="5" height="5"/>`))).toEqual(['040506']);
		expect(brushes(emf(`${style}<rect id="b" style="fill:lime" width="5" height="5"/>`))).toEqual(['070809']);
		expect(brushes(emf(`${style}<g style="--x:#0a0b0c"><rect class="c" width="5" height="5"/></g>`))).toEqual(['0a0b0c']);
		expect(brushes(emf('<g color="#123456"><rect fill="currentColor" width="5" height="5"/><rect fill="hsl(120,100%,25%)" width="5" height="5"/></g>'))).toEqual(['123456', '008000']);
	});

	it('keeps text as text, with entities and spaces resolved', () => {
		const doctype = '<!DOCTYPE svg [<!ENTITY who "World &amp; more">]>';
		expect(emfTexts(convertSvgToEmf(doctype + svg('<text y="20">Hello   &who;&#33;</text>')))).toEqual(['Hello World & more!']);
		expect(emfTexts(emf('<text y="20">a<tspan fill="red">b</tspan></text><switch><text y="9" systemLanguage="de">nein</text><text y="9">yes</text></switch>'))).toEqual(['a', 'b', 'yes']);
	});

	it('starts with a text record where something is translucent, so that PowerPoint blends it with the page', () => {
		const types = emfRecords(emf('<rect width="9" height="9" opacity=".5"/>')).map(({ type }) => type);
		expect(types.indexOf(84)).toBeGreaterThan(0);
		expect(types.indexOf(84)).toBeLessThan(types.indexOf(114));
		expect(emfCounts(emf(RECT))[84]).toBeUndefined();
	});

	it('stores translucent colours as pixels multiplied by their opacity', () => {
		const { view } = emfRecords(emf('<rect width="9" height="9" fill="#ff8000" fill-opacity=".5"/>')).find(({ type }) => type === 114)!;
		expect([0, 1, 2, 3].map((i) => view.getUint8(view.byteLength - 4 + i))).toEqual([0, 64, 128, 128]);
	});

	it('asks for the pictures that are not in the file', () => {
		const png = encodePng(1, 1, Uint8Array.of(1, 2, 3, 255)), source = svg('<image href="a.png" width="10" height="10"/>'), asked: string[] = [];
		const bytes = convertSvgToEmf(source, { loadImage: (address) => { asked.push(address); return png; } });
		expect([asked, emfCounts(bytes)[114]]).toEqual([['a.png'], 1]);
		expect(refusal(source)).toBe('a picture in another file');
		expect(() => convertSvgToEmf(source, { loadImage: () => undefined })).toThrow('a picture that is missing or damaged');
	});

	it('recognises SVG files by their root element', () => {
		const utf16 = new Uint8Array(Buffer.from(`\ufeff${svg(RECT)}`, 'utf16le'));
		expect([svg(RECT), `\ufeff<?xml version="1.0"?>\n<!-- <html> -->${svg(RECT)}`].map((text) => isSvg(new TextEncoder().encode(text)))).toEqual([true, true]);
		expect(isSvg(utf16)).toBe(true);
		expect(convertPictureForOffice(utf16)?.format).toBe('emf');
		expect(['<html><svg/></html>', 'svg', ''].map((text) => isSvg(new TextEncoder().encode(text)))).toEqual([false, false, false]);
	});
});

describe('SVG files that a metafile cannot hold', () => {
	it.each([
		['a filter', `<filter id="f"/><g filter="url(#f)">${RECT}</g>`],
		['a blend mode', `<g style="mix-blend-mode:multiply">${RECT}</g>`],
		['text along a path', '<path id="p" d="M0 0h9"/><text><textPath href="#p">x</textPath></text>'],
		['vertical text', '<text writing-mode="tb" y="9">x</text>'],
		['small capitals', '<text font-variant="small-caps" y="9">x</text>'],
		['a line above text', '<text text-decoration="overline" y="9">x</text>'],
		['text whose outline is translucent or has a gradient or pattern', '<text y="9" stroke="red" stroke-opacity=".5">x</text>'],
		['a clip path that is a CSS shape', `<g style="clip-path:circle(5px)">${RECT}</g>`],
		['a mask of several colours', `<mask id="m"><rect width="5" height="5" fill="white"/><rect x="5" width="5" height="5" fill="gray"/></mask><g mask="url(#m)">${RECT}</g>`],
		['the element foreignObject', '<foreignObject width="9" height="9"/>'],
		['a reference to another file', '<rect width="9" height="9" fill="url(other.svg#a)"/>'],
		['a length in vw', '<rect width="9vw" height="9"/>'],
		['the style selector "a + rect"', `<style>a + rect{fill:red}</style>${RECT}`],
		['a pattern that repeats more than 10,000 times', '<pattern id="p" width=".1" height=".1" patternUnits="userSpaceOnUse"><rect width=".05" height=".05"/></pattern><rect width="90" height="40" fill="url(#p)"/>'],
		['elements that use each other in a circle, or more than 100 levels', '<g id="a"><use href="#a"/><rect width="1" height="1"/></g>'],
		['nothing to draw', '<rect width="9" height="9" display="none"/>'],
	])('says that it has %s', (reason, body) => {
		expect(refusal(svg(body))).toBe(reason);
	});

	it('names damage and impossible sizes', () => {
		expect(refusal('<svg xmlns="http://www.w3.org/2000/svg"><g></svg>')).toMatch(/^damaged XML/);
		expect(refusal('<html/>')).toBe('another root element than svg');
		expect(refusal(svg(RECT, 'width="100001" height="5"'))).toBe('no size, or one above 100,000 pixels');
		const bomb = `<!DOCTYPE svg [<!ENTITY a "${'x'.repeat(1000)}">${[...'bcdefg'].map((name, i) => `<!ENTITY ${name} "${`&${'abcdef'[i]};`.repeat(20)}">`).join('')}]>`;
		expect(refusal(bomb + svg('<text>&g;</text>'))).toMatch(/entities/);
	});

	it('stays small where parts multiply', () => {
		const levels = Array.from({ length: 12 }, (_, i) => `<g id="l${i + 1}">${`<use href="#l${i}"/>`.repeat(10)}</g>`).join('');
		expect(refusal(svg(`<defs><rect id="l0" width="1" height="1"/>${levels}</defs><use href="#l12"/>`))).toBe('more than 200,000 parts');
	});

	it('gives the reason only where it is asked for', () => {
		const bytes = new TextEncoder().encode(svg(`<filter id="f"/><g filter="url(#f)">${RECT}</g>`));
		expect(convertPictureForOffice(bytes)).toBeUndefined();
		expect(() => convertPictureForOffice(bytes, { explain: true })).toThrow('unsupported-picture: the SVG file has a filter');
	});

	it('converts or refuses damaged files, and always comes to an end', () => {
		let seed = 11, converted = 0;
		const random = (below: number): number => ((seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff) >>> 8) % below;
		const scraps = ['0', '-1', '1e9', '1e-9', 'NaN', '99999999999', '100%', 'url(#a)', 'none', '', '<g>', '</g>', '"', ';', '}', '1e308', 'M', 'z'];
		const texts = names.map((name) => new TextDecoder().decode(file(name)));
		for (let round = 0; round < 1200; round++) {
			let text = texts[(round >> 1) % texts.length]!;
			for (let i = random(4); i >= 0; i--) {
				const scrap = scraps[random(scraps.length)]!, numbers = [...text.matchAll(/-?[\d.]+/g)], number = numbers[random(numbers.length)];
				// Every other file only gets wrong numbers, and so gets past the XML reader.
				const at = round % 2 || !number ? random(text.length) : number.index;
				text = !(round % 2) && number ? text.slice(0, at) + scrap + text.slice(at + number[0].length) : random(3) ? text.slice(0, at) + scrap + text.slice(at + random(6)) : text.slice(0, at) + text.slice(at + random(150));
			}
			try {
				emfRecords(convertSvgToEmf(text));
				converted++;
			} catch (error) {
				if (!(error instanceof UnsupportedOle2EditError)) throw new Error(`${error}\n${text}`);
			}
		}
		expect(converted).toBeGreaterThan(100);
		for (const text of texts) for (let size = 0; size < text.length; size += 97) refusal(text.slice(0, size));
	});
});
