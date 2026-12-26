import { describe, expect, it } from 'vitest';
import { fold } from '../src/chart-picture/earlier-layout.js';
import { fittingLength } from '../src/chart-picture/fitting.js';
import { linesOf, widthOf, type Look } from '../src/object-picture/text-lines.js';

const look: Look = { name: 'Arial', size: 10, bold: false, italic: false, underline: 'none', strike: false, script: 'none', rgb: '000000' };

describe('text that is cut to a width', () => {
	it('finds the most characters that fit, with few tries', () => {
		for (let length = 0; length <= 70; length++) for (let room = 0; room <= 72; room++) {
			let tries = 0;
			expect(fittingLength(length, (count) => { tries++; return count <= room; })).toBe(Math.max(Math.min(1, length), Math.min(length, room)));
			expect(tries).toBeLessThan(15);
		}
	});
	it('cuts a word as wide as the room, letter by letter', () => {
		const text = 'Wil,mM'.repeat(30), lines = linesOf([{ text, look }], 60).map((pieces) => pieces.map((piece) => piece.text).join(''));
		expect(lines.join('')).toBe(text);
		for (const [i, line] of lines.entries()) {
			expect(widthOf(line, look)).toBeLessThanOrEqual(60);
			if (i + 1 < lines.length) expect(widthOf(line + lines[i + 1]![0], look)).toBeGreaterThan(60);
		}
		expect(fold(text.slice(0, 60), 60, { size: 10, face: 'Arial' } as Parameters<typeof fold>[2]).join('')).toBe(text.slice(0, 60));
	});
	it('cuts a word that fills a cell without delay', () => {
		const start = performance.now();
		for (let i = 0; i < 5; i++) expect(linesOf([{ text: 'x'.repeat(32_767), look }], 40).length).toBeGreaterThan(100);
		expect(performance.now() - start).toBeLessThan(2000);
	});
});
