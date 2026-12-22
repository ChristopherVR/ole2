import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { CfbDocument, parseOle2, parsePub, readPublisher98, UnsupportedOle2EditError, upgradePublisher98 } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
/** The same publication in the current format, whose values Publisher itself confirmed. */
const current = parsePub(load('publication.pub'));

describe.each([['98'], ['2000']] as const)('upgradePublisher98 with a Publisher %s file', (version) => {
	const bytes = load(`publication-${version}.pub`);
	const { document, lost } = upgradePublisher98(bytes);
	const again = parsePub(document.serialize());

	it('keeps pages, master pages and shapes', () => {
		expect(document.kind).toBe('pub');
		expect(again.pageSize).toEqual(current.pageSize);
		expect(again.colorScheme).toEqual(current.colorScheme);
		expect(again.pages.map((page) => page.name)).toEqual(current.pages.map((page) => page.name));
		expect(again.pages.map((page) => page.ignoreMaster)).toEqual([false, true, false]);
		// Two master pages of an old file are the halves of one spread, used in turn.
		const [left, right] = again.masterPages;
		expect(again.masterPages.map((page) => page.isTwoPageMaster)).toEqual([true, true]);
		expect(again.pages.map((page) => page.masterId)).toEqual([right!.id, left!.id, right!.id]);
		expect(left!.shapes[0]!.frame).toEqual(current.masterPages[0]!.shapes[0]!.frame);
		again.pages.forEach((page, i) => {
			const others = current.pages[i]!.shapes;
			expect(page.shapes.map((shape) => shape.type)).toEqual(others.map((shape) => shape.type));
			page.shapes.forEach((shape, k) => {
				for (const side of ['x', 'y', 'width', 'height'] as const) expect(shape.frame[side]).toBeCloseTo(others[k]!.frame[side], 1);
				expect(shape.rotationDegrees).toBeCloseTo(others[k]!.rotationDegrees, 1);
				expect(shape.linkedShapeIds).toHaveLength(others[k]!.linkedShapeIds.length);
				expect(shape.children).toHaveLength(others[k]!.children.length);
			});
		});
	});

	it('keeps texts with styles, lists, tabs and links', () => {
		expect(again.textStyles).toContain('Heading 1');
		const [text, twin] = [again, current].map((doc) => doc.pages[0]!.shapes[0]!.text!) as [NonNullable<(typeof again.pages)[0]['shapes'][0]['text']>, NonNullable<(typeof again.pages)[0]['shapes'][0]['text']>];
		expect(text.text).toHaveLength(twin.text.length);
		text.paragraphs.forEach((paragraph, i) => {
			const { list, ...rest } = paragraph.effective;
			const { list: other, ...others } = twin.paragraphs[i]!.effective;
			expect(rest).toEqual(others);
			expect(list?.style).toBe(other?.style);
		});
		expect(text.links.map((link) => link.url)).toEqual(['https://example.com/']);
	});

	it('keeps tables, pictures and line ends', () => {
		const table = again.pages[0]!.shapes.find((shape) => shape.table)!.table!;
		expect(table.cells.map((cell) => cell.text.text)).toEqual(['r1c1', 'r1c2', 'r1c3', 'r2c1', 'r2c2', 'r2c3', 'r3c1', 'r3c2', 'r3c3']);
		expect(table.cell(0, 0).fillColor).toEqual({ rgb: 'FFE080' });
		expect(table.cell(0, 1).fillColor).toBeUndefined();
		expect(table.cell(1, 1).border('bottom')).toEqual({ widthPoints: 2, color: { rgb: '0000FF' } });
		const shape = (type: string) => again.pages[0]!.shapes.find((item) => item.type === type)!;
		expect(shape('picture').picture!.format).toBe('wmf');
		expect(shape('picture').alternativeText).toBe('Red block');
		expect(shape('line').line.end).toMatchObject({ type: 'triangle' });
	});

	it('names what is lost and leaves the old file alone', () => {
		expect(lost).toContain('margin guides');
		expect(lost).not.toContain('unknown text formatting');
		expect(lost.join()).not.toMatch(/WordArt|border art|special objects|no shape shows/);
		expect(bytes).toEqual(load(`publication-${version}.pub`));
		again.pages[0]!.shapes[0]!.text!.text = 'Edited';
		expect(parsePub(again.serialize()).pages[0]!.shapes[0]!.text!.text).toBe('Edited');
	});
});

describe('Publisher 98 and 2000 files in the dispatch', () => {
	it('opens them as a container that names the format, and points to the upgrade', () => {
		const document = parseOle2(load('publication-98.pub'));
		expect(document).toBeInstanceOf(CfbDocument);
		expect((document as CfbDocument).detectedFormat).toBe('pub');
		expect((document as CfbDocument).diagnostics[0]!.message).toContain('upgradePublisher98');
		expect(() => parsePub(load('publication-98.pub'))).toThrow(/upgradePublisher98/);
	});
	it('refuses other files', () => {
		expect(() => upgradePublisher98(load('publication.pub'))).toThrow(UnsupportedOle2EditError);
	});
	it('stops at damaged input', () => {
		const bytes = load('publication-98.pub');
		for (let i = 0; i < 100; i++) {
			const damaged = new Uint8Array(bytes);
			for (let k = 0; k < 3; k++) damaged[512 + ((i * 7919 + k * 104729) % (damaged.length - 512))] = (i * 31 + k * 97) & 255;
			try {
				if (readPublisher98(damaged)) upgradePublisher98(damaged);
			} catch (error) {
				expect((error as Error).name).toMatch(/^(PubFormatError|UnsupportedOle2EditError|Ole2\w*Error|CompoundFile\w*)$/);
			}
		}
	}, 30_000);
});
