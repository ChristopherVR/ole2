import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2, parsePub, readPublisher98, replacePublisher98Text, UnsupportedOle2EditError, type Pub98Shape, type PubShape } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
/** The same publication in the current format, whose values Publisher itself confirmed. */
const current = parsePub(load('publication.pub'));

function compare(old: Pub98Shape, shape: PubShape, shift = 0): void {
	expect(old.id).toBe(shape.id);
	expect(old.frame.x).toBeCloseTo(shape.frame.x + shift, 1);
	for (const side of ['y', 'width', 'height'] as const) expect(old.frame[side]).toBeCloseTo(shape.frame[side], 1);
	expect(old.rotationDegrees).toBe(shape.rotationDegrees);
	if ('fillColor' in old) expect(old.fillColor).toEqual(shape.fill.visible ? shape.fill.color : null);
	if ('line' in old) expect(old.line?.widthPoints).toBe(shape.line.visible ? shape.line.widthPoints : undefined);
	if (shape.text) expect(old.storyId).toBe(shape.text.storyId);
	if (shape.table) {
		expect(old.table!.columnWidths).toEqual(shape.table.columnWidths);
		expect(old.table!.rowHeights).toEqual(shape.table.rowHeights);
		expect(old.table!.cells.map((cell) => cell.text)).toEqual(shape.table.cells.map((cell) => cell.text.text));
	}
	expect(old.children).toHaveLength(shape.children.length);
	old.children.forEach((child, i) => compare(child, shape.children[i]!));
}

describe('Publisher 98 and 2000 files', () => {
	it.each([['98'], ['2000']] as const)('reads a Publisher %s file like the current one', (version) => {
		const old = readPublisher98(load(`publication-${version}.pub`))!;
		expect(old.version).toBe(version);
		expect(old.pageSize).toEqual(current.pageSize);
		const of = (kind: string) => old.pages.filter((page) => page.kind === kind);
		expect(of('page').map((page) => [page.id, page.name])).toEqual(current.pages.map((page) => [page.id, page.name]));
		expect(of('master').map((page) => page.id)).toEqual(current.masterPages.map((page) => page.id));
		// Publisher shows two masters of an old file as one spread and gives them to its pages in turn.
		expect(of('page').map((page) => page.masterId)).toEqual([299, 263, 299]);
		for (const [pages, others, shift] of [[of('page'), current.pages, 0], [of('master'), current.masterPages, -250]] as const)
			pages.forEach((page, i) => {
				expect(page.shapes).toHaveLength(others[i]!.shapes.length);
				page.shapes.forEach((shape, k) => compare(shape, others[i]!.shapes[k]!, shift));
			});
		expect(old.stories.map((story) => story.id)).toEqual(current.stories.map((story) => story.storyId));
		// Publisher writes the one tab of this text differently in the old formats.
		expect(old.stories.map((story) => story.text.length)).toEqual(current.stories.map((story) => story.text.length));
		const [story, twin] = [old.stories[1]!, current.stories[1]!];
		for (let at = 0; at < story.text.length; at++) {
			const look = (runs: readonly { start: number; end: number; effective: object }[]) => runs.find((run) => run.start <= at && at < run.end)?.effective;
			expect(look(story.runs)).toEqual(look(twin.runs));
		}
		twin.paragraphs.forEach((paragraph, i) => {
			const { list: _list, ...rest } = paragraph.effective;
			expect(story.paragraphs[i]!.effective).toEqual(rest);
		});
		expect(story.links.map((link) => link.url)).toEqual(twin.links.map((link) => link.url));
		expect(old.notRead).toContain('lists');
	});
	it.each([['98'], ['2000']] as const)('replaces text in a Publisher %s file and nothing else', (version) => {
		const bytes = load(`publication-${version}.pub`);
		const before = readPublisher98(bytes)!;
		let next = replacePublisher98Text(bytes, { storyId: 3, start: 0, end: 9, text: 'A considerably longer yearly' });
		next = replacePublisher98Text(next, { storyId: 5, start: 0, end: 4, text: 'a longer cell' });
		const after = readPublisher98(next)!;
		expect(after.stories[1]!.text).toBe(`A considerably longer yearly${before.stories[1]!.text.slice(9)}`);
		expect(after.stories[1]!.links[0]!.start).toBe(before.stories[1]!.links[0]!.start + 19);
		expect(after.stories[1]!.runs.slice(-1)[0]!.effective).toEqual(before.stories[1]!.runs.slice(-1)[0]!.effective);
		const cells = (pages: typeof after.pages) => pages.flatMap((page) => page.shapes).find((shape) => shape.table)!.table!.cells.map((cell) => cell.text);
		expect(cells(after.pages)).toEqual(['a longer cell', ...cells(before.pages).slice(1)]);
		expect([after.stories[0], after.stories[3]]).toEqual([before.stories[0], before.stories[3]]);
		expect(readPublisher98(bytes)).toEqual(before);
	});
	it('refuses text edits it cannot make', () => {
		const bytes = load('publication-98.pub');
		for (const edit of [{ storyId: 99, text: 'x' }, { storyId: 3, start: 5, end: 9999, text: 'x' }, { storyId: 5, start: 0, end: 9, text: 'x' }, { storyId: 3, text: 'a\0b' }])
			expect(() => replacePublisher98Text(bytes, edit)).toThrow(UnsupportedOle2EditError);
		expect(() => replacePublisher98Text(load('publication.pub'), { storyId: 3, text: 'x' })).toThrow(UnsupportedOle2EditError);
		expect(bytes).toEqual(load('publication-98.pub'));
	});
	it('leaves other files alone and keeps the byte level model', () => {
		expect(readPublisher98(load('publication.pub'))).toBeUndefined();
		expect(readPublisher98(new Uint8Array(100))).toBeUndefined();
		expect(parseOle2(load('publication-98.pub')).kind).toBe('cfb');
	});
	it.each(['98', '2000'])('reads pictures, line ends, cells and the colour scheme of a Publisher %s file', (version) => {
		const old = readPublisher98(load(`publication-${version}.pub`))!;
		expect(old.colorScheme).toEqual([...parsePub(load('publication.pub')).colorScheme]);
		expect(old.pages.filter((page) => page.kind === 'page').map((page) => page.ignoreMaster)).toEqual([false, true, false]);
		const shapes = old.pages.flatMap((page) => page.shapes);
		const picture = shapes.find((shape) => shape.type === 'picture')!;
		expect(picture.picture!.format).toBe('wmf');
		expect([...picture.picture!.data.subarray(0, 4)]).toEqual([0xd7, 0xcd, 0xc6, 0x9a]);
		expect(shapes.find((shape) => shape.type === 'line')!.end).toMatchObject({ type: 'triangle' });
		const cells = shapes.find((shape) => shape.table)!.table!.cells;
		expect(cells[0]!.fillColor).toEqual({ rgb: 'FFE080' });
		// Publisher stores a cell without a fill as a white one.
		expect(cells[1]!.fillColor).toBeNull();
	});
	it('stops at damaged input', () => {
		const bytes = load('publication-98.pub');
		for (let i = 0; i < 400; i++) {
			const damaged = new Uint8Array(bytes);
			for (let k = 0; k < 4; k++) damaged[512 + ((i * 7919 + k * 104729) % (damaged.length - 512))] = (i * 31 + k * 97) & 255;
			try {
				readPublisher98(damaged);
			} catch (error) {
				expect((error as Error).name).toMatch(/^(PubFormatError|Ole2\w*Error|CompoundFile\w*)$/);
			}
		}
	}, 30_000);
});
