import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2, parsePub, readPublisher98, type Pub98Shape, type PubShape } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
/** The same publication in the current format, whose values Publisher itself confirmed. */
const current = parsePub(load('publication.pub'));

function compare(old: Pub98Shape, shape: PubShape): void {
	expect(old.id).toBe(shape.id);
	for (const side of ['x', 'y', 'width', 'height'] as const) expect(old.frame[side]).toBeCloseTo(shape.frame[side], 1);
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
		for (const [pages, others] of [[of('page'), current.pages], [of('master'), current.masterPages]] as const)
			pages.forEach((page, i) => {
				expect(page.shapes).toHaveLength(others[i]!.shapes.length);
				page.shapes.forEach((shape, k) => compare(shape, others[i]!.shapes[k]!));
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
	it('leaves other files alone and keeps the byte level model', () => {
		expect(readPublisher98(load('publication.pub'))).toBeUndefined();
		expect(readPublisher98(new Uint8Array(100))).toBeUndefined();
		expect(parseOle2(load('publication-98.pub')).kind).toBe('cfb');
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
