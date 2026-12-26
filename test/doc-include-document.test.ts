import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument } from '../src/index.js';
import { listLevelBytes } from '../src/doc-edit-lists.js';
import { splitPrls } from '../src/doc-edit-prl.js';
import { openEditSource, readBlock } from '../src/doc-edit-source.js';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`fixtures/doc/${name}.doc`, import.meta.url)));
const SOURCE = fixture('include-source');

/** Numbers of saves, places in the Data stream and other values that differ each time. */
const VARIABLE = new Set([0x6815, 0x6816, 0x6467, 0x6817, 0x7479, 0xc66c, 0x2a86, 0x6a03, 0x646b]);
const FONTS = new Set([0x4a4f, 0x4a50, 0x4a51, 0x4a5e]);
const hex = (b: Uint8Array) => [...b].map((x) => x.toString(16).padStart(2, '0')).join('');
const sorted = (o: object) => Object.fromEntries(Object.entries(o).sort((a, b) => (a[0] < b[0] ? -1 : 1)));

/** Everything the paragraphs of a document hold, by the names of styles, fonts and lists. */
function described(bytes: Uint8Array) {
	const src = openEditSource(bytes), { styles, fonts, lists } = src.formatting;
	const look = (grpprl: Uint8Array) => splitPrls(grpprl).filter((p) => !VARIABLE.has(p.opcode)).map(({ opcode, bytes: b }) => {
		const value = b[2]! | ((b[3] ?? 0) << 8), code = opcode.toString(16);
		if (FONTS.has(opcode)) return `${code}=${fonts[value]?.name}`;
		if (opcode === 0x4a30) return `${code}=${styles[value]?.name}`;
		return opcode === 0x460b ? `${code}=${lists.overrides[value - 1]?.lsid ?? 0}` : `${code}=${hex(b.subarray(2))}`;
	}).sort().join(' ');
	const paragraphs = src.paragraphs.map((p) => {
		const block = readBlock(src, p.cpStart, p.cpEnd), own = block.paragraphs[0]!, runs: string[] = [];
		let at = 0, last = '';
		for (const r of block.runs) {
			const now = look(r.grpprl), text = block.text.slice(at, at + r.length);
			if (at && now === last) runs[runs.length - 1] += text;
			else runs.push(`{${now}} ${text}`);
			last = now;
			at += r.length;
		}
		return { style: styles[p.style]?.name, look: look((own.expanded ?? own).grpprl), runs };
	});
	return {
		paragraphs,
		styles: styles.flatMap((s) => (s ? [{
			name: s.name, basedOn: styles[s.basedOn ?? -1]?.name, next: styles[s.next ?? -1]?.name, link: styles[s.link ?? -1]?.name,
			paragraph: sorted({ ...s.paragraph, ilfo: s.paragraph.ilfo && lists.overrides[s.paragraph.ilfo - 1]?.lsid }),
			character: sorted({ ...s.character, fontIds: sorted(Object.fromEntries(Object.entries(s.character.fontIds ?? {}).map(([k, v]) => [k, fonts[v as number]?.name]))) }),
		}] : [])).sort((a, b) => (a.name < b.name ? -1 : 1)),
		lists: lists.definitions.map((l) => ({ lsid: l.lsid, levels: l.levels.map((x) => ({ text: x.text, paragraph: x.paragraph })) })),
		pictures: src.objects.inlinePictures.map((p) => [p.widthTwips, p.heightTwips]),
		bookmarks: src.bookmarks.map((b) => [b.name, src.ctx.text.slice(b.cpStart, b.cpEnd)]).sort(),
	};
}

const document = SOURCE;
const target = (code: string) => {
	const d = createDoc();
	d.replaceRange(0, 0, 'before after');
	d.addField(7, code, 'old');
	return d;
};

describe('INCLUDETEXT from a document', () => {
	it('gives what Word 16 gives: styles, lists, tables, pictures and fields', () => {
		const d = new DocDocument(fixture('include-target'));
		const updates = d.updateFields({ include: (r) => (r.source === 'include-source.doc' ? { document } : undefined) });
		expect(updates.map((u) => u.status)).toEqual(['updated', 'updated', 'updated', 'updated']);
		const ours = described(d.getBytes()), word = described(fixture('include-result'));
		expect(ours.paragraphs).toEqual(word.paragraphs);
		expect(ours.styles).toEqual(word.styles);
		expect(ours.lists).toEqual(word.lists);
		expect(ours.pictures).toEqual(word.pictures);
		expect(ours.bookmarks).toEqual(word.bookmarks);
		// Nothing changes and nothing is added when the fields are updated again.
		const size = d.getBytes().length;
		expect(d.updateFields({ include: () => ({ document }) }).map((u) => u.status).slice(1, 3)).toEqual(['unchanged', 'unchanged']);
		expect(described(d.getBytes())).toEqual(ours);
		expect(d.getBytes().length).toBeLessThan(size * 3);
	});

	it('keeps the look of words with MERGEFORMAT', () => {
		const d = target('INCLUDETEXT "x.doc" span \\* MERGEFORMAT');
		const include = () => ({ document });
		d.updateFields({ include });
		const f = openEditSource(d.getBytes()).fields[0]!, start = f.cpSeparator! + 1;
		d.formatRange(start, start + 4, { underline: 'single' });
		d.replaceRange(start + 5, start + 9, 'thin');
		expect(d.updateFields({ include })[0]).toMatchObject({ status: 'updated', result: 'with bold here\rmine para\rboth' });
		const run = (at: number) => openEditSource(d.getBytes()).paragraphs.flatMap((p) => p.runs).find((r) => at >= r.cpStart && at < r.cpEnd)!.props;
		expect(run(start).underline).toBe('single');
		expect(run(start + 5)).toMatchObject({ bold: true });
		expect(run(start + 10)).toMatchObject({ sizePt: 15 });
	});

	it('leaves the field alone when something cannot come along', () => {
		const result = (code: string, content: object) => target(code).updateFields({ include: () => content as never })[0];
		expect(result('INCLUDETEXT "x.doc" nothing', { document })).toMatchObject({ status: 'skipped', reason: 'missing-bookmark', result: 'old' });
		expect(result('INCLUDETEXT "x.doc"', { document: Uint8Array.of(1, 2, 3) })).toMatchObject({ reason: 'invalid-content' });
		expect(result('INCLUDETEXT "x.doc"', { document: 'text' })).toMatchObject({ reason: 'invalid-content' });
		expect(result('INCLUDEPICTURE "x.doc"', { document })).toMatchObject({ reason: 'invalid-content' });
		expect(result('INCLUDETEXT "x.doc" \\* Upper', { document })).toMatchObject({ reason: 'unsupported-format' });
		expect(result('INCLUDETEXT "x.doc"', { document: fixture('structure-notes') })).toMatchObject({ reason: 'unsupported-content' });
		expect(result('INCLUDETEXT "x.doc"', { document: fixture('structure-sections') })).toMatchObject({ status: 'skipped' });
		const { start } = openEditSource(SOURCE).structure.tables[0]!;
		const part = new DocDocument(SOURCE);
		part.addBookmark('part', start, start + 5);
		expect(result('INCLUDETEXT "x.doc" part', { document: part.getBytes() })).toMatchObject({ reason: 'part-of-a-table' });
		const inside = new DocDocument(SOURCE);
		inside.addBookmark('inside', start, start + 2);
		expect(result('INCLUDETEXT "x.doc" inside', { document: inside.getBytes() })).toMatchObject({ status: 'updated', result: 'c1' });
	});

	it('writes tables that Word opens', () => {
		// Word 16 refuses a file with a gap before the instances of lists, and one with a table of no lists.
		const tables = (name: string) => {
			const d = target(`INCLUDETEXT "x.doc"`);
			expect(d.updateFields({ include: () => ({ document: fixture(name) }) })[0]).toMatchObject({ status: 'updated' });
			const src = openEditSource(d.getBytes());
			return { lists: src.ctx.pair(73), instances: src.ctx.pair(74), levels: listLevelBytes(src).length };
		};
		const odd = tables('tracked-formatting');
		expect(odd.levels % 2).toBe(1);
		expect(odd.instances.fc).toBe(odd.lists.fc + odd.lists.lcb + odd.levels);
		expect(tables('formatting-unicode').lists.lcb).toBe(0);
	});
});
