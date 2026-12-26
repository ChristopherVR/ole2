import { readFileSync } from 'node:fs';
import { afterAll, describe, expect, it } from 'vitest';
import { DocDocument, createDoc, parseDoc, readDocModel } from '../src/index.js';

// Word shows stored times in local time, and these files were made ten hours ahead of UTC.
const zone = process.env.TZ;
process.env.TZ = 'Etc/GMT-10';
afterAll(() => {
	if (zone === undefined) delete process.env.TZ;
	else process.env.TZ = zone;
});

const word = (name: string) => new DocDocument(new Uint8Array(readFileSync(new URL(`./fixtures/doc/field-${name}.doc`, import.meta.url))));
const settings = (time: string) => ({ now: new Date(`2026-12-22T${time}`), datePicture: 'yyyy-MM-dd', fileName: 'Document1' });

/** A document with one field per paragraph after `intro`. */
function withFields(intro: string, codes: readonly string[]): DocDocument {
	const d = createDoc();
	d.paragraphs[0]!.text = `${intro}${codes.map(() => '\nx: ').join('')}`;
	const first = d.paragraphs.length - codes.length;
	codes.forEach((code, i) => { d.addField(d.paragraphs[first + i]!.cpEnd - 1, code); });
	return d;
}

describe('field results', () => {
	// Every result in these files was worked out by Word 16; what differs was not known yet when it did.
	it.each([
		['results', '12:52:00', 120, ['LASTSAVEDBY', 'NUMWORDS', 'NUMCHARS'], 9],
		['formats', '12:55:25', 212, ['SAVEDATE \\@ "yyyy"'], 15],
		['tables', '12:57:00', 51, [], 9],
	] as const)('agrees with Word on field-%s.doc', (name, time, count, updated, skipped) => {
		const d = word(name);
		const updates = d.updateFields(settings(time));
		expect(updates).toHaveLength(count);
		expect(updates.filter((u) => u.status === 'updated').map((u) => u.instruction)).toEqual(updated);
		expect(updates.filter((u) => u.status === 'skipped').length).toBeLessThanOrEqual(skipped);
		expect(updates.filter((u) => u.status === 'skipped').every((u) => u.reason)).toBe(true);
	}, 30_000);

	it('counts the words and characters Word counts', () => {
		const d = word('results');
		const kinds = ['NUMWORDS', 'NUMCHARS'];
		d.updateFields({ kinds });
		// The numbers of Word 16 for this file, taken after the first update.
		expect(d.updateFields({ kinds }).filter((u) => u.reason !== 'not-selected').map((u) => [u.status, u.result])).toEqual([['unchanged', '304'], ['unchanged', '957']]);
	});

	it('works values out again when the document changes', () => {
		const d = word('results');
		d.replaceRange(0, 2, '25');
		d.replaceRange(3, 8, 'goodbye');
		d.tables[0]!.rows[1]!.cells[0]!.text = '100';
		d.setVariable('V1', 'other');
		d.documentProperties.setBuiltIn('title', 'Another title');
		const updates = d.updateFields(settings('12:52:00'));
		const result = (code: string) => d.fields.find((f) => f.instruction === code)!.result;
		// Word 16 got the same results when it updated this file itself.
		expect(updates.filter((u) => u.status === 'updated')).toHaveLength(27);
		expect(result('REF num1 \\* OrdText')).toBe('twenty-fifth');
		expect(result('REF word1 \\* Caps')).toBe('Goodbye Big World');
		expect(result('= num1 * 2')).toBe('50');
		expect(result('DOCVARIABLE v1')).toBe('other');
		expect(result('TITLE \\* Upper')).toBe('ANOTHER TITLE');
		expect(result('=AVERAGE(A2:B3)')).toBe('278.88');
		expect(d.variables).toEqual([{ name: 'v1', value: 'other' }]);
		expect(readDocModel(d.serialize()).warnings).toEqual([]);
		// The counts include the results, their own too, so they can change once more.
		expect(d.updateFields(settings('12:52:00')).filter((u) => u.status === 'updated').every((u) => /^NUM/u.test(u.instruction))).toBe(true);
		expect(d.updateFields(settings('12:52:00')).every((u) => u.status !== 'updated')).toBe(true);
	}, 30_000);

	it('writes ordinals in the language of the field', () => {
		// 1031 is German and 1036 French; Word 16 writes the same.
		for (const [languageId, ordinal] of [[1031, '21.'], [1036, '21e'], [1033, '21st']] as const) {
			const d = createDoc({ languageId });
			d.addField(0, '= 21 \\* CardText');
			d.addField(0, '= 21 \\* Ordinal');
			const [first, second] = d.updateFields();
			expect(first!.result).toBe(ordinal);
			expect(second).toMatchObject(languageId === 1033 ? { result: 'twenty-one' } : { status: 'skipped', reason: 'unsupported-language' });
		}
	});

	it('fills in new fields, also under a password, and keeps their formatting', () => {
		const d = withFields('Total 1200 units', ['SEQ Figure', 'SEQ Figure', 'REF n \\# "#,##0"', '= n / 7', 'DATE \\@ "d MMMM yyyy"', 'PAGE']);
		d.addBookmark('n', 6, 10);
		const last = d.fields[3]!.details;
		d.formatRange(last.cpBegin, last.cpEnd + 1, { bold: true });
		const updates = d.updateFields({ ...settings('09:00:00'), locale: 'de-DE' });
		expect(updates.map((u) => u.result)).toEqual(['1', '2', '1,200', '171.43', '22 Dezember 2026', '']);
		expect(updates[5]).toMatchObject({ status: 'skipped', reason: 'no-layout' });
		const back = parseDoc(d.serialize({ password: 'p' }), { password: 'p' });
		expect(back.fields.map((f) => f.result)).toEqual(['1', '2', '1,200', '171.43', '22 Dezember 2026', '']);
		expect(back.paragraphs[4]!.runs.at(-1)!.format).toMatchObject({ bold: true });
		expect(updates[4]!.cpBegin).toBe(back.fields[4]!.details.cpBegin);
	});

	it('takes the result of a field inside an instruction, and never records results as changes', () => {
		const d = withFields('12', ['SEQ A']);
		d.addField(d.paragraphs[1]!.cpStart, 'IF  = "2" "yes" "no"', 'old');
		d.addField(d.fields[0]!.details.cpBegin + 5, '= 1 + 1');
		d.recordChanges = { author: 'Reviewer' };
		expect(d.updateFields().map((u) => [u.instruction.slice(0, 3), u.result])).toEqual([['IF ', 'yes'], ['= 1', '2'], ['SEQ', '1']]);
		expect(d.fields.map((f) => f.result)).toEqual(['yes', '2', '1']);
		expect(d.revisions).toEqual([]);
	});

	it('keeps a result that a note or comment stands in', () => {
		const d = createDoc();
		d.paragraphs[0]!.text = 'x';
		d.addField(1, '= 1 + 1', 'old');
		d.addFootnote(d.fields[0]!.details.cpSeparator! + 2, 'note', '*');
		expect(d.updateFields()[0]).toMatchObject({ status: 'skipped', reason: 'result-holds-references' });
		expect(d.footnotes).toHaveLength(1);
	});

	it('updates one field or some kinds only', () => {
		const d = withFields('12', ['SEQ A', 'SEQ A', '= 1 + 1']);
		expect(d.fields[1]!.update()).toMatchObject({ status: 'updated', result: '2' });
		expect(d.fields.map((f) => f.result)).toEqual(['', '2', '']);
		expect(d.updateFields({ kinds: ['='] }).map((u) => u.reason ?? u.status)).toEqual(['not-selected', 'not-selected', 'updated']);
		expect(d.fields.map((f) => f.result)).toEqual(['', '2', '2']);
	});

	it('leaves the old result and gives the reason when a field cannot be worked out', () => {
		const d = withFields('12', ['REF missing', '= 1 / 0', '= 2 +', 'DOCPROPERTY Nope', 'TITLE "New"', 'IF 1', '= 5 \\* CardText \\* Bogus', 'QUOTE 7', `= ${'('.repeat(500)}1${')'.repeat(500)}`]);
		const before = d.serialize();
		expect(d.updateFields().map((u) => u.reason)).toEqual(['missing-bookmark', 'division-by-zero', 'formula-error', 'unknown-property', 'sets-a-property', 'bad-instruction', 'unsupported-format', 'unsupported-content', 'formula-error']);
		expect(d.serialize()).toEqual(before);
		d.addBookmark('self', 0, d.fields[0]!.details.cpEnd + 1);
		d.fields[0]!.instruction = 'REF self';
		expect(d.fields[0]!.update().reason).toBe('refers-to-itself');
	});

	it('edits document variables', () => {
		const d = createDoc();
		expect(d.variables).toEqual([]);
		d.setVariable('one', '1');
		d.setVariable('two', 'zwei');
		d.setVariable('ONE', 'eins');
		expect(new DocDocument(d.serialize()).variables).toEqual([{ name: 'one', value: 'eins' }, { name: 'two', value: 'zwei' }]);
		d.setVariable('one', undefined);
		d.setVariable('two', undefined);
		expect(new DocDocument(d.serialize()).variables).toEqual([]);
		expect(() => d.setVariable('', 'x')).toThrow('invalid-variable');
	});
});
