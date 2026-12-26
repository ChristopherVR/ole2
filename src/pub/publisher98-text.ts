/**
 * Text of Publisher 98 and 2000 files. The stream is that of the current
 * format, but fonts, colours, tabs and lists are stated differently.
 *
 * @module pub/publisher98-text
 */

import { encodeFields, FT, longField, numberOf, parseFields, QUILL, structField, type PubField } from './fields.js';
import { translateColor, type OldPalette } from './publisher98-shapes.js';
import type { Pub98Paragraph, Pub98Story, Pub98TextRun } from './publisher98-types.js';
import type { PubQuill, QuillRun } from './quill.js';
import { characterFormat, CP, effectiveCharacters, effectiveParagraph, paragraphFormat, readTextTables, type PubParagraphFormat, type TextTables } from './text-format.js';
import { isLink, readTokens, tokenText } from './tokens.js';

/** Arrays are flat here: entry times eight plus the field. */
function grouped(fields: readonly PubField[]): Map<number, PubField[]> {
	const groups = new Map<number, PubField[]>();
	for (const field of fields) groups.set(field.id >> 3, [...(groups.get(field.id >> 3) ?? []), { ...field, id: field.id & 7 }]);
	return groups;
}
const OLD_COLOR = 0x2e;
/** Text marks the kinds of colours with other numbers than shapes do: fixed ones, RGB, mixed ones and those of the scheme. */
const MARKS: Readonly<Record<number, number>> = { 0x80: 0, 0x90: 0x20, 0xc0: 0x80, 0xe0: 0xc0 };
const TABS = 0x32;
const TAB_ITEMS = 0x28;
/** Restate fonts, colours and tabs the way the current format does. */
export function translate(fields: readonly PubField[], colors: number[], palette: OldPalette): PubField[] {
	return fields.flatMap((field): PubField[] => {
		if (field.id === CP.fonts && field.fields)
			return [structField(CP.fonts, [...grouped(field.fields)].map(([script, items]) => structField(script, items)), field.type)];
		return field.id === OLD_COLOR ? translatedColor(field, colors, palette) : [field];
	});
}
function translatedColor(field: PubField, colors: number[], palette: OldPalette): PubField[] {
	const value = numberOf([field], OLD_COLOR) ?? 0;
	const mark = MARKS[value >>> 24];
	const color = translateColor(mark === undefined ? value : (value & 0xffffff) + mark * 0x1000000, palette);
	if (color === undefined) return [];
	const known = colors.indexOf(color);
	const index = known >= 0 ? known : colors.push(color) - 1;
	return [structField(CP.color, [longField(0, index)], FT.struct | QUILL)];
}
export function translateTabs(fields: readonly PubField[]): PubField[] {
	return fields.map((field) => {
		if (field.id !== TABS || !field.data) return field;
		const inner = parseFields(field.data).map((item) =>
			item.id === TAB_ITEMS && item.fields ? { ...item, fields: [...grouped(item.fields).values()].map((tab) => structField(0, tab)) } : item,
		);
		return { id: field.id, type: field.type, data: encodeFields(inner) };
	});
}

export function readStories(quill: PubQuill, palette: OldPalette): Pub98Story[] {
	const colors: number[] = [];
	const characters: QuillRun[] = quill.characters.map((run) => ({ end: run.end, fields: translate(run.fields, colors, palette) }));
	const paragraphs: QuillRun[] = quill.paragraphs.map((run) => ({ end: run.end, fields: translateTabs(run.fields) }));
	const stored = readTextTables(quill, palette.scheme);
	const tables: TextTables = {
		...stored,
		styles: stored.styles.map((style) => ({ name: style.name, character: translate(style.character, colors, palette), paragraph: translateTabs(style.paragraph) })),
		colors,
	};
	const paragraphLook = (fields: readonly PubField[]): Omit<PubParagraphFormat, 'list'> => {
		const { list: _list, ...rest } = paragraphFormat(fields, tables);
		return Object.freeze(rest);
	};
	return quill.stories.map((story, index) => {
		const text = quill.text.slice(story.start, story.end - 1);
		const rows: Pub98Paragraph[] = [];
		const runs: Pub98TextRun[] = [];
		let [row, run] = [story.start, story.start].map((at, i) => (i ? characters : paragraphs).findIndex((item) => item.end > at)) as [number, number];
		for (let start = story.start; start < story.end; ) {
			const mark = quill.text.indexOf('\r', start);
			const end = mark < 0 || mark >= story.end ? story.end - 1 : mark;
			while (paragraphs[row] && paragraphs[row]!.end <= end) row++;
			const look = paragraphs[row]?.fields ?? [];
			rows.push(
				Object.freeze({
					start: start - story.start,
					end: end - story.start,
					text: quill.text.slice(start, end),
					direct: paragraphLook(look),
					effective: paragraphLook(effectiveParagraph(look, tables)),
				}),
			);
			// Runs also end with their paragraph, whose style they build on.
			for (let at = start; at <= end && at < story.end - 1; ) {
				while (characters[run] && characters[run]!.end <= at) run++;
				const own = characters[run]?.fields ?? [];
				const stop = Math.min(characters[run]?.end ?? end + 1, end + 1, story.end - 1);
				runs.push(
					Object.freeze({
						start: at - story.start,
						end: stop - story.start,
						text: quill.text.slice(at, stop),
						direct: characterFormat(own, tables),
						effective: characterFormat(effectiveCharacters(own, look, tables), tables),
					}),
				);
				at = stop;
			}
			start = end + 1;
		}
		const links = (readTokens(quill, index)?.tokens ?? []).flatMap((token) => {
			const url = isLink(token) ? tokenText(token) : undefined;
			return url ? [Object.freeze({ start: token.start, end: token.start + token.length, url: url.replace(/\0+$/, '') })] : [];
		});
		return Object.freeze({ id: story.id, text, runs: Object.freeze(runs), paragraphs: Object.freeze(rows), links: Object.freeze(links) });
	});
}
