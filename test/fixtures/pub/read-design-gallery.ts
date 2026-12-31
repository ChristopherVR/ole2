/**
 * Write design-gallery.expected.json from the publications of generate-pub-design-gallery.ps1.
 * A part is its tag and instance, how many groups it is in, its place from the corner of the
 * ground, its turn, fill colours, line width and line colour, and for a text its font and the size
 * of its letters, or 0 when they fit their frame. A table has the letters of its second row, the
 * width of the first column, the height of the first row and the number of rows; a calendar also
 * has the heights of its weeks, and slant and tracking of the first day. Pictures are not
 * written. Of the kinds that design-kinds.expected.json has, only designs with pictures or groups
 * are written, and of the two kinds of calendars only some.
 */
import { readFileSync, writeFileSync } from 'node:fs';

import { parsePub, type PubShape } from '../../../src/index.js';
import { COMPOSED } from '../../../src/pub/design-composed.js';

const directory = process.argv[2]!;
const round = (value: number): number => Math.round(value * 10) / 10;
const CALENDARS: Readonly<Record<number, (index: number, design: number) => boolean>> = { 35: (index) => index % 6 === 2, 77: (index, design) => index % 2 === 0 || design === 5 || design === 15 || design === 47 };
const PLAIN = ['group', 'table', 'formControl'];

function weeksOf(table: NonNullable<PubShape['table']>): unknown[] {
	const day = table.cell(1, table.columnWidths.findIndex((_, column) => table.cell(1, column).text.text)).text.runs[0]!.effective;
	return [...table.rowHeights.slice(1).map(round), day.italic ?? false, day.trackingPercent ?? 100];
}
function partOf(shape: PubShape, depth: number, ground: { x: number; y: number }): unknown[] {
	const { tag = 0, instance = 0 } = shape.designPart ?? {};
	const { x, y, width, height } = shape.frame;
	const isPlain = !PLAIN.includes(shape.type);
	const fill = isPlain && shape.type !== 'line' && shape.fill?.visible ? (shape.fill.gradient?.stops.map((stop) => stop.color.rgb).join() ?? shape.fill.color!.rgb) : '';
	const line = isPlain && shape.line?.visible ? [round(shape.line.widthPoints), shape.line.color!.rgb] : [0, ''];
	const letters = (shape.table?.cell(1, 0).text ?? (shape.type === 'textBox' ? shape.text : undefined))?.runs[0]?.effective;
	const text = letters ? [letters.fontName, shape.type === 'textBox' && shape.textFit !== 'none' ? 0 : letters.fontSizePoints] : shape.table ? ['', 0] : [];
	const table = shape.table ? [round(shape.table.columnWidths[0]!), round(shape.table.rowHeights[0]!), shape.table.rowCount, ...(tag === 1063 ? weeksOf(shape.table) : [])] : [];
	return [tag === 7 ? 0 : tag, instance, depth, round(x - ground.x), round(y - ground.y), round(width), round(height), Math.round(shape.rotationDegrees), fill, ...line, ...text, ...table];
}
const inside = (group: PubShape, depth = 0): (readonly [PubShape, number])[] => group.children.flatMap((shape) => [[shape, depth] as const, ...(shape.type === 'group' ? inside(shape, depth + 1) : [])]);

let scheme: unknown;
const kinds = [68, 105, 106, 79, 102, 77, 35, 103, 104, 107, 108, 109, 133, 153].map((wizard) => {
	const documents = (wizard === 79 ? ['79', '79-2'] : [`${wizard}`]).map((name) => parsePub(new Uint8Array(readFileSync(`${directory}/gallery-${name}.pub`))));
	scheme = documents[0]!.colorScheme;
	const composed = COMPOSED.filter(([other]) => other === wizard).map(([, design]) => design);
	const groups = documents.flatMap((document) => document.pages).flatMap((page) => page.shapes.filter((shape) => shape.designObject?.wizardId === wizard));
	const designs = groups.flatMap((group, i) => {
		const design = group.design!;
		if (composed.length ? !composed.includes(design) : !(CALENDARS[wizard]?.(i + 1, design) ?? true)) return [];
		const ground = group.children.find((shape) => shape.designPart?.tag === 1)!.frame;
		return [`"${design}":${JSON.stringify(inside(group).map(([shape, depth]) => partOf(shape, depth, ground)))}`];
	});
	return `"${wizard}":{\n${designs.join(',\n')}\n}`;
});
writeFileSync(new URL('./design-gallery.expected.json', import.meta.url), `{"width":430,"height":260,"scheme":${JSON.stringify(scheme)},"designs":{\n${kinds.join(',\n')}\n}}\n`);
