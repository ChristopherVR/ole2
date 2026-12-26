/**
 * Lines of text in the metafiles that generate-pub-flow.ps1 lets Publisher write: one
 * file for each page, only with text in Arial. Letters are stored as glyphs, which
 * Arial has 29 places before their ASCII codes.
 *
 *     node read-emf-lines.mjs <folder> <heights.json> <output file>
 */
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const [, , folder, heights, output] = process.argv;
const [SAVE, RESTORE, SET_TRANSFORM, CHANGE_TRANSFORM, TEXT] = [33, 34, 35, 36, 84];
const GLYPHS = 0x10;
const PIXEL = 0.48;
const times = (p, r) => [p[0] * r[0] + p[1] * r[2], p[0] * r[1] + p[1] * r[3], p[2] * r[0] + p[3] * r[2], p[2] * r[1] + p[3] * r[3], p[4] * r[0] + p[5] * r[2] + r[4], p[4] * r[1] + p[5] * r[3] + r[5]];

function piecesOf(data) {
	const found = [], stack = [];
	let place = [1, 0, 0, 1, 0, 0];
	for (let at = 0; at + 8 <= data.length; ) {
		const [type, size] = [data.readUInt32LE(at), data.readUInt32LE(at + 4)];
		const six = () => [0, 1, 2, 3, 4, 5].map((i) => data.readFloatLE(at + 8 + 4 * i));
		if (type === SAVE) stack.push(place);
		if (type === RESTORE) place = stack.pop() ?? place;
		if (type === SET_TRANSFORM) place = six();
		if (type === CHANGE_TRANSFORM) {
			const mode = data.readUInt32LE(at + 32);
			place = mode === 1 ? [1, 0, 0, 1, 0, 0] : mode === 2 ? times(six(), place) : mode === 3 ? times(place, six()) : six();
		}
		if (type === TEXT) {
			const [x, y, count, offset, options] = [36, 40, 44, 48, 52].map((field) => data.readInt32LE(at + field));
			const text = Array.from({ length: count }, (_, i) => String.fromCharCode(data.readUInt16LE(at + offset + 2 * i) + (options & GLYPHS ? 29 : 0))).join('');
			if (text.trim()) found.push({ x: (x * place[0] + y * place[2] + place[4]) * PIXEL, y: (x * place[1] + y * place[3] + place[5]) * PIXEL, text });
		}
		if (!size) break;
		at += size;
	}
	return found;
}
const pages = readdirSync(folder).filter((name) => name.endsWith('.emf')).length;
const lines = Array.from({ length: pages }, (_, page) => {
	const found = [];
	let last;
	const pieces = piecesOf(readFileSync(join(folder, `${page + 1}.emf`)));
	// Lines of vertical text follow each other from right to left.
	const vertical = JSON.parse(readFileSync(heights, 'utf8')).vertical.includes(page + 1);
	for (const piece of pieces) {
		const [along, across] = vertical ? [piece.y, piece.x] : [piece.x, piece.y];
		if (last && Math.abs(last.across - across) < 1 && along > last.along) found[found.length - 1] += piece.text;
		else found.push(piece.text);
		last = { along, across };
	}
	return found.map((line) => line.replace(/ +/g, ' ').trim());
});
writeFileSync(output, `${JSON.stringify({ lines, rows: JSON.parse(readFileSync(heights, 'utf8')).rows }, null, '\t')}\n`);
