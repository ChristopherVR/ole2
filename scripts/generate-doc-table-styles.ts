/**
 * Writes src/doc-table-style-data.ts from the document that
 * generate-doc-table-styles.ps1 makes with Word:
 *
 *   bun scripts/generate-doc-table-styles.ts <styles.doc>
 */
import { readFileSync, writeFileSync } from 'node:fs';

import { splitPrls } from '../src/doc-edit-prl.js';
import { openEditSource } from '../src/doc-edit-source.js';
import { decodeTableStyle } from '../src/doc-table-style-codec.js';
import type { TableStyleFamily } from '../src/doc-table-style-codec.js';

const hexOf = (u: Uint8Array) => Buffer.from(u).toString('hex');
const src = openEditSource(new Uint8Array(readFileSync(process.argv[2]!)));
const at = src.ctx.pair(1), sheet = src.ctx.table.slice(at.fc, at.fc + at.lcb), v = new DataView(sheet.buffer);

interface Style { sti: number; name: string; priority: number; shown: boolean; lists: Uint8Array[] }
const styles: Style[] = [];
const cb = v.getUint16(4, true);
for (let i = 0, p = 2 + v.getUint16(0, true); i < v.getUint16(2, true); i++) {
	const q = p + 2;
	p = q + v.getUint16(p, true);
	if (p === q || (v.getUint16(q + 2, true) & 15) !== 3) continue;
	const cch = v.getUint16(q + cb, true);
	let a = q + cb + cch * 2 + 4;
	const lists = Array.from({ length: v.getUint16(q + 4, true) & 15 }, () => {
		a += (a - q) & 1;
		const size = v.getUint16(a, true);
		a += 2 + size;
		return sheet.slice(a - size, a);
	});
	styles.push({
		sti: v.getUint16(q, true) & 0xfff, name: Buffer.from(sheet.slice(q + cb + 2, q + cb + 2 + cch * 2)).toString('utf16le'),
		priority: v.getUint16(q + 16, true) >> 4, shown: (v.getUint16(q + 8, true) & 0x800) === 0,
		// The first record of the table list and the first word of the paragraph list name the style itself.
		lists: [lists[0]!.subarray(4), lists[1]!.subarray(2), lists[2]!],
	});
}

/** Split a property list in fixed digits and colours. */
function split(list: Uint8Array): string[] {
	const out = [''];
	const fixed = (hex: string) => { out[out.length - 1] += hex; };
	const color = (hex: string) => { out.push(hex, ''); };
	for (const { opcode, bytes } of splitPrls(list)) {
		const hex = hexOf(bytes);
		if (opcode === 0xd613 || opcode === 0xd47f || (opcode >= 0xd680 && opcode <= 0xd686)) {
			fixed(hex.slice(0, 6));
			for (let i = 6; i < hex.length; i += 16) { color(hex.slice(i, i + 8)); fixed(hex.slice(i + 8, i + 16)); }
		} else if (opcode === 0xd687) {
			fixed(hex.slice(0, 6));
			color(hex.slice(6, 14)); color(hex.slice(14, 22));
			fixed(hex.slice(22));
		} else if (opcode === 0x6870) { fixed(hex.slice(0, 4)); color(hex.slice(4)); }
		else if (opcode === 0xd66a || opcode === 0xca85 || opcode === 0xc666) {
			fixed(hex.slice(0, 10));
			const [head, ...rest] = split(bytes.subarray(5));
			fixed(head!);
			out.push(...rest);
		} else fixed(hex);
	}
	return out;
}

const families = new Map<string, Style[]>();
for (const s of styles) {
	if (s.name === 'Table Normal' || s.name === 'Table Grid') continue;
	const [, name, accent] = /^(.*?)(?: - Accent (\d))?$/u.exec(s.name)!;
	const own = families.get(name!) ?? [];
	own[Number(accent ?? 0)] = s;
	families.set(name!, own);
}
const plain: TableStyleFamily[] = [];
const shape = (s: Style) => JSON.stringify(s.lists.map((l) => split(l).filter((_, i) => i % 2 === 0)));
for (const [name, all] of families) {
	if (all.length !== 1 && all.length !== 7) throw new Error(`${name}: ${all.length} variants`);
	// In a few styles some variants differ from the others in more than colour.
	for (const form of new Set(all.map(shape))) add(name, all.map((s) => (shape(s) === form ? s : undefined)));
}
function add(name: string, columns: readonly (Style | undefined)[]): void {
	const variants = columns.filter((s) => s !== undefined);
	const forms = variants.map((s) => s.lists.map(split));
	const colors: string[] = [];
	const lists = forms[0]!.map((list, k) => list.map((text, i) => {
		if (forms.some((f) => f[k]!.length !== list.length || (i % 2 === 0 && f[k]![i] !== text))) throw new Error(`${name}: variants differ in more than colour`);
		if (i % 2 === 0) return text;
		const all = forms.map((f) => f[k]![i]!);
		// A colour that no variant changes needs no place of its own.
		if (all.every((c) => c === text)) return text;
		const names = all.map((c) => (c === '000000ff' ? '-' : c.slice(0, 6)));
		const key = columns.map((s) => (s ? names[variants.indexOf(s)] : '')).join(',');
		if (!colors.includes(key)) colors.push(key);
		return String.fromCharCode(65 + colors.indexOf(key));
	}).join('')).join('|');
	if (colors.length > 26) throw new Error(`${name}: too many colours`);
	plain.push({ name, ids: columns.map((s) => s?.sti ?? 0), priority: variants[0]!.priority, shown: variants[0]!.shown, lists, colors: colors.join('|') });
}

// Name the parts that save the most, longest gain first.
let texts = plain.map((f) => f.lists);
const parts: string[] = [];
for (let n = 0; n < 20; n++) {
	const gain = new Map<string, number>();
	for (const t of texts) for (let size = 6; size <= 120; size += 2) for (let i = 0; i + size <= t.length; i++) {
		const piece = t.slice(i, i + size);
		if (/^[\da-f]+$/u.test(piece)) gain.set(piece, (gain.get(piece) ?? 0) + size - 1);
	}
	const best = [...gain].sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : 1))[0]!;
	parts.push(best[0]);
	texts = texts.map((t) => t.split(best[0]).join(String.fromCharCode(103 + n)));
}
const packed = plain.map((f, i) => ({ ...f, lists: texts[i]! }));

for (const f of packed) f.ids.forEach((sti, variant) => {
	if (!sti) return;
	const { table, paragraph, character } = decodeTableStyle(f, variant, parts.join('|'));
	const own = styles.find((s) => s.sti === sti)!;
	if ([table, paragraph, character].some((l, i) => hexOf(l) !== hexOf(own.lists[i]!))) throw new Error(`${own.name}: not the same after decoding`);
});

// Fonts are numbers in the font table of the document; the data names them.
const FONTS = [0x4a4f, 0x4a50, 0x4a51, 0x4a5e];
const fonts = new Map<number, string>();
for (const s of styles) for (const p of splitPrls(s.lists[2]!)) {
	if (!FONTS.includes(p.opcode)) continue;
	const index = p.bytes[2]! | (p.bytes[3]! << 8);
	fonts.set(index, src.formatting.fonts[index]!.name);
}

const q = (s: string) => `'${s}'`;
writeFileSync(new URL('../src/doc-table-style-data.ts', import.meta.url), `/**
 * The built-in table styles as Word 16 writes them in a DOC, made by
 * scripts/generate-doc-table-styles.ts. See doc-table-style-codec for the form.
 *
 * @module doc-table-style-data
 */
import type { TableStyleFamily } from './doc-table-style-codec.js';

export const TABLE_STYLE_PARTS = ${q(parts.join('|'))};

/** Fonts by the numbers that the character lists have, outside the parts such as the first row. */
export const TABLE_STYLE_FONTS: Readonly<Record<number, string>> = { ${[...fonts].map(([i, name]) => `${i}: ${q(name)}`).join(', ')} };

export const TABLE_STYLE_FAMILIES: readonly TableStyleFamily[] = [
${packed.map((f) => `\t{ name: ${q(f.name)}, ids: [${f.ids.join(', ')}], priority: ${f.priority}, shown: ${f.shown}, lists: ${q(f.lists)}, colors: ${q(f.colors)} },`).join('\n')}
];
`);
console.log(`${styles.length} styles read, ${packed.length} families of ${packed.reduce((n, f) => n + f.ids.filter(Boolean).length, 0)} styles written`);
