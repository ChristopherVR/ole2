/**
 * Add fonts to the font table (SttbfFfn, [MS-DOC] 2.9.286; FFN, 2.9.82).
 *
 * @module doc-edit-fonts
 */
import { refuse } from './doc-edit-error.js';
import { concatBytes } from './doc-edit-prl.js';
import { readDocFonts } from './doc-fonts.js';
import type { DocFont } from './doc-fonts.js';
import type { StoryContext } from './doc-story.js';

const FONT_TABLE = 15;

/** FFID (pitch, TrueType, family) of common fonts; others are written as variable-pitch TrueType of unknown family. */
const KNOWN_FFID: Readonly<Record<string, number>> = {
	arial: 0x26, calibri: 0x26, verdana: 0x26, tahoma: 0x26, 'segoe ui': 0x26, helvetica: 0x26, aptos: 0x26,
	'times new roman': 0x16, cambria: 0x16, georgia: 0x16, garamond: 0x16,
	symbol: 0x16, 'courier new': 0x35, consolas: 0x35,
};

/** An FFN for a TrueType font of normal weight. */
export function fontEntry(name: string, charset = 0): Uint8Array {
	const entry = new Uint8Array(1 + 39 + (name.length + 1) * 2);
	const view = new DataView(entry.buffer);
	entry[0] = entry.length - 1;
	entry[1] = KNOWN_FFID[name.toLowerCase()] ?? 0x06;
	view.setUint16(2, 400, true);
	entry[4] = charset;
	for (let i = 0; i < name.length; i++) view.setUint16(40 + i * 2, name.charCodeAt(i), true);
	return entry;
}

export const isFontName = (name: unknown): name is string => typeof name === 'string' && /^[^\u0000-\u001f]{1,31}$/u.test(name);

/** Font lookup for one edit; new fonts are collected and written with {@link FontEditor.table}. */
export class FontEditor {
	readonly #ctx: StoryContext;
	readonly #fonts: DocFont[];
	readonly #added: Uint8Array[] = [];

	constructor(ctx: StoryContext) {
		this.#ctx = ctx;
		this.#fonts = readDocFonts(ctx.table, ctx.pair(FONT_TABLE));
	}

	/** Index of `name`, compared without case; appends a font when the table has none, with the `record` of another document if given. */
	index(name: unknown, record?: Uint8Array): number {
		if (!isFontName(name)) return refuse('invalid-formatting');
		const hit = this.#fonts.find((f) => f.name.toLowerCase() === name.toLowerCase());
		if (hit) return hit.index;
		const at = this.#ctx.pair(FONT_TABLE);
		const declared = at.lcb >= 4 && at.fc <= this.#ctx.table.length - 4 ? this.#ctx.table[at.fc]! | (this.#ctx.table[at.fc + 1]! << 8) : -1;
		// Appending is only right when every existing entry was understood.
		if (declared !== this.#fonts.length - this.#added.length) return refuse('unreadable-font-table');
		const entry = record ?? fontEntry(name);
		const ffid = entry[1]!;
		const index = this.#fonts.length;
		if (index >= 0x7ff0) return refuse('resource-limit');
		this.#fonts.push({ index, name, family: ffid >> 4, pitch: ffid & 3, trueType: true, weight: 400, charset: 0 });
		this.#added.push(entry);
		return index;
	}

	/** The extended table, or undefined when no font was added. */
	table(): readonly [number, Uint8Array] | undefined {
		if (!this.#added.length) return undefined;
		const at = this.#ctx.pair(FONT_TABLE);
		const bytes = concatBytes([this.#ctx.table.slice(at.fc, at.fc + at.lcb), ...this.#added]);
		new DataView(bytes.buffer).setUint16(0, this.#fonts.length, true);
		if (readDocFonts(bytes, { fc: 0, lcb: bytes.length }).length !== this.#fonts.length) refuse('unreadable-font-table');
		return [FONT_TABLE, bytes];
	}
}
