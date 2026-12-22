/** The colour table of a binary Visio v11 drawing. */
import { dataView, type VsdSplice } from './vsd-chunks.js';
import type { VsdRgb } from './vsd-formula-color.js';
import { VsdError, type VsdBlock, type VsdDrawingData } from './vsd-reader.js';

const COLOR_TABLE = 0x16;
/** 255 means "no colour" where a colour is optional. */
const MAX_COLORS = 254;

export interface VsdColorEdits {
	readonly drawing: VsdDrawingData;
	readonly blockEdits: Map<VsdBlock, VsdSplice[]>;
}

/** Stored colours, followed by those that this edit has added. */
function readTable(drawing: VsdDrawingData, blockEdits: ReadonlyMap<VsdBlock, readonly VsdSplice[]>) {
	const block = drawing.blocks.find((item) => item.type === COLOR_TABLE);
	if (!block) throw new VsdError('missing-color-table');
	const start = block.format & 2 ? 4 : 0;
	const added = (blockEdits.get(block) ?? [])
		.filter((splice) => !splice.remove)
		.map((splice) => splice.insert);
	const count = block.bytes[start + 2] ?? 0;
	const first = start + 4;
	if (block.bytes.length < first + count * 4) throw new VsdError('color-table');
	const entries = [
		...Array.from({ length: count }, (_, i) =>
			block.bytes.subarray(first + i * 4, first + i * 4 + 3),
		),
		...added,
	];
	return { block, start, first, count, added, entries };
}

/** Colour at a place in the table. */
export function vsdColorAt({ drawing, blockEdits }: VsdColorEdits, index: number): VsdRgb | undefined {
	const entry = readTable(drawing, blockEdits).entries[index];
	return entry && { red: entry[0]!, green: entry[1]!, blue: entry[2]! };
}

/** Colour table index for an RGB value, added to the table when it is new. */
export function vsdColorIndex(
	{ drawing, blockEdits }: VsdColorEdits,
	{ red, green, blue }: VsdRgb,
): number {
	if (![red, green, blue].every((v) => Number.isInteger(v) && v >= 0 && v <= 255)) {
		throw new VsdError('invalid-format-value');
	}
	const { block, start, first, count, added, entries } = readTable(drawing, blockEdits);
	const found = entries.findIndex((entry) => entry[0] === red && entry[1] === green && entry[2] === blue);
	if (found >= 0) return found;
	if (entries.length >= MAX_COLORS) throw new VsdError('color-table-full');
	added.push(Uint8Array.of(red, green, blue, 0));
	const splices: VsdSplice[] = [
		{ offset: start + 2, remove: 1, insert: Uint8Array.of(entries.length + 1) },
		...added.map((insert) => ({ offset: first + count * 4, remove: 0, insert })),
	];
	if (start) {
		// A compressed table starts with its decoded size; Visio rejects a stale one.
		const size = new Uint8Array(4);
		const stored = dataView(block.bytes).getUint32(0, true);
		dataView(size).setUint32(0, stored + added.length * 4, true);
		splices.unshift({ offset: 0, remove: 4, insert: size });
	}
	blockEdits.set(block, splices);
	return entries.length;
}
