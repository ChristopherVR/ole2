/**
 * The layout summary of the text stream (MCLD): for every story one entry, with
 * one block for each frame or table cell that shows it. Publisher lays text out
 * again when it opens a file, but it rejects a file whose entries do not match
 * the frames. The first four values are screen positions that depend on the zoom
 * at the time of saving; Publisher accepts zeros.
 *
 * @module pub/layout
 */

import { getProp, PROP } from '../ppt/edit/shape-props.js';
import { childrenOf, encodeBlock, FT, joinBytes, longField, numberOf, QUILL, trueField, u32, wordField, type PubField } from './fields.js';
import { frameOf } from './geometry.js';
import { layoutIds } from './indexes.js';
import { withChunk, type PubQuill } from './quill.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';

const NAME = 'MCLD';
const LONG = FT.long | QUILL;
const SHORT = FT.short | QUILL;
const ON = FT.true | QUILL;
const MARGIN = 36576;
const DEFAULT_SPACING = 73152;
/** Height without a limit, for cells that grow with their text. */
const UNLIMITED = 219456000;

/** Drop the summary; `rebuildLayout` makes a new one when the file is written. */
export const withoutLayout = (quill: PubQuill): PubQuill => ({ ...quill, chunks: quill.chunks.filter((chunk) => chunk.name !== NAME) });

interface Slot {
	readonly width: number;
	readonly height: number;
	readonly margins: readonly number[];
	readonly spacing: number;
	readonly cell: boolean;
	readonly anchor: number;
	readonly orientation: number;
}
function slotsOf(session: PubSession, handle: number): Slot[] {
	const fields = session.fields(handle);
	const orientation = (numberOf(fields, SHAPE.orientation) ?? 0) === 2 ? 2 : 1;
	const cells = numberOf(fields, SHAPE.cells);
	if (cells !== undefined) {
		const sizes = childrenOf(fields, SHAPE.grid).map((step) => numberOf(step.fields, 2) ?? 0);
		const columns = numberOf(fields, SHAPE.columns) ?? 0;
		const total = (values: readonly number[]): number => values.reduce((sum, value) => sum + value, 0);
		return childrenOf(session.fields(cells), 2).map((cell) => {
			const at = (id: number): number => numberOf(cell.fields, id) ?? 0;
			return {
				width: total(sizes.slice(at(3), at(4) + 1)),
				height: total(sizes.slice(columns + at(1), columns + at(2) + 1)),
				margins: [0x0a, 0x0b, 0x0c, 0x0d].map(at),
				spacing: 0,
				cell: true,
				anchor: at(7),
				orientation: 1,
			};
		});
	}
	const found = session.shape(handle);
	const frame = frameOf(session, found);
	const prop = (id: number, fallback: number): number => getProp(found.shape, id) ?? fallback;
	return [
		{
			width: Math.round(frame?.width ?? 0),
			height: Math.round(frame?.height ?? 0),
			margins: [PROP.marginLeft, PROP.marginTop, PROP.marginRight, PROP.marginBottom].map((id) => prop(id, MARGIN)),
			spacing: prop(0x8d, DEFAULT_SPACING),
			cell: false,
			anchor: (numberOf(fields, SHAPE.anchor) ?? 0) & 0xff,
			orientation,
		},
	];
}
const blockOf = (slot: Slot): Uint8Array =>
	encodeBlock([
		...[0, 1, 2, 3].map((id) => longField(id, 0, LONG)),
		longField(4, slot.width, LONG),
		longField(5, slot.height, LONG),
		...slot.margins.map((margin, i) => longField(6 + i, margin, LONG)),
		longField(0x0a, slot.cell ? 0 : slot.spacing + 9524, LONG),
		wordField(0x0b, 0, FT.word | QUILL),
		longField(0x0d, 0, LONG),
		longField(0x11, 0, LONG),
		longField(0x12, slot.cell ? UNLIMITED : 0, LONG),
		wordField(0x13, 0xff, SHORT),
		trueField(0x14, ON),
		longField(0x15, slot.orientation, LONG),
		longField(0x16, slot.cell ? 0 : 9525, LONG),
		longField(0x18, slot.anchor, LONG),
		trueField(0x1a, FT.none | QUILL),
		{ id: 0x1d, type: FT.struct | QUILL, fields: [longField(0, -4, LONG)] },
	] satisfies PubField[]);

/** The highest layout id a publication has used, which its summary remembers. */
export function lastLayoutId(quill: PubQuill): number {
	const data = quill.chunks.find((chunk) => chunk.name === NAME)?.data;
	return data && data.length >= 4 ? new DataView(data.buffer, data.byteOffset).getUint32(0, true) : 0;
}

export function rebuildLayout(session: PubSession, remembered: number): PubQuill {
	const { quill } = session;
	if (quill.chunks.some((chunk) => chunk.name === NAME)) return quill;
	const stories = layoutIds(session.contents);
	if (!stories.length) return quill;
	const last = Math.max(remembered, ...stories.map(({ layout }) => layout));
	const parts = [u32(last), u32(stories.length), ...stories.map(({ layout }) => u32(layout))];
	const frames = session.framesByStory;
	// Many frames of a publication are alike.
	const known = new Map<string, Uint8Array>();
	const block = (slot: Slot): Uint8Array => {
		const key = JSON.stringify(slot);
		const made = known.get(key) ?? blockOf(slot);
		known.set(key, made);
		return made;
	};
	for (const { story } of stories) {
		const slots = (frames.get(story) ?? []).flatMap((handle) => slotsOf(session, handle));
		parts.push(encodeBlock([trueField(0, ON), longField(1, 228600, LONG)]), u32(slots.length), ...slots.map(block));
	}
	return withChunk(quill, NAME, 0, joinBytes(parts), NAME);
}
