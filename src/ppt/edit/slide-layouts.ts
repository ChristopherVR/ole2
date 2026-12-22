/**
 * Slide layouts: which placeholders a slide starts with and where they stand
 * ([MS-PPT] 2.5.10, 2.13.21 and 2.13.25).
 *
 * @module ppt/edit/slide-layouts
 */

import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { newShapeId } from './drawing-ids.js';
import { atom, childOf, container, viewOf, type PptNode } from './record-node.js';
import { PROP, setProps } from './shape-props.js';
import { FSP, patriarchOf, readAnchor, shapeIdOf, shapesOf, writeAnchor, type Rect } from './shape-tree.js';

const KIND = { title: 13, body: 14, centerTitle: 15, subTitle: 16, verticalTitle: 17, verticalBody: 18, object: 19 } as const;
const MASTER = { title: 1, body: 2, centerTitle: 3, subTitle: 4 } as const;
/** Part of the title, the body or the whole area between them that a placeholder covers. */
interface Slot {
	kind: keyof typeof KIND;
	/** 0 full, 1 half and 2 quarter of the body area. */
	size?: 0 | 1 | 2;
	/** Column and row, for sizes below the full area; undefined spans all of them. */
	column?: 0 | 1;
	row?: 0 | 1;
}
const title: Slot = { kind: 'title' };
const half = (kind: Slot['kind'], place: { column?: 0 | 1; row?: 0 | 1 }): Slot => ({ kind, size: 1, ...place });
const quarter = (column: 0 | 1, row: 0 | 1): Slot => ({ kind: 'object', size: 2, column, row });
const columns = (left: Slot['kind'], right: Slot['kind']): Slot[] => [title, half(left, { column: 0 }), half(right, { column: 1 })];
const rows = (top: Slot['kind'], bottom: Slot['kind']): Slot[] => [title, half(top, { row: 0 }), half(bottom, { row: 1 })];

const LAYOUTS = {
	blank: { geometry: 16, slots: [] },
	title: { geometry: 0, slots: [{ kind: 'centerTitle' }, { kind: 'subTitle' }] },
	titleOnly: { geometry: 7, slots: [title] },
	titleAndText: { geometry: 1, slots: [title, { kind: 'body' }] },
	titleAndContent: { geometry: 1, slots: [title, { kind: 'object' }] },
	twoTexts: { geometry: 8, slots: columns('body', 'body') },
	twoContents: { geometry: 8, slots: columns('object', 'object') },
	textAndContent: { geometry: 8, slots: columns('body', 'object') },
	contentAndText: { geometry: 8, slots: columns('object', 'body') },
	textOverContent: { geometry: 9, slots: rows('body', 'object') },
	contentOverText: { geometry: 9, slots: rows('object', 'body') },
	textAndTwoContents: { geometry: 10, slots: [title, half('body', { column: 0 }), quarter(1, 0), quarter(1, 1)] },
	twoContentsAndText: { geometry: 11, slots: [title, quarter(0, 0), quarter(0, 1), half('body', { column: 1 })] },
	twoContentsOverText: { geometry: 13, slots: [title, quarter(0, 0), quarter(1, 0), half('body', { row: 1 })] },
	fourContents: { geometry: 14, slots: [title, quarter(0, 0), quarter(1, 0), quarter(0, 1), quarter(1, 1)] },
	content: { geometry: 15, slots: [{ kind: 'object' }] },
	verticalTitleAndText: { geometry: 17, slots: [{ kind: 'verticalTitle' }, { kind: 'verticalBody' }] },
} as const satisfies Readonly<Record<string, { geometry: number; slots: readonly Slot[] }>>;
export type PptSlideLayout = keyof typeof LAYOUTS;
/** Layouts for `document.addSlide`. */
export const pptSlideLayouts = (): PptSlideLayout[] => Object.keys(LAYOUTS) as PptSlideLayout[];

const placeholderTypes = (slots: readonly Slot[]): number[] => Array.from({ length: 8 }, (_, i) => (slots[i] ? KIND[slots[i]!.kind] : 0));
/** The layout that a slide atom names; PowerPoint 2007 and later write every slide as blank. */
export function readLayout(slideAtom: Uint8Array): PptSlideLayout | undefined {
	const geometry = viewOf(slideAtom).getUint32(0, true);
	return pptSlideLayouts().find(
		(name) => LAYOUTS[name].geometry === geometry && placeholderTypes(LAYOUTS[name].slots).every((type, i) => type === slideAtom[4 + i]),
	);
}
export const isLayout = (name: unknown): name is PptSlideLayout => typeof name === 'string' && Object.hasOwn(LAYOUTS, name);
/** The first twelve bytes of a slide atom. */
export const layoutBytes = (name: PptSlideLayout): Uint8Array =>
	new ByteWriter().u32(LAYOUTS[name].geometry).bytes(Uint8Array.from(placeholderTypes(LAYOUTS[name].slots))).toBytes();

const GAP = 0.02;
/** Add the layout's empty placeholders, which take their look from the master. */
export function addPlaceholders(document: PptNode, slide: PptNode, master: PptNode, name: PptSlideLayout, size: { width: number; height: number }): void {
	const part = (x: number, y: number, width: number, height: number): Rect => ({
		x: Math.round(size.width * x),
		y: Math.round(size.height * y),
		width: Math.round(size.width * width),
		height: Math.round(size.height * height),
	});
	const onMaster = (kind: keyof typeof MASTER): { id: number; frame: Rect | undefined } | undefined => {
		for (const { shape } of shapesOf(master)) {
			const client = childOf(shape, OA.ClientData);
			if (client && childOf(client, RT.OEPlaceholderAtom)?.data?.[4] === MASTER[kind]) return { id: shapeIdOf(shape), frame: readAnchor(shape) };
		}
		return undefined;
	};
	const bases = {
		title: onMaster('centerTitle') ?? onMaster('title'),
		body: onMaster('subTitle') ?? onMaster('body'),
	};
	const [head, area] = [bases.title?.frame ?? part(0.05, 0.04, 0.9, 0.167), bases.body?.frame ?? part(0.05, 0.233, 0.9, 0.66)];
	const titled = onMaster('centerTitle') !== undefined;
	const cut = (from: number, length: number, index: 0 | 1 | undefined, gap: number): [number, number] => {
		if (index === undefined) return [from, length];
		const piece = Math.floor((length - gap) / 2);
		return [index ? from + length - piece : from, piece];
	};
	const frameOf = (slot: Slot): Rect => {
		switch (slot.kind) {
			case 'title':
				return head;
			case 'centerTitle':
				return titled ? head : part(0.075, 0.31, 0.85, 0.214);
			case 'subTitle':
				return titled ? area : part(0.15, 0.567, 0.7, 0.256);
			case 'verticalTitle':
				return { x: Math.round(area.x + area.width * 0.76), y: head.y, width: Math.round(area.width * 0.24), height: area.y + area.height - head.y };
			case 'verticalBody':
				return { x: area.x, y: head.y, width: Math.round(area.width * 0.74), height: area.y + area.height - head.y };
			default:
		}
		if (name === 'content') return { x: area.x, y: head.y, width: area.width, height: area.y + area.height - head.y };
		const [x, width] = cut(area.x, area.width, slot.column, Math.round(size.width * GAP));
		const [y, height] = cut(area.y, area.height, slot.row, Math.round(size.height * GAP));
		return { x, y, width, height };
	};
	LAYOUTS[name].slots.forEach((slot: Slot, position) => {
		const isTitle = slot.kind === 'title' || slot.kind === 'centerTitle' || slot.kind === 'verticalTitle';
		const base = isTitle ? bases.title : bases.body;
		const id = newShapeId(document, slide);
		const vertical = slot.kind === 'verticalTitle' || slot.kind === 'verticalBody';
		const shape = container(OA.SpContainer, [
			atom(OA.FSP, new ByteWriter().u32(id).u32(FSP.hasAnchor | (base ? FSP.hasMaster : FSP.hasType)).toBytes(), 1, 2),
			container(OA.ClientData, [
				atom(RT.OEPlaceholderAtom, new ByteWriter().u32(position).u8(KIND[slot.kind]).u8(slot.size ?? 0).u16(0).toBytes()),
			]),
		]);
		setProps(
			shape,
			new Map<number, number>([
				[PROP.protection, 0x01000100],
				...(vertical ? ([[PROP.textFlow, 1]] as const) : []),
				...(base
					? ([[PROP.masterShape, base.id]] as const)
					: ([
							[PROP.fillFlags, 0x100000],
							[PROP.lineFlags, 0x80000],
						] as const)),
			]),
		);
		writeAnchor(shape, frameOf(slot), false);
		const text = slot.kind === 'centerTitle' ? 6 : slot.kind === 'subTitle' ? 5 : isTitle ? 0 : slot.size === 2 ? 8 : slot.size === 1 ? 7 : 1;
		shape.children!.push({ ...container(OA.ClientTextbox, [atom(RT.TextHeaderAtom, new ByteWriter().u32(text).toBytes())]), version: 0 });
		patriarchOf(slide).children!.push(shape);
	});
}
