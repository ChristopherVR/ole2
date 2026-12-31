/**
 * Draws a list of shapes, texts and pictures into an enhanced metafile. That
 * format has no opacity for groups, so their members are drawn from the top
 * down, each only where nothing of the group is yet.
 *
 * @module svg/render
 */

import type { Anchor, Combine, EmfWriter, Font, Pen, Rgb } from './emf-writer.js';
import { cornersOf, determinant, flattened, keepsShape, polygonOf, type Box, type Point, type Matrix, type Outline } from './geometry.js';
import { drawGradient, isOpaque, type Gradient } from './gradient.js';
import { mitres, strokeArea } from './stroke.js';

export type Paint = { readonly rgb: Rgb; readonly alpha: number } | { readonly gradient: Gradient; readonly alpha: number } | { readonly tiles: readonly Item[]; readonly alpha: number };
/** An area: an outline, what a pen covers along it, or the letters of a text. */
export type Region =
	| { readonly outline: Outline; readonly evenOdd: boolean; readonly pen?: Pen; readonly world?: undefined; /** Made of lines, which do not count for the size of a group. */ readonly line?: boolean }
	| { readonly text: string; readonly x: number; readonly y: number; readonly font: Font; readonly anchor: Anchor; readonly advances?: readonly number[]; readonly world?: Matrix; readonly pen?: undefined; readonly outlined?: Pen; readonly flow?: 'first' | 'next' };
export interface Leaf {
	readonly region: Region;
	/** Nothing is drawn with an opacity of 0, but the shape counts for the size of its group. */
	readonly paint: Paint;
	readonly bounds: Box;
	/** The area that counts for the size of a group, where it is not the region. */
	readonly frame?: readonly Point[];
}
export interface Bitmap { readonly region: Region; readonly bitmap: { readonly width: number; readonly height: number; readonly rgba: Uint8Array; readonly opaque: boolean }; readonly alpha: number; readonly bounds: Box; readonly frame?: readonly Point[] }
export interface Group { readonly items: readonly Item[]; readonly opacity: number; readonly clips: readonly Region[] }
export type Item = Leaf | Bitmap | Group;

const SOLID = 0.998;
const isGroup = (item: Item): item is Group => 'items' in item;
const overlaps = (a: Box, b: Box): boolean => a.left < b.right && b.left < a.right && a.top < b.bottom && b.top < a.bottom;

export function drawItems(writer: EmfWriter, items: readonly Item[], refuse: (what: string) => never, opacity = 1): void {
	const clip = (region: Region, combine: Combine): void => {
		// Windows widens the outlines of letters to hairlines only.
		if (!('outline' in region) && region.outlined) refuse('text whose outline is translucent or has a gradient or pattern');
		writer.world(region.world);
		if ('outline' in region) writer.clip(region.pen ? strokeArea(flattened(region.outline, 4 / writer.unit), region.pen, 4 / writer.unit) : region.outline, region.evenOdd, combine);
		else writer.clipText(region.text, region.x, region.y, region.font, region.anchor, combine, region.advances);
		writer.world();
	};
	const paint = (item: Leaf | Bitmap, share: number): void => {
		const { region, bounds } = item;
		if ('bitmap' in item) {
			const { width, height, rgba } = item.bitmap;
			writer.within(() => {
				clip(region, 'and');
				writer.image(width, height, rgba, bounds, item.alpha * share);
			});
			return;
		}
		const alpha = item.paint.alpha * share;
		if (alpha < 0.002) return;
		if ('rgb' in item.paint && alpha >= SOLID) {
			writer.world(region.world);
			if (!('outline' in region)) {
				if (region.outlined) writer.strokeText(region.text, region.x, region.y, region.font, region.anchor, region.outlined, item.paint.rgb, region.advances);
				else if (region.world && !(keepsShape(region.world) && determinant(region.world) > 0)) writer.fillText(region.text, region.x, region.y, region.font, region.anchor, item.paint.rgb, region.advances);
				else writer.text(region.text, region.x, region.y, region.font, region.anchor, item.paint.rgb, region.advances, region.flow);
			} else if (region.pen) {
				writer.stroke(region.outline, region.pen, item.paint.rgb);
				const corners = mitres(flattened(region.outline, 4 / writer.unit), region.pen);
				if (corners.length) writer.fill(corners, false, item.paint.rgb);
			}
			else writer.fill(region.outline, region.evenOdd, item.paint.rgb);
			writer.world();
			return;
		}
		writer.within(() => {
			clip(region, 'and');
			if ('rgb' in item.paint) writer.tint(bounds, item.paint.rgb, alpha);
			else if ('gradient' in item.paint) drawGradient(writer, item.paint.gradient, bounds, alpha, refuse);
			else drawItems(writer, [{ items: item.paint.tiles, opacity: alpha, clips: [] }], refuse);
		});
	};
	/** The members of a group, with opacity and clipping of the groups inside. */
	const leaves = (list: readonly Item[], share: number, clips: readonly Region[]): { item: Leaf | Bitmap; share: number; clips: readonly Region[] }[] =>
		list.flatMap((item) => (isGroup(item) ? leaves(item.items, share * item.opacity, [...clips, ...item.clips]) : 'paint' in item && item.paint.alpha < 0.002 ? [] : [{ item, share, clips }]));
	const translucent = (list: readonly Item[], share: number): void => {
		const all = leaves(list, 1, []);
		// The square of the number of members is what the search below takes.
		if (all.length > 4000) refuse('a translucent group of more than 4,000 parts');
		const covered = all.some(({ item: a }, i) => all.some(({ item: b }, k) => k > i && overlaps(a.bounds, b.bounds)));
		if (!covered) {
			drawItems(writer, list, refuse, share);
			return;
		}
		const solid = ({ item, share: own, clips }: (typeof all)[number]): boolean => own >= SOLID && !clips.length && ('bitmap' in item ? item.bitmap.opaque && item.alpha >= SOLID : item.paint.alpha >= SOLID && ('rgb' in item.paint || ('gradient' in item.paint && isOpaque(item.paint.gradient))));
		// What nothing lies under can be of any kind: it only has to be above none.
		if (!all.every((leaf, i) => solid(leaf) || !all.some(({ item }, k) => k < i && overlaps(item.bounds, leaf.item.bounds)))) refuse('a translucent group with overlapping parts that are translucent or clipped themselves');
		writer.within(() => {
			for (let i = all.length - 1; i >= 0; i--) {
				const { item, share: own, clips } = all[i]!;
				writer.within(() => {
					for (const region of clips) clip(region, 'and');
					paint(item, own * share);
				});
				if (i && solid(all[i]!) && all.some(({ item: below }, k) => k < i && overlaps(below.bounds, item.bounds))) clip(item.region, 'without');
			}
		});
	};
	for (const item of items) {
		if (!isGroup(item)) {
			paint(item, opacity);
			continue;
		}
		const share = opacity * item.opacity;
		if (share < 0.002 || !item.items.length) continue;
		const inside = (): void => {
			if (item.opacity < SOLID) translucent(item.items, share);
			else drawItems(writer, item.items, refuse, opacity);
		};
		if (!item.clips.length) inside();
		else
			writer.within(() => {
				for (const region of item.clips) clip(region, 'and');
				inside();
			});
	}
}

export const boxRegion = (box: Box): Region => ({ outline: polygonOf(cornersOf(box)), evenOdd: false });
export function boundsOfItems(items: readonly Item[]): Box[] {
	return items.flatMap((item) => (isGroup(item) ? boundsOfItems(item.items) : 'paint' in item && item.paint.alpha < 0.002 ? [] : [item.bounds]));
}
