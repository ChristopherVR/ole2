/** Ends of a glued connector that Visio does not lead (`ObjType` 0 or 1) after one of its shapes moved.
 *
 * Visio only calculates the cells for the ends anew. An end that is glued to a point goes with that point. One that is
 * glued to a whole shape goes to the middle of a side: left or right where the shapes lie beside each other, else
 * bottom or top, and at both shapes the sides that face each other. The path keeps its form and goes with its begin,
 * so its end need not lie at the shape any more. This was measured on 1,400 lines between two rectangles. */
import type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';

const EPSILON = 1e-6;
/** Between these gaps beside each other Visio takes the one or the other side. */
const BESIDE = 0.75;
const NOT_BESIDE = 0.25;
/** The upper limit was larger for larger shapes: this share of all widths and heights. */
const SHARE = 0.1;

const middle = (low: number, high: number): number => (low + high) / 2;

/** Middle of the side of a shape that faces another one, for an end glued to the whole shape; undefined where Visio's
 * choice is not known. */
export function vsdFacingEnd(own: VsdBox, other: VsdBox): VsdRoutePoint | undefined {
	const across = middle(other.left, other.right) - middle(own.left, own.right);
	const up = middle(other.bottom, other.top) - middle(own.bottom, own.top);
	const gapX = Math.max(other.left - own.right, own.left - other.right);
	const gapY = Math.max(other.bottom - own.top, own.bottom - other.top);
	const size = [own, other].reduce((sum, box) => sum + box.right - box.left + box.top - box.bottom, 0);
	const isBeside = gapY < -EPSILON || gapX > gapY + EPSILON || gapX > Math.max(BESIDE, SHARE * size);
	if (!isBeside && (gapY < EPSILON || gapX > NOT_BESIDE - EPSILON || Math.abs(gapX - gapY) < EPSILON)) return undefined;
	const step = isBeside ? across : up;
	if (Math.abs(step) < EPSILON) return undefined;
	return isBeside
		? { x: step > 0 ? own.right : own.left, y: middle(own.bottom, own.top) }
		: { x: middle(own.left, own.right), y: step > 0 ? own.top : own.bottom };
}

/** The numbers of the transform for new ends. A line that was drawn without width or height keeps its room. */
export function vsdUnledTransform(begin: VsdRoutePoint, end: VsdRoutePoint, thin: { readonly x?: number | undefined; readonly y?: number | undefined }): number[] {
	const [width, height] = [thin.x ?? end.x - begin.x, thin.y ?? end.y - begin.y];
	return [middle(begin.x, end.x), middle(begin.y, end.y), width, height, width / 2, height / 2];
}
