/** Connectors between two shapes that lie well over each other, in other styles than right-angled.
 * Measured with Visio 16; how many samples there are is in docs/limitations.md. */
import { VSD_USUAL_SPACING, vsdBoxRoute, type VsdBox, type VsdRoutePoint, type VsdRouteSpacing } from './vsd-route-boxes.js';

/** Share of the shorter sides of both shapes that they must have in common, across and along. */
const FACING = 0.1;
const EPSILON = 1e-6;
/** Close to that limit no samples were taken. */
const DOUBT = 0.002;
const STRAIGHT = 2;
/** Tree and simple styles: always around the right side. */
const RIGHT_SIDE = new Set([17, 18, 19, 20, 21, 22]);

/** Whether both shapes share enough of their width and of their height. */
function isWellOver(a: VsdBox, b: VsdBox): boolean {
	const shorter = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
	const least = FACING * (shorter(a) + shorter(b)) + DOUBT;
	return Math.min(a.right, b.right) - Math.max(a.left, b.left) >= least && Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom) >= least;
}

/** Path that Visio draws; undefined where it is not known. */
export function vsdOverlapPath(
	a: VsdBox,
	b: VsdBox,
	style: number,
	spacing: VsdRouteSpacing = VSD_USUAL_SPACING,
): readonly VsdRoutePoint[] | undefined {
	if (!isWellOver(a, b)) return undefined;
	if (style === STRAIGHT) {
		// Around the nearest side, as right-angled ones.
		const route = vsdBoxRoute(a, b, spacing);
		return route?.known ? route.path : undefined;
	}
	if (!RIGHT_SIDE.has(style)) return undefined;
	const x = Math.max(a.right, b.right) + Math.min(spacing.avenueSize.x / 3, spacing.lineToNode.x);
	const [from, to] = [(a.bottom + a.top) / 2, (b.bottom + b.top) / 2];
	if (Math.abs(from - to) < EPSILON) return undefined;
	return [{ x: a.right, y: from }, { x, y: from }, { x, y: to }, { x: b.right, y: to }];
}
