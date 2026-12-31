/** Right-angled path between a point on the side of a shape and an end that is not glued.
 *
 * Visio takes the shortest path that leaves the side straight for the pad and keeps the pad from the shape. Two
 * such paths are equally long: one arrives along the direction of the side, the other one across it. Which
 * one it takes depends on the side, on where the end lies, and on where the connector begins. The rules were found
 * on 350 connectors that Visio 16 drew. */
import type { VsdRoutePoint } from './vsd-route-boxes.js';
import { VSD_MAZE_PAD as PAD, type VsdMazeEnd } from './vsd-route-maze.js';

/** Lines closer than this to where another rule begins are not certain. */
const DOUBT = 0.02;

/** Path from the glued end; undefined where Visio is not known to draw it. `isBegin` tells whether the connector
 * begins at the point. */
export function vsdLoosePath({ box, point, side }: VsdMazeEnd, end: VsdRoutePoint, isBegin: boolean): VsdRoutePoint[] | undefined {
	const upright = side === 'T' || side === 'B';
	const sign = side === 'T' || side === 'R' ? 1 : -1;
	// Distances out of the side, and to the right or up along it, from the point.
	const out = ({ x, y }: VsdRoutePoint): number => sign * (upright ? y - point.y : x - point.x);
	const along = ({ x, y }: VsdRoutePoint): number => (upright ? x - point.x : y - point.y);
	const at = (ahead: number, aside: number): VsdRoutePoint =>
		(upright ? { x: point.x + aside, y: point.y + sign * ahead } : { x: point.x + sign * ahead, y: point.y + aside });
	const [ahead, aside] = [out(end), along(end)];
	const [low, high] = upright ? [box.left - point.x, box.right - point.x] : [box.bottom - point.y, box.top - point.y];
	const depth = upright ? box.top - box.bottom : box.right - box.left;
	const behind = -ahead - depth;
	const beside = Math.max(low - aside, aside - high);
	if (ahead > PAD + 0.005) return Math.abs(aside) < 0.05 ? undefined : [point, at(ahead, 0), end];
	if (ahead > 0) return undefined;
	/** Around the shape on one side, and level to the end. */
	const around = (line: number): VsdRoutePoint[] => [point, at(PAD, 0), at(PAD, line), at(ahead, line), end];
	if (beside < 0) {
		if (behind < 2 * PAD) return undefined;
		const [left, right] = [low - PAD, high + PAD];
		const lead = Math.abs(left) + Math.abs(aside - left) - Math.abs(right) - Math.abs(aside - right);
		return Math.abs(lead) < DOUBT ? undefined : around(lead < 0 ? left : right);
	}
	if (beside < PAD + DOUBT) return undefined;
	// Around a corner of the shape the room is halved.
	if (beside < 2 * PAD + DOUBT && Math.abs(behind) < 2 * PAD + DOUBT) return undefined;
	const plain = [point, at(PAD, 0), at(PAD, aside), end];
	const led = around(aside < low ? low - PAD : high + PAD);
	if (behind < -0.15) {
		if (!isBegin) return beside < 0.4 ? undefined : led;
		return beside < 0.55 ? undefined : plain;
	}
	// Behind the shape the line goes around the far corner as well, or straight on.
	if (isBegin === upright) return behind < 0.45 ? undefined : led;
	if (isBegin) return behind < 0 && beside < 0.55 ? undefined : plain;
	return behind < 0.04 ? undefined : plain;
}
