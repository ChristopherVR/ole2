/**
 * Paths of the preset motion path effects, drawn here from simple formulas.
 * Coordinates are fractions of the slide, measured from the shape's place.
 *
 * @module ppt/edit/motion-paths
 */

import { refuse } from './text-body.js';

type Point = readonly [number, number];
interface Curve {
	at: (t: number) => Point;
	pieces: number;
}
const isCurve = (part: Point | Curve): part is Curve => 'pieces' in part;
const R = 0.125;
const TURN = Math.PI * 2;
const show = (value: number): string => String(Math.round(value * 10000) / 10000 || 0);
/** Points are joined by lines, curves become Bézier pieces; everything moves so that the first point is the origin. */
function draw(end: 'Z' | 'E', ...parts: ReadonlyArray<Point | Curve>): string {
	const first = parts[0]!;
	const origin = isCurve(first) ? first.at(0) : first;
	const put = ([x, y]: Point): string => `${show(x - origin[0])} ${show(y - origin[1])}`;
	const words = ['M 0 0'];
	parts.forEach((part, index) => {
		if (!isCurve(part)) {
			if (index) words.push(`L ${put(part)}`);
			return;
		}
		if (index) words.push(`L ${put(part.at(0))}`);
		const size = 1 / part.pieces;
		const slope = (t: number): Point => {
			const [a, b] = [part.at(t - 1e-5), part.at(t + 1e-5)];
			return [((b[0] - a[0]) / 2e-5) * (size / 3), ((b[1] - a[1]) / 2e-5) * (size / 3)];
		};
		for (let piece = 0; piece < part.pieces; piece++) {
			const [from, to] = [piece * size, (piece + 1) * size];
			const [p, q, dp, dq] = [part.at(from), part.at(to), slope(from), slope(to)];
			words.push(`C ${put([p[0] + dp[0], p[1] + dp[1]])} ${put([q[0] - dq[0], q[1] - dq[1]])} ${put(q)}`);
		}
	});
	return `${words.join(' ')} ${end}`;
}
const curve = (pieces: number, at: Curve['at']): Curve => ({ at, pieces });
/** Point at an angle that starts at the top and turns clockwise, in parts of a turn. */
const around = (radius: number, turn: number): Point => [radius * Math.sin(turn * TURN), -radius * Math.cos(turn * TURN)];
const polar = (pieces: number, radius: (turn: number) => number): string => draw('Z', curve(pieces, (t) => around(radius(t), t)));
const corners = (count: number, inner?: number, from = 0): string =>
	draw('Z', ...Array.from({ length: inner === undefined ? count : count * 2 }, (_, i, all = inner === undefined ? count : count * 2) => around(inner !== undefined && i % 2 ? R * inner : R, from + i / all)));
const polygon = (...points: Point[]): string => draw('Z', ...points);
const arc = (x: number, y: number, radius: number, from: number, to: number): Curve =>
	curve(Math.max(1, Math.ceil(Math.abs(to - from) * 4)), (t) => {
		const [dx, dy] = around(radius, from + (to - from) * t);
		return [x + dx, y + dy];
	});
const line = (x: number, y: number): string => draw('E', [0, 0], [x, y]);
const open = (pieces: number, at: Curve['at']): string => draw('E', curve(pieces, at));
const bow = (across: boolean, by: number): string => open(2, (t) => (across ? [t / 4, by * Math.sin(t * Math.PI)] : [by * Math.sin(t * Math.PI), t / 4]));
const waves = (count: number, height: (t: number) => number): string => open(count * 4, (t) => [t / 4, height(t) * Math.sin(t * count * TURN)]);
const turning = (x: number, y: number, first: 'x' | 'y'): string => {
	const [mx, my] = [x / 2, y / 2];
	const quarter = curve(1, (t) => {
		const [far, near] = [Math.sin((t * Math.PI) / 2), 1 - Math.cos((t * Math.PI) / 2)];
		return first === 'x' ? [mx + mx * far, my * near] : [mx * near, my + my * far];
	});
	return draw('E', [0, 0], quarter, [x, y]);
};
const spiral = (side: number): string => open(12, (t) => [side * R * (1 - t) * Math.sin(t * 2 * TURN), R - R * (1 - t) * Math.cos(t * 2 * TURN)]);
const bounce = (side: number): string =>
	draw('E', ...[0.4, 0.3, 0.18, 0.12].map((width, i, all): Curve => {
		const start = all.slice(0, i).reduce((sum, value) => sum + value, 0);
		return curve(2, (t) => [side * (start + width * t) * 0.25, -0.62 * width * Math.sin(t * Math.PI)]);
	}));
const curvy = (side: number): string => open(6, (t) => [side * 0.04 * Math.sin(t * 1.5 * TURN), t / 4]);
const heart = (t: number): Point => {
	const a = t * TURN;
	return [(16 * Math.sin(a) ** 3) / 136, -(13 * Math.cos(a) - 5 * Math.cos(2 * a) - 2 * Math.cos(3 * a) - Math.cos(4 * a)) / 136];
};
const crossed = (a: number, b: number): string =>
	polygon([-a, -b], [a, -b], [a, -a], [b, -a], [b, a], [a, a], [a, b], [-a, b], [-a, a], [-b, a], [-b, -a], [-a, -a]);

/** Paths by effect number, 1 first. */
const PATHS = {
	pathCircle: () => polar(4, () => R),
	pathRightTriangle: () => polygon([0, 0], [0, -0.15], [0.25, 0]),
	pathDiamond: () => corners(4),
	pathHexagon: () => corners(6),
	pathFivePointStar: () => corners(5, 0.38),
	pathCrescentMoon: () => draw('Z', arc(0, 0, R, -0.1, -0.9), arc(0.06, 0, 0.1031, 0.6, -0.1)),
	pathSquare: () => polygon([0, 0], [0.25, 0], [0.25, 0.25], [0, 0.25]),
	pathTrapezoid: () => polygon([0, 0], [0.16, 0], [0.205, 0.16], [-0.045, 0.16]),
	pathHeart: () => draw('Z', curve(12, heart)),
	pathOctagon: () => corners(8, undefined, 1 / 16),
	pathSixPointStar: () => corners(6, 0.577),
	pathFootball: () => draw('Z', curve(2, (t) => [t / 4, -0.065 * Math.sin(t * Math.PI)]), curve(2, (t) => [(1 - t) / 4, 0.065 * Math.sin(t * Math.PI)])),
	pathEqualTriangle: () => corners(3),
	pathParallelogram: () => polygon([0, 0], [0.18, 0], [0.25, 0.12], [0.07, 0.12]),
	pathPentagon: () => corners(5),
	pathFourPointStar: () => corners(4, 0.36),
	pathEightPointStar: () => corners(8, 0.72),
	pathTeardrop: () => draw('Z', curve(8, (t) => [0.1 * Math.sin(t * TURN) * Math.sin(t * Math.PI) ** 2, -R * Math.cos(t * TURN)])),
	pathPointyStar: () => draw('Z', ...[0, 1, 2, 3].map((i) => curve(1, (t) => { const a = (i + t) / 4; return [R * Math.sin(a * TURN) ** 3, -R * Math.cos(a * TURN) ** 3]; }))),
	pathCurvedSquare: () => polar(8, (t) => 0.115 / (Math.sin(t * TURN) ** 4 + Math.cos(t * TURN) ** 4) ** 0.25),
	pathCurvedX: () => polar(16, (t) => 0.08 - 0.045 * Math.cos(4 * t * TURN)),
	pathVerticalFigure8: () => draw('Z', curve(8, (t) => [0.06 * Math.sin(2 * t * TURN), -R * Math.cos(t * TURN)])),
	pathCurvyStar: () => polar(20, (t) => 0.095 + 0.03 * Math.cos(5 * t * TURN)),
	pathLoopDeLoop: () => draw('Z', curve(16, (t) => [t / 4 - 0.05 * Math.sin(2 * t * TURN), 0.05 * Math.cos(2 * t * TURN)])),
	pathBuzzsaw: () => draw('Z', ...Array.from({ length: 16 }, (_, i) => around(i % 2 ? 0.085 : R, (i - (i % 2 ? 0.7 : 0)) / 16))),
	pathHorizontalFigure8: () => draw('Z', curve(8, (t) => [R - R * Math.cos(t * TURN), 0.06 * Math.sin(2 * t * TURN)])),
	pathPeanut: () => polar(8, (t) => 0.09 + 0.035 * Math.cos(2 * t * TURN)),
	pathFigure8Four: () => polar(16, (t) => R * Math.cos(2 * t * TURN)),
	pathNeutron: () => draw('Z', curve(24, (t) => { const [a, b] = [around(0.09, t), around(0.035, -5 * t)]; return [a[0] + b[0], a[1] + b[1]]; })),
	pathSwoosh: () => draw('Z', curve(2, (t) => [t / 4, 0.11 * Math.sin(t * Math.PI) - 0.07 * t]), curve(2, (t) => [(1 - t) / 4, 0.045 * Math.sin(t * Math.PI) - 0.07 * (1 - t)])),
	pathBean: () => polar(8, (t) => 0.095 + 0.015 * Math.sin(t * TURN) + 0.02 * Math.cos(2 * t * TURN)),
	pathPlus: () => crossed(0.0417, R),
	pathInvertedTriangle: () => corners(3, undefined, 0.5),
	pathInvertedSquare: () => draw('Z', arc(0, 0, 0.08, 0.25, 0.5), arc(0.25, 0, 0.08, 0.5, 0.75), arc(0.25, 0.25, 0.08, 0.75, 1), arc(0, 0.25, 0.08, 0, 0.25)),
	pathLeft: () => line(-0.25, 0),
	pathTurnRight: () => turning(0.25, 0.25, 'y'),
	pathArcDown: () => bow(true, 0.055),
	pathZigzag: () => draw('E', ...Array.from({ length: 17 }, (_, i): Point => [i / 64, i % 2 ? 0.1 : 0])),
	pathSCurve2: () => open(4, (t) => [t / 4, 0.0625 * Math.sin(t * TURN)]),
	pathSineWave: () => waves(4, () => -0.04),
	pathBounceLeft: () => bounce(-1),
	pathDown: () => line(0, 0.25),
	pathTurnUp: () => turning(0.25, -0.25, 'x'),
	pathArcUp: () => bow(true, -0.055),
	pathHeartbeat: () => draw('E', [0, 0], [0.05, 0], [0.065, -0.02], [0.08, 0], [0.09, 0], [0.1, -0.16], [0.112, 0.04], [0.122, 0], [0.16, 0], [0.18, -0.025], [0.2, 0], [0.25, 0]),
	pathSpiralRight: () => spiral(1),
	pathWave: () => waves(4, () => 0.1),
	pathCurvyLeft: () => curvy(-1),
	pathDiagonalDownRight: () => line(0.25, 0.25),
	pathTurnDown: () => turning(0.25, 0.25, 'x'),
	pathArcLeft: () => bow(false, -0.055),
	pathFunnel: () => open(24, (t) => [R * (1 - t) * Math.sin(t * 4 * TURN), 0.03 - 0.03 * (1 - t) * Math.cos(t * 4 * TURN) + 0.2 * t]),
	pathSpring: () => open(20, (t) => [0.09 * Math.sin(t * 5 * TURN), 0.02 - 0.02 * Math.cos(t * 5 * TURN) + t * 0.2]),
	pathBounceRight: () => bounce(1),
	pathSpiralLeft: () => spiral(-1),
	pathDiagonalUpRight: () => line(0.25, -0.25),
	pathTurnUpRight: () => turning(0.25, -0.25, 'y'),
	pathArcRight: () => bow(false, 0.055),
	pathSCurve1: () => open(4, (t) => [t / 4, -0.0625 * Math.sin(t * TURN)]),
	pathDecayingWave: () => waves(4, (t) => 0.13 * (1 - t)),
	pathCurvyRight: () => curvy(1),
	pathStairsDown: () => draw('E', ...Array.from({ length: 15 }, (_, i): Point => [Math.ceil(i / 2) / 28, Math.floor(i / 2) / 28])),
	pathRight: () => line(0.25, 0),
	pathUp: () => line(0, -0.25),
} as const satisfies Record<string, () => string>;
export type PptMotionPathEffect = keyof typeof PATHS | 'customPath';
export const NAMES = Object.keys(PATHS) as Array<keyof typeof PATHS>;
export const isMotionPath = (name: string): name is PptMotionPathEffect => name === 'customPath' || Object.hasOwn(PATHS, name);
export const motionPathId = (name: PptMotionPathEffect): number => (name === 'customPath' ? 0 : NAMES.indexOf(name) + 1);
export const motionPathName = (id: number): PptMotionPathEffect | undefined => (id === 0 ? 'customPath' : NAMES[id - 1]);
export const presetPath = (name: Exclude<PptMotionPathEffect, 'customPath'>): string => PATHS[name]();

const MAX_PATH = 32000;
const ARGUMENTS: Readonly<Record<string, number>> = { m: 2, l: 2, c: 6, z: 0, e: 0 };
/** A path is a list of M, L and C commands (lower case for relative ones), closed by Z or ended by E. */
export function checkPath(path: string): string {
	const wrong = (): never => refuse("Motion path must look like 'M 0 0 L 0.25 0 E', with the commands M, L, C, Z and E");
	if (typeof path !== 'string' || !path.trim() || path.length > MAX_PATH) wrong();
	const words = path.trim().replace(/([a-z])/gi, ' $1 ').trim().split(/[\s,]+/);
	if (words[0]!.toLowerCase() !== 'm') wrong();
	for (let i = 0; i < words.length; ) {
		const count = ARGUMENTS[words[i]!.toLowerCase()];
		if (count === undefined) wrong();
		i++;
		let numbers = 0;
		while (i < words.length && !/^[a-z]$/i.test(words[i]!)) {
			if (!/^[+-]?(\d+\.?\d*|\.\d+)$/.test(words[i]!) || Math.abs(Number(words[i])) > 100) wrong();
			numbers++;
			i++;
		}
		if (count === 0 ? numbers !== 0 || i !== words.length : !numbers || numbers % count! !== 0) wrong();
	}
	return path.trim();
}
