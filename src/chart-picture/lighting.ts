/**
 * How the lights and materials of DrawingML make surfaces look, and how bevels
 * run. Fitted to domes and rings that Excel 16 drew with every light, every
 * material and every bevel.
 *
 * @module chart-picture/lighting
 */

import type { XlsChartBevel, XlsChartEffects } from '../legacy-excel-chart-effects.js';

/** Light from all sides (red, green, blue), then for each light its tilt, its direction (degrees) and its colour; all but the angles in hundredths. */
const RIGS: Readonly<Record<string, readonly number[]>> = {
	legacyFlat1: [57, 57, 55, 1, 30, 85, 86, 88],
	legacyFlat2: [43, 45, 43, 103, 30, 18, 18, 17, 34, 1, 23, 20, 21, 100, 317, 17, 17, 17, 82, 130, 58, 55, 60],
	legacyFlat3: [71, 72, 71, 81, 180, 21, 21, 21, 104, 0, 10, 9, 8],
	legacyFlat4: [46, 44, 46, 101, 42, 17, 18, 17, 104, 328, 17, 17, 17, 34, 358, 20, 22, 19, 83, 230, 55, 58, 57],
	legacyNormal1: [35, 35, 35, 1, 246, 85, 85, 84],
	legacyNormal2: [30, 30, 30, 80, 130, 61, 63, 61, 72, 353, 17, 17, 16],
	legacyNormal3: [38, 38, 38, 75, 180, 45, 45, 45, 95, 0, 11, 10, 9],
	legacyNormal4: [30, 30, 30, 72, 8, 17, 17, 16, 80, 230, 61, 63, 61],
	legacyHarsh1: [8, 7, 8, 1, 232, 100, 100, 98],
	legacyHarsh2: [6, 6, 6, 84, 357, 18, 18, 17, 80, 134, 78, 78, 78],
	legacyHarsh3: [9, 8, 9, 79, 180, 77, 75, 77, 80, 0, 14, 15, 13],
	legacyHarsh4: [7, 6, 7, 80, 1, 17, 18, 15, 82, 226, 80, 78, 81],
	threePt: [0, 4, 0, 47, 113, 113, 0, 112, 138, 242, 112, 96, 115, 45, 113, 0, 109, 0, 62, 285, 52, 48, 52],
	balanced: [7, 7, 7, 128, 353, 63, 63, 65, 88, 70, 108, 108, 109, 40, 232, 109, 109, 108],
	soft: [62, 62, 61, 68, 68, 7, 8, 7, 39, 70, 42, 42, 42],
	harsh: [27, 29, 27, 71, 141, 90, 85, 90, 72, 225, 90, 85, 90],
	flood: [12, 12, 12, 71, 215, 108, 108, 108, 67, 80, 52, 52, 52, 80, 166, 108, 109, 110],
	contrasting: [98, 97, 98, 90, 180, 9, 9, 9, 90, 0, 9, 8, 9],
	morning: [7, 6, 6, 74, 223, 141, 136, 129, 31, 179, 43, 42, 34, 98, 13, 95, 90, 80],
	sunrise: [2, 1, 0, 43, 153, 41, 41, 33, 96, 12, 134, 117, 88, 71, 227, 147, 131, 116],
	sunset: [9, 9, 7, 73, 223, 132, 58, 53, 97, 29, 62, 53, 29, 35, 218, 40, 44, 32],
	chilly: [8, 8, 8, 28, 184, 54, 54, 54, 98, 38, 70, 76, 83, 69, 227, 111, 111, 123],
	freezing: [12, 9, 16, 74, 221, 107, 113, 143, 29, 159, 24, 35, 28, 100, 11, 94, 128, 141],
	flat: [91, 90, 90, 74, 97, 8, 9, 8, 124, 345, 15, 19, 21, 124, 13, 15, 20, 22, 81, 222, 29, 28, 31],
	twoPt: [23, 23, 23, 69, 76, 28, 28, 29, 40, 232, 83, 83, 83],
	glow: [97, 97, 97, 87, 0, 71, 71, 71, 87, 180, 101, 102, 103],
	brightRoom: [63, 65, 62, 73, 318, 86, 79, 86, 87, 185, 154, 152, 154, 92, 66, 79, 76, 81],
};
/**
 * Shares of light from all sides, of light by angle and of highlights; sharpness
 * of these, and how far they take the colour of the surface; what fades and what
 * darkens towards the edges, and white mixed in. In hundredths.
 */
const MATERIALS: Readonly<Record<string, readonly number[]>> = {
	legacyMatte: [49, 100, 0, 226, 100, 0, 13, 0],
	legacyPlastic: [58, 99, 81, 327, 0, 0, 12, 0],
	legacyMetal: [34, 67, 84, 328, 100, 1, 16, 0],
	matte: [49, 100, 0, 226, 100, 0, 13, 0],
	plastic: [33, 101, 53, 367, 0, 8, 1, 0],
	metal: [45, 96, 94, 351, 0, 62, 0, 0],
	warmMatte: [27, 103, 27, 340, 0, 7, 10, 0],
	translucentPowder: [78, 100, 85, 279, 61, 218, 0, 48],
	powder: [0, 86, 59, 169, 0, 105, 32, 27],
	dkEdge: [41, 98, 70, 437, 0, 0, 75, 0],
	softEdge: [43, 99, 67, 439, 0, 45, 0, 0],
	clear: [2, 126, 72, 217, 0, 0, 79, 63],
	flat: [260, 93, 158, 489, 84, 32, 0, 4],
	softmetal: [69, 96, 95, 321, 56, 21, 0, 0],
};
/**
 * Lights from all sides leave the colour of solid materials as it is. The shares
 * above were fitted with lights that hardly have any of it, so that they are too
 * low for these. Measured on SmartArt that PowerPoint 16 drew.
 */
const EVEN: ReadonlySet<string> = new Set(['contrasting', 'flat']);
const SOLID: ReadonlySet<string> = new Set(['matte', 'plastic', 'metal', 'warmMatte', 'clear']);
/** Materials under lights that the values above do not agree with, measured in the same way. */
const PAIRS: Readonly<Record<string, readonly number[]>> = { 'chilly translucentPowder': [78, 100, 0, 279, 61, 218, 0, 30] };
/** Shares of a material under a light. */
function sharesOf(material: string | undefined, light: string | undefined): readonly number[] {
	const known = PAIRS[`${light} ${material}`] ?? own(MATERIALS, material, 'warmMatte');
	return EVEN.has(light ?? '') && SOLID.has(material ?? 'warmMatte') ? [101, ...known.slice(1)] : known;
}
/** Tilt of the surface in degrees from the outer to the inner edge of a bevel as high as it is wide. */
const BEVELS: Readonly<Record<string, readonly number[]>> = {
	relaxedInset: [81, 72, 66, 60, 57, 51, 48, 42, 39, 36, 30, 27, -51, -48, -48, -48, -45, -42, -36, -30, -21, -12, -6, -3],
	circle: [78, 69, 63, 57, 54, 48, 45, 42, 39, 36, 33, 30, 27, 24, 21, 18, 15, 15, 12, 9, 6, 6, 3, 0],
	slope: [78, 75, 75, 72, 57, 36, 15, 6, 3, 0, 0, 0, -3, -6, -18, -36, -57, -72, -75, -75, -75, -54, -27, -6],
	cross: [60, 24, 0, 0, 0, 0, 0, 0, 0, 0, 18, 48, 57, 21, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
	angle: [45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45, 45],
	softRound: [84, 78, 72, 42, -42, -57, -57, -57, -54, -51, -48, -45, -42, -36, -33, -30, -24, -21, -15, -12, -9, -6, -3, 0],
	convex: [60, 18, 0, 6, 9, 15, 21, 24, 27, 30, 33, 39, 42, 42, 45, 48, 51, 51, 54, 60, 66, 75, 33, 6],
	coolSlant: [75, 66, 66, 63, 63, 63, 63, 54, 48, 39, 27, 18, 9, 3, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
	divot: [78, 72, 66, 63, 57, 51, 45, 39, 36, 30, 24, 18, 12, 6, 0, 0, 0, 0, 0, 0, 24, 27, 9, 3],
	riblet: [78, 66, 60, 57, 54, 51, 48, 48, 45, 45, 42, 36, 30, 21, 12, 6, 3, 0, 0, 0, 0, 15, 45, 9],
	hardEdge: [78, 75, 75, 75, 57, 9, 0, 0, 0, 0, 0, 0, 0, 0, 0, -39, -45, -33, -24, -18, -12, -9, -6, 0],
	artDeco: [69, 54, 42, 33, 24, 18, 9, 3, 75, 63, 57, 51, 45, 39, 36, 30, 27, 24, 18, 15, 12, 9, 3, 0],
};
export type Rgb = readonly [red: number, green: number, blue: number];
/** Colour (parts from 0 to 1) of a surface whose normal points to the right, up and towards the viewer. */
export type Surface = (color: Rgb, right: number, up: number, towards: number) => Rgb;

interface Light {
	to: Rgb;
	/** Halfway between the light and the viewer. */
	half: Rgb;
	color: Rgb;
}
const own = <T>(table: Readonly<Record<string, T>>, key: string | undefined, fallback: string): T => (key !== undefined && Object.hasOwn(table, key) ? table[key]! : table[fallback]!);
function lightsOf(rig: readonly number[]): { around: Rgb; lights: Light[] } {
	const color = (at: number): Rgb => [rig[at]! / 100, rig[at + 1]! / 100, rig[at + 2]! / 100];
	const lights: Light[] = [];
	for (let at = 3; at + 4 < rig.length; at += 5) {
		const [tilt, turn] = [(rig[at]! * Math.PI) / 180, (rig[at + 1]! * Math.PI) / 180];
		const to: Rgb = [Math.sin(tilt) * Math.cos(turn), Math.sin(tilt) * Math.sin(turn), Math.cos(tilt)];
		const length = Math.hypot(to[0], to[1], to[2] + 1) || 1;
		lights.push({ to, half: [to[0] / length, to[1] / length, (to[2] + 1) / length], color: color(at + 2) });
	}
	return { around: color(0), lights };
}
/** Look of a surface under the lights and with the material of an element, those of a new bevel when left out. */
export function surfaceOf({ material, light }: Pick<XlsChartEffects, 'material' | 'light'>): Surface {
	const { around, lights } = lightsOf(own(RIGS, light, 'threePt'));
	const [all, angled, shine, sharpness, tint, fading, rim, white] = sharesOf(material, light).map((value) => value / 100) as [number, number, number, number, number, number, number, number];
	const power = Math.exp(sharpness);
	const dot = (a: Rgb, x: number, y: number, z: number): number => Math.max(0, a[0] * x + a[1] * y + a[2] * z);
	return (color, x, y, z) => {
		const edge = (1 - z) ** 2;
		const seen = lights.map(({ to, half }) => {
			const by = dot(to, x, y, z);
			return [by, by > 0 && shine ? dot(half, x, y, z) ** power : 0] as const;
		});
		return [0, 1, 2].map((i) => {
			const base = color[i]!;
			let value = base * around[i]! * all;
			lights.forEach((entry, n) => {
				const [by, spot] = seen[n]!;
				value += entry.color[i]! * (by * base * angled + spot * shine * (1 - tint + tint * base));
			});
			const share = Math.max(0, 1 - fading * edge);
			return Math.max(0, Math.min(1, (1 - (1 - white) * (1 - Math.min(1, value))) * (1 - rim * edge) * share + 1 - share));
		}) as unknown as Rgb;
	};
}
/** Materials one can see through: brightness and opacity of a flat shape. */
const VEILS: Readonly<Record<string, readonly [by: number, opacity: number]>> = { translucentPowder: [1.46, 0.51], powder: [1.23, 0.79], clear: [1.2, 0.11] };
/** Colour and opacity of a flat shape that faces the viewer. */
export function flatLook(effects: Pick<XlsChartEffects, 'material' | 'light'>): { color: (color: Rgb) => Rgb; opacity: number } {
	const { material } = effects;
	const veil = material !== undefined && Object.hasOwn(VEILS, material) ? VEILS[material] : undefined;
	if (veil) return { color: (color) => color.map((part) => Math.min(1, part * veil[0])) as unknown as Rgb, opacity: veil[1] };
	const surface = surfaceOf(effects);
	return { color: (color) => surface(color, 0, 0, 1), opacity: 1 };
}
/** Tangent of the tilt at a distance from the edge; positive where the surface falls towards the edge. */
export function reliefOf({ type, width, height }: XlsChartBevel): (distance: number) => number {
	const tilts = own(BEVELS, type, 'circle');
	const steep = height / Math.max(0.01, width);
	return (distance) => {
		const at = (distance / Math.max(0.01, width)) * tilts.length - 0.5;
		if (at >= tilts.length - 0.5) return 0;
		const from = Math.max(0, Math.floor(at));
		const [a, b] = [tilts[from]!, tilts[from + 1] ?? 0];
		const tilt = a + (b - a) * Math.max(0, at - from);
		return Math.tan((tilt * Math.PI) / 180) * steep;
	};
}
