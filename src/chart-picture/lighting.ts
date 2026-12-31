/**
 * How the lights and materials of DrawingML make surfaces look, and how bevels
 * run. Lights, materials and bevels are those that Microsoft documents in
 * [MS-OI29500]. How they work together was measured in Excel 16.
 *
 * @module chart-picture/lighting
 */

import type { XlsChartBevel, XlsChartEffects } from '../legacy-excel-chart-effects.js';

/** Colour of a light (one number for shades of grey), where it shines to, what it does (both when left out) and whether it reaches round the surface. */
type Ray = readonly [color: number | Rgb, to: Rgb, does?: 'both' | 'angled' | 'shine', wraps?: boolean];
type Rig = readonly [around: number, ...rays: readonly Ray[]];
/** Light from all sides and the single lights, from section 2.1.1274 of [MS-OI29500]. */
const RIGS: Readonly<Record<string, Rig>> = {
	threePt: [0, [1.141, [-0.6515, -0.2693, -0.7093]], [0.5, [0.8482, 0.2469, -0.4686]], [1, [0.5634, -0.2812, 0.7769]]],
	balanced: [0.13, [1.05, [0.5263, -0.4092, -0.7453]], [1, [-0.9386, 0.3426, -0.041]], [0.5, [0.0934, 0.763, 0.6396]]],
	soft: [0.3, [0.8, [-0.6897, 0.2484, -0.6802], 'both', true]],
	harsh: [0.28, [0.88, [0.6689, -0.6755, -0.3104]], [0.88, [-0.592, -0.7371, -0.326]]],
	flood: [0.13, [1.1, [0.5685, -0.7651, -0.3022]], [1.1, [-0.2366, -0.9595, -0.1531]], [0.55, [-0.8982, 0.1386, -0.4171]]],
	contrasting: [1, [1, [0, -1, 0], 'shine'], [1, [0, 1, 0], 'shine']],
	morning: [0, [[0.669, 0.648, 0.596], [0.6574, -0.7316, -0.1806]], [[0.459, 0.454, 0.385], [-0.2781, -0.4509, -0.8482], 'angled'], [[0.9, 0.86, 0.83], [0.672, -0.6185, -0.4073], 'angled'], [[0.911, 0.846, 0.728], [-0.1825, 0.968, 0.1722]]],
	sunrise: [0, [[0.667, 0.63, 0.527], [0.6574, -0.7316, -0.1806]], [[0.459, 0.459, 0.371], [-0.2781, -0.4509, -0.8482], 'angled'], [[0.826, 0.712, 0.638], [0.672, -0.6185, -0.4073], 'angled'], [[1.511, 1.319, 0.994], [-0.1825, 0.968, 0.1722], 'angled']],
	sunset: [0, [[0.672, 0.169, 0.169], [0.6574, -0.7316, -0.1806]], [[0.459, 0.448, 0.327], [0.0922, -0.3551, -0.9303], 'angled'], [[0.775, 0.612, 0.502], [0.672, -0.6185, -0.4073], 'angled'], [[0.761, 0.69, 0.397], [-0.424, 0.8891, 0.1722], 'angled']],
	chilly: [0.11, [[0.31, 0.32, 0.32], [0.6574, -0.7316, -0.1806]], [0.45, [-0.3539, -0.1505, -0.9231], 'angled'], [[1.03, 1.02, 1.15], [0.672, -0.6185, -0.4073], 'angled'], [[0.41, 0.45, 0.48], [-0.5781, 0.7976, 0.1722]]],
	freezing: [0, [[0.53, 0.567, 0.661], [0.6574, -0.7316, -0.1806]], [[0.37, 0.461, 0.461], [-0.2781, -0.4509, -0.8482], 'angled'], [[0.649, 0.638, 0.904], [0.672, -0.6185, -0.4073], 'angled'], [[0.971, 1.19, 1.363], [-0.1825, 0.968, 0.1722]]],
	flat: [1, [0.821, [-0.9546, -0.1619, -0.2502], 'shine'], [[2.072, 2.54, 2.91], [0.0009, 0.8605, 0.5095], 'shine'], [3.843, [0.6574, -0.7316, -0.1806], 'shine']],
	twoPt: [0.25, [0.84, [0.5266, -0.4089, -0.7454]], [0.3, [-0.8983, 0.2365, -0.3704]]],
	glow: [1, [1, [0, -1, 0]], [0.7, [0, 1, 0]]],
	brightRoom: [1.5, [1, [0, -1, 0], 'angled'], [1, [0.8227, -0.1882, -0.5364], 'shine'], [-0.5, [0, 0, -1], 'angled'], [0.5, [0, 1, 0], 'angled']],
};
/** The four directions of the main light and of the second light of the older presets (section 2.1.1324), whose names end with these numbers. */
const OLDER_WAYS: readonly (readonly [main: Rgb, second: Rgb])[] = [
	[[0, 0, -0.2], [0, 0, -0.2]],
	[[-1, -1, -0.2], [0, 1, -0.2]],
	[[0, -1, -0.2], [0, 1, -0.2]],
	[[1, -1, -0.2], [0, 1, -0.2]],
];
/** Light from all sides, colours of the main and the second light, and whether the second one reaches round the surface. */
const OLDER: Readonly<Record<string, readonly [around: number, main: number, second: number, wraps: boolean]>> = {
	legacyFlat: [0.305, 0.58, 0.58, true],
	legacyNormal: [0.153, 0.671, 0.366, true],
	legacyHarsh: [0.061, 0.793, 0.214, false],
};
/** What a material does with the colour of a shape and with light, from section 2.1.1334 of [MS-OI29500]. */
interface Material {
	/** Colour of highlights. */
	shine?: number | ((part: number) => number);
	/** Colour under light, the one of the shape when left out. */
	base?: (part: number) => number;
	/** The shape shows its colour under every light. */
	glows?: boolean;
	/** The higher, the smaller the highlights. */
	power?: number;
	/** Highlights are where the surface is turned halfway between light and viewer. */
	halfway?: boolean;
	/** Towards the edges the surface turns white (above zero) or black (below zero). The higher, the nearer to the edge. */
	edge?: number;
	/** Towards the edges the surface turns opaque (above zero) or clear (below zero). */
	veil?: number;
	/** Opacity from the one of the fill. */
	opacity?: (fill: number) => number;
}
const MATERIALS: Readonly<Record<string, Material>> = {
	legacyMatte: {},
	legacyPlastic: { shine: 1, power: 32, halfway: true },
	legacyMetal: { shine: (part) => part, base: (part) => (part * 2) / 3, power: 32, halfway: true, opacity: (fill) => (fill * 2 + 1) / 3 },
	matte: {},
	plastic: { shine: 0.6, power: 12 },
	metal: { shine: (part) => 1.4 - 0.4 * (part * 0.8 + 0.2), power: 12, edge: 4 },
	warmMatte: { shine: 0.3, power: 8 },
	translucentPowder: { shine: 0.3, power: 10, halfway: true, edge: 2, veil: -1, opacity: () => 0.7 },
	powder: { shine: 0.3, base: (part) => (part + 1) / 2, power: 10, halfway: true, edge: 2, opacity: (fill) => (fill + 1) / 2 },
	dkEdge: { shine: 1, power: 35, edge: -2 },
	softEdge: { shine: 1, power: 35, edge: 4, veil: -10 },
	clear: { shine: 0.6, power: 20, edge: -8, veil: 1, opacity: () => 0.1 },
	flat: { shine: 0.8, glows: true, power: 50, edge: -4 },
	softmetal: { shine: (part) => (part + 1) / 2, power: 8 },
};
/**
 * How high bevels are at a distance from the edge, both as parts of their size,
 * from section 2.1.1316 of [MS-OI29500]: points of lines and curves that start
 * at the edge. Two numbers are a line, four and six are curves.
 */
const BEVELS: Readonly<Record<string, readonly (readonly number[])[]>> = {
	angle: [[1, 1]],
	artDeco: [[0, 0.184095, 0.149238, 0.333333, 0.333333, 0.333333], [0.333333, 0.701523, 0.63181, 1, 1, 1]],
	circle: [[0, 0.55627, 0.44373, 1, 1, 1]],
	convex: [[0, 0.07082, 0.0297458, 0.1, 0.101416, 0.1], [0.501416, 0.1, 0.9, 0.7, 0.901416, 0.899999], [0.9, 0.97167, 0.93343, 1, 1, 1]],
	coolSlant: [[0, 0.138122, 0, 0.2, 0.271356, 0.775535], [0.377654, 1, 0.519455, 1, 0.583589, 1]],
	cross: [[0, 0.05563, 0.04437, 0.1, 0.1, 0.1], [0.4, 0.1], [0.45563, 0.1, 0.5, 0.14437, 0.5, 0.2], [0.5, 0.9], [0.5, 0.95563, 0.54437, 1, 0.6, 1]],
	divot: [[0, 0.236604, 0.119276, 0.607024, 0.263046, 0.760235], [0.361098, 0.864726, 0.457934, 0.909567, 0.537806, 0.925082], [0.559245, 0.929246, 0.567625, 0.89793, 0.542066, 0.845567], [0.484073, 0.726757, 0.477103, 0.393693, 0.551651, 0.393693], [0.899894, 0.393693], [0.99148, 0.393693, 0.958466, 0.746659, 0.907348, 0.779629], [0.879394, 0.797658], [0.845545, 0.819489, 0.848775, 0.954172, 0.874334, 0.971627], [0.915883, 1, 1, 1]],
	hardEdge: [[0, 0.092437, 0.042353, 0.305322], [0.170124, 0.947558], [0.177203, 0.983142, 0.2, 1, 0.268235, 0.998599], [0.614118, 0.998599], [0.647059, 0.998599, 0.656471, 0.987395, 0.663529, 0.969188], [0.687006, 0.908633, 0.802353, 0.822129, 1, 0.822129]],
	relaxedInset: [[0, 0.367, 0.124605, 0.82, 0.507899, 1], [0.724115, 0.737, 0.790455, 0.64, 1, 0.64]],
	riblet: [[0, 0.238519, 0.132047, 0.500741, 0.357567, 0.731852], [0.513167, 0.891311, 0.563798, 0.912593, 0.735905, 0.912593], [0.873887, 0.912593], [0.956973, 0.912593, 0.878338, 1, 1, 1]],
	slope: [[0, 0.125, 0.025, 0.25], [0.125, 0.75], [0.175, 1, 0.25, 1, 0.375, 1], [0.5, 1], [0.625, 1, 0.7, 1, 0.75, 0.75], [0.875, 0.125], [0.9, 0.01, 0.98, 0.01, 1, 0.01]],
	softRound: [[0, 0.4775, 0.0968736, 1, 0.156301, 1], [0.264179, 1, 0.376919, 0.33333, 1, 0.33333]],
};
export type Rgb = readonly [red: number, green: number, blue: number];
/** Colour and opacity (parts from 0 to 1) of a surface whose normal points to the right, up and towards the viewer. The opacity of the fill is 1 when left out. */
export type Surface = (color: Rgb, right: number, up: number, towards: number, opacity?: number) => readonly [...Rgb, opacity: number];

interface Light {
	/** Where the light comes from. */
	from: Rgb;
	/** Halfway between the light and the viewer. */
	half: Rgb;
	color: Rgb;
	angled: boolean;
	shine: boolean;
	wraps: boolean;
}
const own = <T>(table: Readonly<Record<string, T>>, key: string | undefined, fallback: string): T => (key !== undefined && Object.hasOwn(table, key) ? table[key]! : table[fallback]!);
const unit = ([x, y, z]: Rgb): Rgb => {
	const length = Math.hypot(x, y, z) || 1;
	return [x / length, y / length, z / length];
};
const dot = (a: Rgb, x: number, y: number, z: number): number => a[0] * x + a[1] * y + a[2] * z;
function rigOf(name: string | undefined): Rig {
	const older = name?.startsWith('legacy') ? own(OLDER, name.slice(0, -1), '') : undefined;
	const ways = older && OLDER_WAYS[Number(name!.slice(-1)) - 1];
	if (older && ways) return [older[0], [older[1], ways[0]], [older[2], ways[1], 'angled', older[3]]];
	return own(RIGS, name, 'threePt');
}
/** `turn` is in degrees clockwise. */
function lightsOf([around, ...rays]: Rig, turn: number): { around: number; lights: Light[] } {
	const [sin, cos] = [Math.sin((turn * Math.PI) / 180), Math.cos((turn * Math.PI) / 180)];
	return {
		around,
		lights: rays.map(([color, to, does = 'both', wraps = false]) => {
			// The directions are given for a scene that is turned by a quarter.
			const [right, up] = [to[1], -to[0]];
			const from = unit([right * cos + up * sin, up * cos - right * sin, -to[2]]);
			return { from, half: unit([from[0], from[1], from[2] + 1]), color: typeof color === 'number' ? [color, color, color] : color, angled: does !== 'shine', shine: does !== 'angled', wraps };
		}),
	};
}
type Look = Pick<XlsChartEffects, 'material' | 'light' | 'lightTurn'>;
/** Look of a surface under the lights and with the material of an element, those of a new bevel when left out. */
export const surfaceOf = ({ material, light, lightTurn = 0 }: Look): Surface => surfaceUnder(lightsOf(rigOf(light), lightTurn), material);
/** Light from all sides and the one lamp that Excel puts over every 3-D chart, whatever lights the file names. */
const LAMP = { around: 0.39, color: 0.75 };
/** Look of the surfaces of a 3-D chart whose lamp shines from a direction: to the right, up and towards the viewer. */
export function bodySurface(material: string | undefined, lamp: Rgb): Surface {
	const from = unit(lamp);
	return surfaceUnder({ around: LAMP.around, lights: [{ from, half: unit([from[0], from[1], from[2] + 1]), color: [LAMP.color, LAMP.color, LAMP.color], angled: true, shine: true, wraps: false }] }, material);
}
function surfaceUnder({ around, lights }: ReturnType<typeof lightsOf>, material: string | undefined): Surface {
	const { shine = 0, base = (part: number) => part, glows, power = 0, halfway, edge = 0, veil = 0, opacity: through = (fill: number) => fill } = own(MATERIALS, material, 'warmMatte');
	return (color, x, y, z, opacity = 1) => {
		const angled: [number, number, number] = [around, around, around];
		const shines: [number, number, number] = [0, 0, 0];
		for (const light of lights) {
			const { from, color: tint } = light;
			const by = dot(from, x, y, z);
			const lit = light.angled ? Math.max(0, light.wraps ? by / 2 + 0.5 : by) : 0;
			const spot = light.shine && shine ? Math.max(0, halfway ? dot(light.half, x, y, z) : 2 * by * z - from[2]) ** power : 0;
			for (let i = 0; i < 3; i++) {
				angled[i]! += tint[i]! * lit;
				shines[i]! += tint[i]! * spot;
			}
		}
		const [rim, blur] = [(1 - z) ** Math.abs(edge), (1 - z) ** Math.abs(veil)];
		const plain = through(opacity);
		const seen = Math.max(0, Math.min(1, veil ? plain * (1 - blur) + (veil > 0 ? blur : 0) : plain));
		const part = (i: 0 | 1 | 2): number => {
			const own = color[i];
			const lit = glows ? own : base(own) * angled[i];
			const body = Math.max(0, Math.min(1, edge ? lit * (1 - rim) + (edge > 0 ? rim : 0) : lit));
			// Highlights stay as bright as they are where one can see through.
			return seen > 0 ? Math.min(1, body + ((typeof shine === 'number' ? shine : shine(own)) * shines[i]) / seen) : 0;
		};
		return [part(0), part(1), part(2), seen];
	};
}
/** Whether one can see through parts of surfaces of a material. */
export const clears = (material: string | undefined): boolean => own(MATERIALS, material, 'warmMatte').veil !== undefined;
/** Colours and opacity of a flat shape that faces the viewer and whose fill has an opacity. */
export function flatLook(effects: Look, opacity = 1): { color: (color: Rgb) => Rgb; opacity: number } {
	const surface = surfaceOf(effects);
	const seen = (color: Rgb) => surface(color, 0, 0, 1, opacity);
	return {
		color: (color) => {
			const [red, green, blue] = seen(color);
			return [red, green, blue];
		},
		opacity: seen([0, 0, 0])[3],
	};
}
/** Parts of the width of a bevel in which its tilt is taken as constant. */
const STEPS = 240;
const slopes = new Map<string, Float64Array>();
/** Tangents of the tilt of a bevel as high as it is wide, from the outer to the inner edge. */
function slopesOf(type: string): Float64Array {
	const known = slopes.get(type);
	if (known) return known;
	const heights = new Float64Array(STEPS + 1);
	let [x, y] = [0, 0];
	const line = (toX: number, toY: number): void => {
		// Where a bevel hangs over, its highest part is seen.
		if (toX !== x)
			for (let i = Math.ceil(Math.min(x, toX) * STEPS); i <= Math.min(STEPS, Math.max(x, toX) * STEPS); i++) heights[i] = Math.max(heights[i]!, y + ((toY - y) * (i / STEPS - x)) / (toX - x));
		[x, y] = [toX, toY];
	};
	for (const part of own(BEVELS, type, 'circle')) {
		if (part.length === 2) {
			line(part[0]!, part[1]!);
			continue;
		}
		const points = [x, y, ...part];
		for (let i = 1; i <= 64; i++) {
			const at = [...points];
			for (let count = at.length; count > 2; count -= 2) for (let k = 0; k < count - 2; k++) at[k]! += ((at[k + 2]! - at[k]!) * i) / 64;
			line(at[0]!, at[1]!);
		}
	}
	// Bevels that are narrower than the others end in a flat part.
	for (let i = Math.ceil(x * STEPS); i <= STEPS; i++) heights[i] = y;
	const tilts = Float64Array.from({ length: STEPS }, (_, i) => (heights[i + 1]! - heights[i]!) * STEPS);
	slopes.set(type, tilts);
	return tilts;
}
/** Tangent of the tilt at a distance from the edge; positive where the surface falls towards the edge. */
export function reliefOf({ type, width, height }: XlsChartBevel): (distance: number) => number {
	const tilts = slopesOf(Object.hasOwn(BEVELS, type) ? type : 'circle');
	const across = Math.max(0.01, width);
	return (distance) => (distance >= across ? 0 : (tilts[Math.max(0, Math.floor((distance / across) * STEPS))]! * height) / across);
}
