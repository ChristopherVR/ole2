/**
 * The icons of icon sets in conditional formats, drawn here from plain shapes. They say the same as
 * those of Excel, without being copies of them.
 *
 * @module object-picture/condition-icons
 */
import type { EmfCanvas, Point, Stroke } from '../chart-picture/emf-canvas.js';
import type { ShownIcon } from '../legacy-excel-condition-icons.js';
import type { XlsIconSet } from '../legacy-excel-workbook-types.js';

const GREEN = '4CA46C';
const AMBER = 'EDB23C';
const RED = 'D8453B';
const GRAY = '7D8288';
const BLUE = '3C74B8';
const BLACK = '43474C';
const LIGHT = 'BDC2C7';
const PINK = 'F0A9A0';
const WHITE = 'FFFFFF';
const SIGNALS = [RED, AMBER, GREEN];
/** Directions of arrows in degrees, from down to up. */
const TURNS = { 3: [90, 0, -90], 4: [90, 45, -45, -90], 5: [90, 45, 0, -45, -90] } as const;
/** An arrow to the right, in a square from -1 to 1. */
const ARROW: readonly Point[] = [[-0.85, -0.27], [0, -0.27], [0, -0.8], [0.9, 0], [0, 0.8], [0, 0.27], [-0.85, 0.27]];
const CHECK: readonly Point[] = [[-0.8, 0.05], [-0.25, 0.65], [0.8, -0.6]];

type Sign = (canvas: EmfCanvas, icon: number, at: (x: number, y: number) => Point, unit: number) => void;
const edge = (rgb: string, unit: number): Stroke => ({ rgb: rgb.replace(/../g, (part) => Math.round(Number.parseInt(part, 16) * 0.72).toString(16).padStart(2, '0')).toUpperCase(), width: unit * 0.1 });

const arrows = (colors: readonly string[]): Sign => (canvas, icon, at, unit) => {
	const turn = (TURNS[colors.length as 3 | 4 | 5][icon]! * Math.PI) / 180;
	const [sin, cos] = [Math.sin(turn), Math.cos(turn)];
	canvas.polygon(ARROW.map(([x, y]) => at(x * cos - y * sin, x * sin + y * cos)), colors[icon]!, edge(colors[icon]!, unit));
};
const disc = (canvas: EmfCanvas, [x, y]: Point, radius: number, rgb: string, stroke?: Stroke): void => canvas.ellipse(x, y, radius, radius, rgb, stroke);
const discs = (colors: readonly string[]): Sign => (canvas, icon, at, unit) => disc(canvas, at(0, 0), unit * 0.86, colors[icon]!, edge(colors[icon]!, unit));
/** A cross, an exclamation mark and a check mark. */
const mark = (size: number, colors: readonly string[]): Sign => (canvas, icon, at, unit) => {
	const stroke = { rgb: colors[icon]!, width: unit * size * 0.42 };
	const line = (points: readonly Point[]): void => canvas.polyline(points.map(([x, y]) => at(x * size, y * size)), stroke);
	if (icon === 0) {
		line([[-0.65, -0.65], [0.65, 0.65]]);
		line([[-0.65, 0.65], [0.65, -0.65]]);
	} else if (icon === 2) line(CHECK);
	else {
		canvas.polygon([at(-0.2 * size, -0.95 * size), at(0.2 * size, -0.95 * size), at(0.14 * size, 0.3 * size), at(-0.14 * size, 0.3 * size)], colors[icon]!);
		disc(canvas, at(0, 0.7 * size), unit * size * 0.22, colors[icon]!);
	}
};
const ratings = (count: number, from: number): Sign => (canvas, icon, at, unit) => {
	const step = 1.8 / count;
	for (let i = 0; i < count; i++) {
		const [x, y] = at(-0.9 + i * step, 0.85 - (1.7 * (i + 1.4)) / (count + 0.4));
		const rgb = i < icon + from ? BLUE : LIGHT;
		canvas.rect(x, y, unit * step * 0.8, at(0, 0.85)[1] - y, rgb, edge(rgb, unit * 0.7));
	}
};

const SIGNS: Readonly<Record<XlsIconSet, Sign>> = {
	'3Arrows': arrows(SIGNALS),
	'3ArrowsGray': arrows([GRAY, GRAY, GRAY]),
	'4Arrows': arrows([RED, AMBER, AMBER, GREEN]),
	'4ArrowsGray': arrows([GRAY, GRAY, GRAY, GRAY]),
	'5Arrows': arrows([RED, AMBER, AMBER, AMBER, GREEN]),
	'5ArrowsGray': arrows([GRAY, GRAY, GRAY, GRAY, GRAY]),
	'3Flags': (canvas, icon, at, unit) => {
		canvas.polygon([at(-0.55, -0.85), at(0.8, -0.35), at(-0.55, 0.15)], SIGNALS[icon]!, edge(SIGNALS[icon]!, unit));
		canvas.polyline([at(-0.65, -0.9), at(-0.65, 0.9)], { rgb: GRAY, width: unit * 0.2 });
	},
	'3TrafficLights1': discs(SIGNALS),
	'3TrafficLights2': (canvas, icon, at, unit) => {
		canvas.rect(...at(-0.9, -0.9), unit * 1.8, unit * 1.8, BLACK);
		disc(canvas, at(0, 0), unit * 0.62, SIGNALS[icon]!);
	},
	'3Signs': (canvas, icon, at, unit) => {
		const shape = [[at(0, -0.92), at(0.92, 0), at(0, 0.92), at(-0.92, 0)], [at(0, -0.85), at(0.95, 0.8), at(-0.95, 0.8)]][icon];
		if (shape) canvas.polygon(shape, SIGNALS[icon]!, edge(SIGNALS[icon]!, unit));
		else discs(SIGNALS)(canvas, icon, at, unit);
	},
	'3Symbols': (canvas, icon, at, unit) => {
		discs(SIGNALS)(canvas, icon, at, unit);
		mark(0.55, [WHITE, WHITE, WHITE])(canvas, icon, at, unit);
	},
	'3Symbols2': mark(0.95, SIGNALS),
	'4RedToBlack': discs([BLACK, LIGHT, PINK, RED]),
	'4TrafficLights': discs([BLACK, ...SIGNALS]),
	'4Rating': ratings(4, 1),
	'5Rating': ratings(4, 0),
	'5Quarters': (canvas, icon, at, unit) => {
		disc(canvas, at(0, 0), unit * 0.86, icon === 4 ? BLACK : WHITE);
		if (icon > 0 && icon < 4) {
			// Filled clockwise from the top.
			const steps = icon * 8;
			canvas.polygon([at(0, 0), ...Array.from({ length: steps + 1 }, (_, i) => at(0.86 * Math.sin((i * Math.PI) / 16), -0.86 * Math.cos((i * Math.PI) / 16)))], BLACK);
		}
		canvas.ellipse(...at(0, 0), unit * 0.86, unit * 0.86, undefined, { rgb: BLACK, width: unit * 0.1 });
	},
};

/** Draw an icon in a square of `size` points. */
export function drawConditionIcon(canvas: EmfCanvas, { icons, icon }: ShownIcon, x: number, y: number, size: number): void {
	const unit = size / 2;
	SIGNS[icons](canvas, icon, (dx, dy) => [x + unit + dx * unit, y + unit + dy * unit], unit);
}
