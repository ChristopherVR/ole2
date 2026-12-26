/**
 * Connection sites of the preset shapes, measured in PowerPoint 16: where a
 * connector meets the shape, as fractions of its unrotated frame, for every
 * site number that a connector rule can store ([MS-ODRAW] 2.2.36).
 *
 * @module ppt/edit/connection-sites
 */

import type { PptNode } from './record-node.js';
import { getProp, PROP } from './shape-props.js';
import { presetName } from './shape-presets.js';

export type Site = readonly [x: number, y: number];
const top: Site = [0.5, 0];
const left: Site = [0, 0.5];
const bottom: Site = [0.5, 1];
const right: Site = [1, 0.5];
/** Sites in the middle of the sides, counterclockwise from the top and clockwise from the right. */
const SIDES = [top, left, bottom, right];
const CLOCKWISE = [right, bottom, left, top];
const near = (1 - Math.SQRT1_2) / 2;
const far = 1 - near;
const ROUND: Site[] = [top, [near, near], left, [near, far], bottom, [far, far], right, [far, near]];
const SIXTEEN = Array.from({ length: 16 }, (_, i): Site => {
	const angle = ((i - 2) * Math.PI) / 8;
	return [0.5 + Math.cos(angle) / 2, 0.5 + Math.sin(angle) / 2];
});
const points = (text: string): Site[] => text.split(' ').map((pair) => pair.split(',').map(Number) as unknown as Site);

const same = (names: string, sites: readonly Site[]): Array<[string, readonly Site[]]> => names.split(' ').map((name) => [name, sites]);
/** Shapes whose sites stay in place whatever their adjustments are. */
const FIXED = new Map<string, readonly Site[]>([
	...same(
		'rectangle textBox pictureFrame hostControl roundedRectangle diamond plus plaque star4 star24 star32 foldedCorner sun bracketPair bracePair leftRightArrowCallout upDownArrowCallout flowchartProcess flowchartDecision flowchartPredefinedProcess flowchartInternalStorage flowchartTerminator flowchartPreparation flowchartCard flowchartSort flowchartSequentialAccessStorage flowchartDisplay flowchartDelay flowchartAlternateProcess flowchartOffpageConnector',
		SIDES,
	),
	...same(
		'callout1 callout2 callout3 callout90 accentCallout1 accentCallout2 accentCallout3 accentCallout90 borderCallout1 borderCallout2 borderCallout3 borderCallout90 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 accentBorderCallout90 quadArrow quadArrowCallout actionButtonCustom actionButtonHome actionButtonHelp actionButtonInformation actionButtonForward actionButtonBack actionButtonEnd actionButtonBeginning actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie',
		CLOCKWISE,
	),
	...same('ellipse donut noSymbol smileyFace flowchartConnector flowchartSummingJunction flowchartOr', ROUND),
	...same('seal star16', SIXTEEN),
	['star8', [right, [far, far], bottom, [near, far], left, [near, near], top, [far, near]]],
	['star5', points('0.5,0 0,0.382 0.191,1 0.809,1 1,0.382')],
	['pentagon', points('0.5,0 0,0.382 0.191,1 0.5,1 0.809,1 1,0.382')],
	['rightTriangle', points('0,0 0,0.5 0,1 0.5,1 1,1 0.5,0.5')],
	['explosion1', points('0.6723,0 0,0.3988 0.3928,1 1,0.6153')],
	['explosion2', points('0.4501,0.0874 0,0.5962 0.5376,0.8723 1,0.3076')],
	['lightningBolt', points('0.3922,0 0,0.1801 0.2325,0.4493 0.4635,0.6905 1,1 0.7675,0.5559 0.5954,0.2815')],
	['heart', points('0.5028,0.1013 0.1356,0.5 0.5028,1 0.8644,0.5')],
	['arc', points('0,0 1,1 0,1')],
	['leftBracket', points('1,0 0,0.5 1,1')],
	['rightBracket', points('0,0 0,1 1,0.5')],
	['uTurnArrow', points('0.4282,0 0.1414,1 0.4502,0.3847 0.7251,0.6613 1,0.3847')],
	['flowchartData', points('0.6,0 0.5,0 0.1,0.5 0.4,1 0.5,1 0.9,0.5')],
	['flowchartDocument', points('0.5,0 0,0.5 0.5,0.9339 1,0.5')],
	['flowchartMultidocument', points('0.5688,0 0,0.5 0.4305,0.9621 1,0.5')],
	['flowchartManualInput', points('0.5,0.1 0,0.5 0.5,1 1,0.5')],
	['flowchartManualOperation', points('0.5,0 0.1,0.5 0.5,1 0.9,0.5')],
	['flowchartPunchedTape', points('0.5,0.1 0,0.5 0.5,0.9 1,0.5')],
	['flowchartCollate', points('0.5,0 0.5,0.5 0.5,1')],
	...same('flowchartExtract flowchartMerge', points('0.5,0 0.25,0.5 0.5,1 0.75,0.5')),
	['flowchartOfflineStorage', points('0.75,0.5 0.5,1 0.25,0.5 0.5,0')],
	['flowchartStoredData', points('0.5,0 0,0.5 0.5,1 0.8333,0.5')],
	['flowchartMagneticDisk', points('0.5,0.3333 0.5,0 0,0.5 0.5,1 1,0.5')],
	['flowchartDirectAccessStorage', points('0.5,0 0,0.5 0.5,1 0.6667,0.5 1,0.5')],
]);

interface Frame {
	/** Adjustment as a fraction of its 21600 unit space, `standard` when not stored. */
	at: (index: number, standard: number) => number;
	/** Length of the shorter side as a fraction of the width and of the height. */
	short: Site;
}
const limit = (value: number, least: number, most: number): number => Math.max(least, Math.min(most, value));
const pointer = (body: readonly Site[], x: number, y: number) => ({ at }: Frame): Site[] => [...body, [at(0, x), at(1, y)]];
const arrowX = (standard: number, least = 0) => ({ at }: Frame): Site[] => {
	const x = limit(at(0, standard), least, 1);
	return [[x, 0], left, [x, 1], right];
};
const arrowY = (standard: number) => ({ at }: Frame): Site[] => {
	const y = limit(at(0, standard), 0, 1);
	return [top, [0, y], bottom, [1, y]];
};
const waves = (height: number, most: number, sign: number) => ({ at }: Frame): Site[] => {
	const [y, shift] = [limit(at(0, height), 0, most), sign * limit(at(1, 10800) - 0.5, -0.1, 0.1)];
	return [[0.5 - shift, y], [Math.abs(shift), 0.5], [0.5 + shift, 1 - y], [1 - Math.abs(shift), 0.5]];
};
/** Angles are stored as fixed point numbers and grow clockwise from the right. */
const radians = (at: Frame['at'], index: number, standard: number): number => (at(index, standard * 65536) * 21600 * Math.PI) / (65536 * 180);
const spot = (radius: number, angle: number): Site => [0.5 + radius * Math.cos(angle), 0.5 + radius * Math.sin(angle)];
const circular = ({ at }: Frame): Site[] => {
	const [from, to, inner] = [radians(at, 0, -180), radians(at, 1, 0), limit(at(2, 5400), 0, 0.5)];
	// PowerPoint adds one turn to an end before the start, and no more.
	const sweep = to - from + (to <= from ? 2 * Math.PI : 0);
	const middle = (0.5 + inner) / 2;
	// The head reaches an eighth of the frame past both edges of the ring.
	const [x, y] = [middle, 0.375 - inner / 2];
	return [
		spot(0.5, from + sweep / 2),
		spot(middle, from),
		spot(inner, from + sweep / 2),
		spot(0.625, to),
		[0.5 + x * Math.cos(to) - y * Math.sin(to), 0.5 + x * Math.sin(to) + y * Math.cos(to)],
		spot(inner - 0.125, to),
	];
};
/**
 * Curved arrows, described along the direction in which they bend. The shaft of one
 * that bends to the side is at most as thick as its head, and its depth is limited too.
 */
function curved({ at, short }: Frame, standard: number, reversed: boolean, upright: boolean): { shaft: number; inner: number; tip: number; outer: number; tail: number; depth: number } {
	const [start, end] = [at(0, 12960), at(1, 19440)];
	const head = limit(1 - start, 0, 0.5);
	const tip = 1 - head / 2;
	const shaft = limit(end - (start + 1) / 2, 0, (upright ? short[0] : head) / 2);
	const length = tip - shaft;
	const reach = Math.sqrt(length * length - 4 * shaft * shaft) / length;
	const free = reversed ? at(2, standard) : 1 - at(2, standard);
	const depth = upright ? free : limit(free, 0, reach);
	const outer = 1 - (length / 2) * (1 - Math.sqrt(Math.abs(1 - depth * depth)));
	return { shaft, inner: outer - head, tip, outer, tail: (tip + shaft) / 2, depth: reversed ? depth : 1 - depth };
}
/** Half the way up the ends of a curved ribbon, for the height of its band and the depth of its curve. */
const ribbonEnd = (band: number, curve: number): number => 0.5 - band / 2 + 0.4375 * limit(curve, Math.max(0, 1.5 * band - 0.5), band);

const ADJUSTED: Readonly<Record<string, (frame: Frame) => Site[]>> = {
	triangle: ({ at }) => {
		const x = limit(at(0, 10800), 0, 1);
		return [[x, 0], [x / 2, 0.5], [0, 1], [x, 1], [1, 1], [(1 + x) / 2, 0.5]];
	},
	parallelogram: ({ at }) => {
		const x = limit(at(0, 5400), 0, 1);
		const y = x > 0.5 ? 1 - 0.5 / x : 0;
		return [[0.5, y], [(1 + x) / 2, 0], [1 - x / 2, 0.5], [(1 - x) / 2, 1], [0.5, 1 - y], [x / 2, 0.5]];
	},
	trapezoid: ({ at }) => {
		const x = limit(at(0, 5400), 0, 0.5) / 2;
		return [[1 - x, 0.5], bottom, [x, 0.5], top];
	},
	hexagon: ({ at }) => {
		const x = limit(at(0, 5400), 0, 0.5);
		return [right, [1 - x, 1], [x, 1], left, [x, 0], [1 - x, 0]];
	},
	octagon: ({ at, short }) => {
		const cut = limit(at(0, 6326), 0, 0.5);
		const [x, y] = [cut * short[0], cut * short[1]];
		return [[1, y], [1, 1 - y], [1 - x, 1], [x, 1], [0, 1 - y], [0, y], [x, 0], [1 - x, 0]];
	},
	cube: ({ at, short }) => {
		const depth = limit(at(0, 5400), 0, 1);
		const [x, y] = [depth * short[0], depth * short[1]];
		return [[0.5 + x / 2, 0], [0.5 - x / 2, y], [0, 0.5 + y / 2], [0.5 - x / 2, 1], [1 - x, 0.5 + y / 2], [1, 0.5 - y / 2]];
	},
	can: ({ at }) => [[0.5, limit(at(0, 5400), 0, 0.5)], ...SIDES],
	blockArc: ({ at }) => {
		const [angle, inner] = [radians(at, 0, 180), limit(at(1, 5400), 0, 0.5)];
		const side = Math.abs(angle) > Math.PI / 2 + 1e-9 ? -1 : 1;
		const [x, y] = [((0.5 + inner) / 2) * Math.cos(angle), 0.5 + ((0.5 + inner) / 2) * Math.sin(angle)];
		return [[0.5, 0.5 + side * 0.5], [0.5 + x, y], [0.5, 0.5 + side * inner], [0.5 - x, y]];
	},
	circularArrow: circular,
	notchedCircularArrow: circular,
	rightArrow: arrowX(16200),
	thickArrow: arrowX(16200),
	stripedRightArrow: arrowX(16200, 0.15625),
	leftArrow: arrowX(5400),
	downArrow: arrowY(16200),
	upArrow: arrowY(5400),
	notchedRightArrow: ({ at }) => {
		const x = limit(at(0, 16200), 0, 1);
		return [[x, 0], [(1 - x) * (1 - 2 * limit(at(1, 5400), 0, 0.5)), 0.5], [x, 1], right];
	},
	pentagonArrow: ({ at }) => {
		const x = limit(at(0, 16200), 0, 1) / 2;
		return [[x, 0], left, [x, 1], right];
	},
	chevron: ({ at }) => {
		const x = limit(at(0, 16200), 0, 1);
		return [[x / 2, 0], [1 - x, 0.5], [x / 2, 1], right];
	},
	leftRightArrow: ({ at }) => {
		const [x, y] = [limit(at(0, 4320), 0, 0.5), limit(at(1, 5400), 0, 0.5)];
		return [[1 - x, 0], [0.5, y], [x, 0], left, [x, 1], [0.5, 1 - y], [1 - x, 1], right];
	},
	upDownArrow: ({ at }) => {
		const [x, y] = [limit(at(0, 5400), 0, 0.5), limit(at(1, 4320), 0, 0.5)];
		return [top, [0, y], [x, 0.5], [0, 1 - y], bottom, [1, 1 - y], [1 - x, 0.5], [1, y]];
	},
	leftUpArrow: ({ at }) => {
		const [inner, outer, tip] = [at(0, 9257), at(1, 18514), at(2, 6171)];
		return [[(inner + 1) / 2, 0], [inner, tip], [tip, inner], [0, (inner + 1) / 2], [tip, 1], [(tip + outer) / 2, outer], [outer, (tip + outer) / 2], [1, tip]];
	},
	bentUpArrow: ({ at }) => {
		const [inner, outer, tip] = [at(0, 9257), at(1, 18514), at(2, 7200)];
		if (!outer) return [[(inner + 1) / 2, 0], [inner, tip], [0, 1], [0, 1], [0, 1], [1, tip]];
		return [[(inner + 1) / 2, 0], [inner, tip], [0, (inner + 1) / (2 * outer)], [outer / 2, 1], [outer, 0.5 + tip / (2 * outer)], [1, tip]];
	},
	bentArrow: ({ at }) => {
		const x = limit(at(0, 15126), 0.5753, 1);
		return [[x, 0], [x, 0.5629], [0.28766 * (1 - limit(at(1, 2912), 0, 0.28144) / 0.28144), 1], [1, 0.2814]];
	},
	leftRightUpArrow: ({ at }) => {
		const [inner, outer] = [at(0, 6480), at(1, 8640)];
		const scale = 1 - inner || 1;
		return [top, [0, 0.5 / scale], [0.5, (1 - outer) / scale], [1, 0.5 / scale]];
	},
	leftArrowCallout: ({ at }) => {
		const x = (1 + limit(Math.max(at(0, 7200), at(2, 3600)), 0, 1)) / 2;
		return [[x, 0], left, [x, 1], right];
	},
	rightArrowCallout: ({ at }) => {
		const x = limit(Math.min(at(0, 14400), at(2, 18000)), 0, 1) / 2;
		return [[x, 0], left, [x, 1], right];
	},
	upArrowCallout: ({ at }) => {
		const y = limit(Math.max(at(0, 7200), at(2, 3600)), 0, 1);
		return [top, [0, y], bottom, [1, y]];
	},
	downArrowCallout: ({ at }) => {
		const y = limit(Math.min(at(0, 14400), at(2, 18000)), 0, 1) / 2;
		return [top, [0, y], bottom, [1, y]];
	},
	curvedRightArrow: (frame) => {
		const { shaft, inner, tip, outer, tail, depth } = curved(frame, 14400, false, false);
		return [[0, tail], [depth, outer], [1, tip], [depth, inner], [1, shaft]];
	},
	curvedLeftArrow: (frame) => {
		const { shaft, inner, tip, outer, tail, depth } = curved(frame, 7200, true, false);
		return [[0, shaft], [depth, inner], [0, tip], [depth, outer], [1, tail]];
	},
	curvedUpArrow: (frame) => {
		const { shaft, inner, tip, outer, tail, depth } = curved(frame, 7200, true, true);
		return [[tip, 0], [inner, depth], [shaft, 0], [tail, 1], [outer, depth]];
	},
	curvedDownArrow: (frame) => {
		const { shaft, inner, tip, outer, tail, depth } = curved(frame, 14400, false, true);
		return [[tail, 0], [shaft, 1], [inner, depth], [tip, 1], [outer, depth]];
	},
	ribbonDown: ({ at }) => {
		const y = limit(at(1, 2700), 0, 1 / 3);
		return [[0.5, y], [0.125, (1 - y) / 2], bottom, [0.875, (1 - y) / 2]];
	},
	ribbonUp: ({ at }) => {
		const y = limit(1 - at(1, 18900), 0, 1 / 3);
		return [top, [0.125, (1 + y) / 2], [0.5, 1 - y], [0.875, (1 + y) / 2]];
	},
	ellipseRibbonDown: ({ at }) => {
		const band = limit(at(1, 5400), 0, 1);
		const y = ribbonEnd(band, 1 - at(2, 18900));
		return [[0.5, band], [0.125, y], bottom, [0.875, y]];
	},
	ellipseRibbonUp: ({ at }) => {
		const band = limit(1 - at(1, 16200), 0, 1);
		const y = 1 - ribbonEnd(band, at(2, 2700));
		return [top, [0.125, y], [0.5, 1 - band], [0.875, y]];
	},
	wave: waves(2809, 0.2, 1),
	doubleWave: waves(1404, 0.125, -1),
	verticalScroll: ({ at, short }) => {
		const x = limit(at(0, 2700), 0, 0.25) * short[0];
		return [top, [x, 0.5], bottom, [1 - x, 0.5]];
	},
	horizontalScroll: ({ at, short }) => {
		const y = limit(at(0, 2700), 0, 0.25) * short[1];
		return [[0.5, y], left, [0.5, 1 - y], right];
	},
	bevel: ({ at, short }) => {
		const edge = limit(at(0, 2700), 0, 0.5);
		const [x, y] = [edge * short[0], edge * short[1]];
		return [right, [1 - x, 0.5], bottom, [0.5, 1 - y], left, [x, 0.5], top, [0.5, y]];
	},
	leftBrace: ({ at }) => [[1, 0], [0, limit(at(1, 10800), 0, 1)], [1, 1]],
	rightBrace: ({ at }) => [[0, 0], [1, limit(at(1, 10800), 0, 1)], [0, 1]],
	moon: ({ at }) => [[1, 0], left, [1, 1], [limit(at(0, 10800), 0, 0.875), 0.5]],
	balloon: ({ at }) => [...SIDES, [at(0, 1800), 25200 / 21600]],
	rectangularCallout: pointer(SIDES, 1350, 25920),
	roundedRectangularCallout: pointer(SIDES, 1350, 25920),
	cloudCallout: pointer(points('0.0031,0.5 0.5,0.9989 0.9992,0.5 0.5,0.0572'), 1350, 25920),
	ovalCallout: ({ at }) => {
		const [x, y] = [at(0, 1350) - 0.5, at(1, 25920) - 0.5];
		// A pointer that ends inside the balloon is shown on its edge.
		const reach = Math.max(1, 0.5 / (Math.hypot(x, y) || 1));
		return [...ROUND, [0.5 + x * reach, 0.5 + y * reach]];
	},
};

/** Sites of a shape of the given size, or undefined when its type has none that are known. */
export function connectionSites(shape: PptNode, type: number, width: number, height: number): readonly Site[] | undefined {
	const name = presetName(type);
	if (!name) return undefined;
	const adjusted = Object.hasOwn(ADJUSTED, name) ? ADJUSTED[name] : undefined;
	if (!adjusted) return FIXED.get(name);
	const stored = (index: number): number | undefined => getProp(shape, PROP.adjustment + index);
	const short = Math.min(width, height);
	return adjusted({
		at: (index, standard) => ((stored(index) ?? standard) | 0) / 21600,
		short: [width ? short / width : 1, height ? short / height : 1],
	});
}
