/**
 * The drawn forms of Publisher 98 and 2000. The files name a form by its
 * number and keep the places of its handles; the numbers, rules and outlines
 * here are what Publisher 16 makes of every number and of handles in many
 * places. It opens no file with a higher number.
 *
 * @module pub/publisher98-forms
 */

/** Forms that the current format still has. */
export const PRESETS: Readonly<Record<number, string>> = {
	0: 'roundedRectangle', 1: 'rightTriangle', 3: 'upArrow', 4: 'star5', 5: 'heart', 6: 'triangle', 7: 'parallelogram', 9: 'upDownArrow',
	10: 'star16', 11: 'wave', 12: 'diamond', 13: 'trapezoid', 14: 'chevron', 15: 'bentArrow', 16: 'star24', 18: 'pentagon',
	19: 'pentagonArrow', 21: 'uTurnArrow', 22: 'explosion1', 24: 'hexagon', 28: 'explosion2', 29: 'blockArc', 30: 'octagon', 32: 'cube', 34: 'lightningBolt',
};
/** Forms that point up in the file and to the right in the current format. */
export const UPWARD = [14, 19];

/** Handles and size in the same unit. */
interface Handles {
	readonly first: number;
	readonly second: number;
	readonly width: number;
	readonly height: number;
}
const UNIT = 21600;
const DEGREE = 65536;
const ROUNDED = 0;
const fromRight = ({ first, width }: Handles): number[] => [UNIT * (1 - first / width)];
const fromBottom = ({ first, width, height }: Handles): number[] => [(UNIT * (height - first)) / Math.min(width, height)];
const aboveBottom = ({ first, height }: Handles): number[] => [UNIT * (1 - first / height)];
const alongWidth = ({ first, width }: Handles): number[] => [(UNIT * first) / width];
const alongHeight = ({ first, height }: Handles): number[] => [(UNIT * first) / height];
const slanted = ({ first, second, width, height }: Handles): number[] => [(UNIT * first) / width, (UNIT * second) / height];
const cut = ({ first, second, height }: Handles): number[] => [360 * DEGREE * ((first + second) / height - 1), (360 * DEGREE * first) / height];
const band = ({ first, second, width, height }: Handles): number[] => [(UNIT * second) / width, UNIT * (1 - first / height)];
/**
 * The old file keeps the place of a handle in the box of the form; the current
 * one has a proportion or an angle. Forms that are not named have no handles.
 */
const PROPORTIONS: Readonly<Record<number, (handles: Handles) => number[]>> = {
	[ROUNDED]: fromBottom, 30: fromBottom, 32: fromBottom, 8: aboveBottom, 26: aboveBottom,
	6: alongWidth, 7: alongWidth, 24: alongWidth, 13: fromRight, 27: fromRight, 33: fromRight, 14: alongHeight, 19: alongHeight,
	2: slanted, 25: slanted, 17: cut, 23: cut, 20: band, 31: band,
	3: ({ first, second, width, height }) => [UNIT * (1 - first / height), UNIT * (1 - second / width)],
	9: ({ first, second, width, height }) => [UNIT * (1 - second / width), UNIT * (1 - first / height)],
	// An angle and the radius of the hole.
	29: ({ first, second, width, height }) => [(90 + (180 * second) / height) * DEGREE, UNIT * (first / width - 0.5)],
};
/** Forms whose first handle moves along the height. */
const ALONG_HEIGHT = [ROUNDED, 3, 8, 9, 14, 17, 19, 20, 23, 26, 30, 31, 32];
/** Values a new form has; where they differ, the old form always needs its own. */
const NEW_FORM: Readonly<Record<number, readonly number[]>> = {
	[ROUNDED]: [3600], 3: [5400, 5400], 6: [10800], 7: [5400], 9: [5400, 4320], 13: [5400], 14: [16200], 19: [16200], 24: [5400], 29: [11796480, 5400], 32: [5400],
};
/** Forms without handles in the old format whose proportions differ from a new form. */
const FIXED_FORM: Readonly<Record<number, readonly number[]>> = { 15: [12960, 2700], 16: [1200] };
const near = (value: number, wanted: number | undefined): boolean => wanted !== undefined && Math.abs(value - wanted) <= Math.max(16, Math.abs(wanted) / 1000);

/** The place of a handle is the one that is seen, so mirroring the form once moves it to the other side. */
export function placesOf(form: number, { first, second, width, height }: Handles, mirrored: boolean): Handles {
	const upright = ALONG_HEIGHT.includes(form);
	const across = upright ? height : width;
	const down = upright && PROPORTIONS[form] !== cut ? width : height;
	return { first: mirrored ? across - first : first, second: mirrored ? down - second : second, width, height };
}
/** Proportions of a form in the units of the current format; undefined stands for those of a new one. */
export function proportionsOf(form: number, handles: Handles): readonly number[] | undefined {
	const rule = PROPORTIONS[form];
	if (!rule) return FIXED_FORM[form];
	if (!handles.width || !handles.height) return undefined;
	const values = rule(handles).map(Math.round);
	if (values.some((value) => Math.abs(value) > 0x7fffffff)) return undefined;
	return values.every((value, i) => near(value, NEW_FORM[form]?.[i])) ? undefined : values;
}
const COMB = 26;
const MOST_STRANDS = 156;
/** Lines inside form 26 repeat the distance of its second handle from the right. */
export function strandsOf(form: number, { second, width }: Handles): number | undefined {
	if (form !== COMB || !width) return undefined;
	const gap = 1 - second / width;
	const count = gap * MOST_STRANDS <= 1 ? MOST_STRANDS : Math.floor(1 / gap + 1e-6);
	return count > 1 ? count : undefined;
}
/** The type that Publisher gives a form with an outline of its own. */
export const OUTLINED = 100;
/**
 * Outlines of the forms without a counterpart, as [MS-ODRAW] properties: the
 * points and segments, places for connectors, handles, formulas and the box
 * for text. The first two adjustments follow the handles.
 */
const OUTLINES: Readonly<Record<number, readonly (readonly [id: number, value: string | number])[]>> = {
	2: [
		[325, '030003000800030000800000000000000000605400006054000006000080'],
		[326, '0400040002000040020001600080'],
		[337, '060006000800030000800000000000000080302a00000000000060540000302a00000900008060540000060000800400008005000080'],
		[341, '0200020024002000000000010000000000000000000000000000000000006054000000000080ffffff7f200000000100000001010000000000000000000000000080ffffff7f0000000060540000'],
		[342, '0a000a0008000120470101000200016000044801605400a0470100000104002047010000000000200004302a00000120480101000200002048010000000000e001040504000400200704302a000000200504302a0000'],
		[343, '01000100100002000080050000800400008008000080'],
	],
	8: [
		[325, '0400040008000100008000000000000000000100008000000000605400006054000000000000'],
		[326, '0400040002000040030001600080'],
		[337, '04000400080000000080000000800000000002000080302a0000302a00000200008000000000'],
		[338, '0400040008000000b4000000b4000000b400000000000000000000000e0100000e0100000080'],
		[341, '010001002400200000000000000000010000000000000000000000000080ffffff7f0000000060540000'],
		[342, '0300030008000120470101000200002047010000000000200104302a0000'],
		[343, '01000100100000000000000000000200008002000080'],
	],
	17: [
		[325, '0500050008000000000000000000605400006054000005000080040000800700008006000080302a0000302a0000'],
		[326, '04000400020004a3010001600080'],
		[337, '0300030008000500008004000080302a0000302a00000700008006000080'],
		[341, '020002002400080000000b00000000010000302a0000302a000000000000000000000000000000000000080000000b00000001010000302a0000302a000000000000000000000000000000000000'],
		[342, '0900090008000940302a470100000a40302a470100000940302a480100000a40302a4801000000200004302a000000200104302a000000200204302a000000200304302a00000000302a00000000'],
	],
	20: [
		[325, '060006000800000000000000000000000000605400000000008005000080000000800400008001000080040000806054000000000000'],
		[326, '0400040002000040050001600080'],
		[337, '040004000800302a00000000000000000000302a000006000080070000800300008002000080'],
		[338, '04000400080000000e010000b4000000b40000005a0000005a000000000000000000302a0000'],
		[341, '020002002400200000000001000000000000000000000000000000000000302a000000000080ffffff7f200000000000000001010000000000000000000000000080ffffff7f00000000302a0000'],
		[342, '08000800080000204701000000000080605400004801012048010100020000806054000002040020480100000000008060540000470101204701010002000080605400000604'],
		[343, '0200020010000000000000000000010000800400008000000000000000000000008005000080'],
	],
	23: [
		[325, '0400040008000000000000000000605400006054000005000080040000800700008006000080'],
		[326, '03000300020004a301600080'],
		[337, '03000300080005000080040000800a000080090000800700008006000080'],
		[341, '020002002400080000000b00000000010000302a0000302a000000000000000000000000000000000000080000000b00000001010000302a0000302a000000000000000000000000000000000000'],
		[342, '0b000b0008000940302a470100000a40302a470100000940302a480100000a40302a4801000000200004302a000000200104302a000000200204302a000000200304302a00000000302a0000000002600404060400000260050407040000'],
	],
	25: [
		[325, '060006000800000000000000000000000000605400006054000060540000605400000100008000000080010000800000008000000000'],
		[326, '0400040002000040050001600080'],
		[337, '040004000800020000800000000000000000302a0000302a0000605400006054000005000080'],
		[338, '04000400080000000e010000b4000000b40000005a0000005a00000000000000000002000080'],
		[341, '0200020024002000000000010000000000000000000000000000000000006054000000000080ffffff7f200000000100000001010000000000000000000000000080ffffff7f0000000060540000'],
		[342, '060006000800002047010000000000204801000000000120470101000200008060540000480101200304010002000060480104040000'],
		[343, '01000100100000000000010000806054000060540000'],
	],
	26: [
		[325, '04000400f0ff00000000000060546054605460540000'],
		[326, '030003000200004003000080'],
		[337, ''],
		[341, '010001002400200000000000000000010000000000000000000000000080ffffff7f0000000060540000'],
		[342, '0100010008000020470100000000'],
		[343, ''],
		[344, 0],
	],
	27: [
		[325, '0c000c000800140200000000000000000000140200000000000069410000140200007d4300003f0a00007d4300000000008060540000731900007d430000185200007d4300006054000069410000605400001402000018520000000000001402000000000000'],
		[326, '0a000a000200004001a7010001a8040001a7010001a801600080'],
		[337, '050005000800302a00000000000000000000be2100000000008060540000302a00007d43000060540000be210000'],
		[338, '05000500080000000e010000b4000000b40000005a0000005a0000005a0000005a00000000000000000000000000'],
		[341, '0100010024002000000000010000010000000000000000000000000000006054000000000080ffffff7f'],
		[342, '0100010008000020470100000000'],
		[343, '0100010010009100000091000000a1530000d2420000'],
	],
	31: [
		[325, '0c000c000800000000800000000000000080020000800000000002000080000000000300008000000080030000800000008060540000010000806054000001000080030000806054000003000080605400000200008001000080020000800100008000000000'],
		[326, '04000400020000400b0001600080'],
		[337, '040004000800302a00000000000000000000302a0000302a00006054000060540000302a0000'],
		[338, '04000400080000000e010000b4000000b40000005a0000005a000000000000000000302a0000'],
		[341, '020002002400200000000001000000000000000000000000000000000000302a000000000080ffffff7f200000000000000001010000000000000000000000000080ffffff7f00000000302a0000'],
		[342, '08000800080000204701000000000080605400004701002048010000000000806054000048010120470101000200012001040100020001204801010002000120030401000200'],
		[343, '01000100100000000080020000800100008003000080'],
	],
	33: [
		[325, '0500050008000000008060540000000000000000000060540000523f00007c250000f93e0000dd0f000061380000'],
		[326, '040004000200004004a301600080'],
		[337, '050005000800302a00000000000000000000a91f00000000008060540000302a0000523f000060540000a91f0000'],
		[338, '05000500080000000e010000b4000000b40000005a0000005a0000005a0000005a00000000000000000000000000'],
		[341, '0100010024002000000000010000010000000000000000000000000000006054000000000080ffffff7f'],
		[342, '0100010008000020470100000000'],
		[343, '0100010010005b0c000046090000054800000c360000'],
	],
	35: [
		[325, '3d003d00f0ff6149ad11fc48330f3e481f0de846d80a2c45c308e542d50645402605333d9d03c8394702f835560128329800322e0000302a00000726000004229800341e5601971a47022c179d03271426057a11d506330fc308510dd80a2e0c1f0d300b330f0a0bad110a0bc4170000c023ac02a035000060540a0bfc480a0bb242300b6b402e0c243e510ddd3b330fc8397a11e73727142b362c17a234971a5933341e5b3204229d3107263831302a0531322e383128329d31f8355b32c8395933333da23445402b36e542e7372c45c839e846dd3b3e48243efc486b406149b2426149fc4860546054c051a0356054c0236149c4176149ad11'],
		[326, '0700070002000040082006000820060001600080'],
		[337, '040004000800302a000000000000ac020000a0350000302a000005310000c0510000a0350000'],
		[338, '04000400080000000e010000b4000000b40000005a0000005a000000000000000000302a0000'],
		[341, ''],
		[342, ''],
		[343, '0100010010000a0b0000ad1100006149000005310000'],
	],
};
const hex = (...values: readonly number[]): string => values.map((value) => [0, 8, 16, 24].map((shift) => ((value >>> shift) & 255).toString(16).padStart(2, '0')).join('')).join('');
const short = (...values: readonly number[]): string => values.map((value) => hex(value).slice(0, 4)).join('');
const VERTICES = 325;
const SEGMENTS = 326;
const SEGMENT = { move: 0x4000, line: 1, end: 0x8000 } as const;
/** Place of the first formula, which follows the first handle. */
const FORMULA = 0x80000000;
/** Points and segments of form 26 with lines between its sides. */
function comb(strands: number): (typeof OUTLINES)[number] {
	const step = Math.floor(UNIT / strands);
	const lines = Array.from({ length: strands - 1 }, (_, i) => (i + 1) * step);
	const points = [0, 0, 0, UNIT, UNIT, UNIT, UNIT, 0, ...lines.flatMap((x) => [x, UNIT, x, FORMULA])];
	const segments = [SEGMENT.move, 3, SEGMENT.end, ...lines.flatMap(() => [SEGMENT.move, SEGMENT.line, SEGMENT.end])];
	return OUTLINES[COMB]!.map(([id, value]) => [id, id === VERTICES ? short(points.length / 2, points.length / 2, 8) + hex(...points) : id === SEGMENTS ? short(segments.length, segments.length, 2) + short(...segments) : value]);
}
/** The outline of a form without a counterpart. */
export const outlineOf = (form: number, strands?: number): (typeof OUTLINES)[number] | undefined => (form === COMB && strands ? comb(strands) : OUTLINES[form]);
