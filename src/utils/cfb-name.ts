/**
 * Upper case of the names in a compound file ([MS-CFB] 2.6.4). The order of
 * names, and with it whether a reader finds a stream, depends on it. The
 * mapping is that of OLE in Windows, measured for every UTF-16 code unit:
 * `String.prototype.toUpperCase` maps some 300 letters more, such as the micro
 * sign, and makes two letters of others, such as the sharp s. Four pairs are
 * compared by their small letter.
 *
 * @module utils/cfb-name
 */

/** Letters compared as another one: the first, how many there are, the step between them and the distance to the other, nearly always the capital. */
const RUNS: readonly (readonly [first: number, count: number, step: number, distance: number])[] = [
	[97, 26, 1, -32], [224, 23, 1, -32], [248, 7, 1, -32], [255, 1, 1, 121], [257, 24, 2, -1], [307, 3, 2, -1],
	[314, 8, 2, -1], [331, 23, 2, -1], [378, 3, 2, -1], [384, 1, 1, 195], [387, 2, 2, -1], [392, 1, 1, -1],
	[396, 1, 1, -1], [402, 1, 1, -1], [405, 1, 1, 97], [409, 1, 1, -1], [410, 1, 1, 163], [414, 1, 1, 130],
	[417, 3, 2, -1], [424, 1, 1, -1], [429, 1, 1, -1], [432, 1, 1, -1], [436, 2, 2, -1], [441, 1, 1, -1], [445, 1, 1, -1],
	[447, 1, 1, 56], [454, 1, 1, -2], [457, 1, 1, -2], [460, 1, 1, -2], [462, 8, 2, -1], [477, 1, 1, -79], [479, 9, 2, -1],
	[499, 1, 1, -2], [501, 1, 1, -1], [505, 20, 2, -1], [547, 9, 2, -1], [570, 1, 1, 10795], [572, 1, 1, -1],
	[574, 1, 1, 10792], [578, 1, 1, -1], [583, 5, 2, -1], [595, 1, 1, -210], [596, 1, 1, -206], [598, 2, 1, -205],
	[601, 1, 1, -202], [603, 1, 1, -203], [608, 1, 1, -205], [611, 1, 1, -207], [616, 1, 1, -209], [617, 1, 1, -211],
	[619, 1, 1, 10743], [623, 1, 1, -211], [626, 1, 1, -213], [629, 1, 1, -214], [637, 1, 1, 10727], [640, 1, 1, -218],
	[643, 1, 1, -218], [648, 1, 1, -218], [649, 1, 1, -69], [650, 2, 1, -217], [652, 1, 1, -71], [658, 1, 1, -219],
	[891, 3, 1, 130], [940, 1, 1, -38], [941, 3, 1, -37], [945, 17, 1, -32], [962, 1, 1, -31], [963, 9, 1, -32],
	[972, 1, 1, -64], [973, 2, 1, -63], [985, 12, 2, -1], [1010, 1, 1, 7], [1016, 1, 1, -1], [1019, 1, 1, -1],
	[1072, 32, 1, -32], [1104, 16, 1, -80], [1121, 17, 2, -1], [1163, 27, 2, -1], [1218, 7, 2, -1], [1231, 1, 1, -15],
	[1233, 34, 2, -1], [1377, 38, 1, -48], [7549, 1, 1, 3814], [7681, 75, 2, -1], [7841, 45, 2, -1], [7936, 8, 1, 8],
	[7952, 6, 1, 8], [7968, 8, 1, 8], [7984, 8, 1, 8], [8000, 6, 1, 8], [8017, 4, 2, 8], [8032, 8, 1, 8], [8048, 2, 1, 74],
	[8050, 4, 1, 86], [8054, 2, 1, 100], [8056, 2, 1, 128], [8058, 2, 1, 112], [8060, 2, 1, 126], [8064, 8, 1, 8],
	[8080, 8, 1, 8], [8096, 8, 1, 8], [8112, 2, 1, 8], [8115, 1, 1, 9], [8140, 1, 1, -9], [8144, 2, 1, 8], [8160, 2, 1, 8],
	[8165, 1, 1, 7], [8188, 1, 1, -9], [8526, 1, 1, -28], [8560, 16, 1, -16], [8580, 1, 1, -1], [9424, 26, 1, -26],
	[11312, 47, 1, -48], [11361, 1, 1, -1], [11368, 3, 2, -1], [11382, 1, 1, -1], [11393, 50, 2, -1],
	[11520, 38, 1, -7264], [65345, 26, 1, -32],
];

let capitals: Map<number, number> | undefined;
const table = (): Map<number, number> => {
	const map = new Map<number, number>();
	for (const [first, count, step, distance] of RUNS) for (let i = 0; i < count; i++) map.set(first + i * step, first + i * step + distance);
	return map;
};

/** The name with every letter as OLE compares it. The length stays the same. */
export function upperCfbName(name: string): string {
	if (/^[\0-\x7f]*$/.test(name)) return name.toUpperCase();
	const map = (capitals ??= table());
	let out = '';
	for (let i = 0; i < name.length; i++) {
		const unit = name.charCodeAt(i);
		out += String.fromCharCode(map.get(unit) ?? unit);
	}
	return out;
}
