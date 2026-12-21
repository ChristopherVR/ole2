/** Small metafiles that draw one rectangle of the given size in tenths of a millimetre. */
export function emf(width: number, height: number): Uint8Array {
	const out = new Uint8Array(88 + 24 + 20), v = new DataView(out.buffer);
	const put = (at: number, ...values: number[]) => values.forEach((x, i) => v.setInt32(at + i * 4, x, true));
	put(0, 1, 88, 0, 0, width, height, 0, 0, width * 10, height * 10, 0x464d4520, 0x10000, out.length, 3);
	v.setUint16(56, 1, true); // handles
	put(72, 2000, 2000, 200, 200); // device: pixels and millimetres, so one pixel is 0.1 mm
	put(88, 43, 24, 0, 0, width, height); // EMR_RECTANGLE
	put(112, 14, 20, 0, 16, 20); // EMR_EOF
	return out;
}

export function wmf(width: number, height: number): Uint8Array {
	const out = new Uint8Array(22 + 18 + 10 + 10 + 14 + 6), v = new DataView(out.buffer);
	const words = (at: number, ...values: number[]) => values.forEach((x, i) => v.setInt16(at + i * 2, x, true));
	v.setUint32(0, 0x9ac6cdd7, true);
	words(6, 0, 0, width, height, 254); // bounds, units per inch: 0.1 mm
	let sum = 0;
	for (let i = 0; i < 20; i += 2) sum ^= v.getUint16(i, true);
	v.setUint16(20, sum, true);
	words(22, 1, 9, 0x300, (out.length - 22) / 2, 0, 0, 7, 0, 0);
	words(40, 5, 0, 0x20b, 0, 0); // META_SETWINDOWORG
	words(50, 5, 0, 0x20c, height, width); // META_SETWINDOWEXT
	words(60, 7, 0, 0x41b, height, width, 0, 0); // META_RECTANGLE
	words(74, 3, 0, 0);
	return out;
}
