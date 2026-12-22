/** Small synthetic image files for picture tests. */
const words = (view: DataView, at: number, values: readonly number[], size: 2 | 4): void =>
	values.forEach((value, i) =>
		size === 2 ? view.setInt16(at + i * 2, value, true) : view.setInt32(at + i * 4, value, true),
	);

/** An uncompressed 24-bit BMP. */
export function bmpImage(width: number, height: number, seed = 7): Uint8Array {
	const row = (width * 3 + 3) & ~3;
	const out = new Uint8Array(54 + row * height);
	const view = new DataView(out.buffer);
	view.setUint16(0, 0x4d42, true);
	words(view, 2, [out.length, 0, 54, 40, width, height], 4);
	words(view, 26, [1, 24], 2);
	view.setUint32(34, row * height, true);
	for (let at = 54; at < out.length; at++) out[at] = (at * seed) & 0xff;
	return out;
}

/** A placeable WMF, 1000 x 500 units at 1000 units per inch, with one rectangle. */
export function wmfImage(): Uint8Array {
	const records = [[0x020b, 0, 0], [0x020c, 500, 1000], [0x041b, 450, 900, 50, 100], [0]];
	const size = records.reduce((sum, record) => sum + 4 + record.length * 2, 0);
	const out = new Uint8Array(40 + size);
	const view = new DataView(out.buffer);
	view.setUint32(0, 0x9ac6cdd7, true);
	words(view, 6, [0, 0, 1000, 500, 1000], 2);
	let checksum = 0;
	for (let at = 0; at < 20; at += 2) checksum ^= view.getUint16(at, true);
	view.setUint16(20, checksum, true);
	words(view, 22, [1, 9, 0x0300], 2);
	view.setUint32(28, (18 + size) / 2, true);
	view.setUint32(34, 7, true);
	let at = 40;
	for (const record of records) {
		view.setUint32(at, 2 + record.length, true);
		words(view, at + 4, record, 2);
		at += 4 + record.length * 2;
	}
	return out;
}

/** An EMF with a frame of 50.8 x 25.4 mm and one rectangle. */
export function emfImage(): Uint8Array {
	const out = new Uint8Array(132);
	const view = new DataView(out.buffer);
	words(view, 0, [1, 88, 0, 0, 199, 99, 0, 0, 5080, 2540, 0x464d4520, 0x10000, 132, 3, 1], 4);
	words(view, 72, [1000, 1000, 254, 254], 4);
	words(view, 88, [43, 24, 10, 10, 190, 90, 14, 20, 0, 16, 20], 4);
	return out;
}

/** A black and white icon of 32 x 32 pixels. */
export function iconImage(): Uint8Array {
	const out = new Uint8Array(326);
	const view = new DataView(out.buffer);
	words(view, 2, [1, 1], 2);
	out.set([32, 32, 2], 6);
	words(view, 10, [1, 1], 2);
	words(view, 14, [304, 22, 40, 32, 64], 4);
	words(view, 34, [1, 1], 2);
	view.setUint32(42, 256, true);
	out.set([255, 255, 255], 66);
	out.fill(0x0f, 70, 198);
	return out;
}
