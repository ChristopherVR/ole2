/** A bounded [MS-OFORMS] record. All offsets, including alignment, are
 * relative to the record, not the containing OLE stream. */
export class UnsupportedDesign extends Error {}

export function checkDesign(condition: unknown): asserts condition {
	if (!condition) throw new UnsupportedDesign();
}

export class DesignerReader {
	private pos = 0;
	private readonly view: DataView;
	constructor(private readonly data: Uint8Array) {
		this.view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	}

	private take(size: number) {
		const start = this.pos;
		checkDesign(size >= 0 && size <= this.data.length - start);
		this.pos += size;
		return start;
	}

	finish() {
		checkDesign(this.pos === this.data.length);
	}

	skip(size: number) {
		this.take(size);
	}
	align(n = 4) {
		this.take((n - (this.pos % n)) % n);
	}
	u8() {
		return this.view.getUint8(this.take(1));
	}
	u16() {
		return this.view.getUint16(this.take(2), true);
	}
	u32() {
		return this.view.getUint32(this.take(4), true);
	}

	section(size: number) {
		const offset = this.take(size);
		return new DesignerReader(this.data.subarray(offset, offset + size));
	}

	record(major: number) {
		checkDesign(this.u8() === 0 && this.u8() === major);
		return this.section(this.u16());
	}

	/** [MS-OFORMS] 2.1.1.2: each fixed-size property is aligned to
	 * its own size. Bits refer to the property mask, not field offsets. */
	properties() {
		const mask = this.u32();
		const has = (bit: number) => !!(mask & (1 << bit));
		const read = (bit: number, size: 1 | 2 | 4 = 4, fallback = 0) => {
			if (!has(bit)) return fallback;
			this.align(size);
			return size === 1 ? this.u8() : size === 2 ? this.u16() : this.u32();
		};
		return { mask, has, read };
	}

	/** [MS-OFORMS] 2.4.14: compressed strings retain each low byte of
	 * UTF-16. They are not UTF-8 and do not use the VBA code page. */
	string(descriptor: number, limit: number) {
		const length = descriptor & 0x7fffffff;
		const compressed = descriptor >= 0x80000000;
		checkDesign(
			compressed ? length > 0 && length <= limit : length % 2 === 0 && length / 2 <= limit,
		);
		const start = this.take(length);
		const bytes = this.data.subarray(start, start + length);
		let result = '';
		if (compressed) {
			for (let i = 0; i < length; i += 1024)
				result += String.fromCharCode(...bytes.subarray(i, i + 1024));
		} else {
			try {
				result = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true }).decode(bytes);
			} catch {
				throw new UnsupportedDesign();
			}
		}
		checkDesign(!result.includes('\0'));
		this.align();
		return result;
	}

	points() {
		const units = this.view.getInt32(this.take(4), true);
		checkDesign(units >= 0 && units <= 1_000_000);
		return (units * 72) / 2540;
	}

	size() {
		const width = this.points(),
			height = this.points();
		checkDesign(width > 0 && height > 0);
		return { width, height };
	}
}

/** Validate the TextProps boundary without retaining font data. */
export function skipTextProps(stream: DesignerReader) {
	const r = stream.record(2);
	const { mask, read } = r.properties();
	checkDesign(!(mask & ~0xf7));
	const font = read(0);
	read(1);
	read(2);
	read(4, 1);
	read(5, 1);
	read(6, 1);
	read(7, 2);
	r.align();
	r.string(font, 255);
	r.finish();
}
