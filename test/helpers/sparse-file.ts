import type { CompoundFileTarget } from '../../src/index.js';

const BLOCK = 0x1000, ZERO = Buffer.alloc(0x400000);

/** A file that keeps only the blocks in which something other than zero was written, to stand in for one of many gigabytes. */
export class SparseFile implements CompoundFileTarget {
	readonly blocks = new Map<number, Uint8Array>();
	size = 0;
	/** Largest single read or write, and how much was moved in all. */
	largest = 0;
	readBytes = 0;
	writtenBytes = 0;
	read(offset: number, length: number): Uint8Array {
		this.largest = Math.max(this.largest, length);
		this.readBytes += length;
		const out = new Uint8Array(length);
		for (let at = 0; at < length;) {
			const place = offset + at, inside = place % BLOCK, size = Math.min(BLOCK - inside, length - at), block = this.blocks.get(Math.floor(place / BLOCK));
			if (block) out.set(block.subarray(inside, inside + size), at);
			at += size;
		}
		return out;
	}
	write(offset: number, bytes: Uint8Array): void {
		this.largest = Math.max(this.largest, bytes.length);
		this.writtenBytes += bytes.length;
		const filled = bytes.length > BLOCK && bytes.length <= ZERO.length && ZERO.compare(bytes, 0, bytes.length, 0, bytes.length) === 0;
		// Large runs of zeros that touch no stored block need no work.
		if (filled && !this.blocks.size) { this.size = Math.max(this.size, offset + bytes.length); return; }
		for (let at = 0; at < bytes.length;) {
			const place = offset + at, inside = place % BLOCK, size = Math.min(BLOCK - inside, bytes.length - at), key = Math.floor(place / BLOCK);
			let block = this.blocks.get(key);
			if (!block && !filled) this.blocks.set(key, (block = new Uint8Array(BLOCK)));
			block?.set(bytes.subarray(at, at + size), inside);
			at += size;
		}
		this.size = Math.max(this.size, offset + bytes.length);
	}
	truncate(size: number): void {
		for (const key of this.blocks.keys()) if (key * BLOCK >= size) this.blocks.delete(key);
		this.blocks.get(Math.floor(size / BLOCK))?.fill(0, size % BLOCK);
		this.size = size;
	}
	/** For `auditCfb`. */
	get audited() {
		const u8 = (at: number): number => this.blocks.get(Math.floor(at / BLOCK))?.[at % BLOCK] ?? 0;
		return { length: this.size, u8, u32: (at: number): number => (u8(at) | (u8(at + 1) << 8) | (u8(at + 2) << 16) | (u8(at + 3) << 24)) >>> 0 };
	}
}
