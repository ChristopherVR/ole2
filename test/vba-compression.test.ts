import { describe, expect, it } from 'vitest';
import { compressVbaContainer, decompressVbaContainer } from '../src/vba-compression.js';
import { VbaError } from '../src/vba-limits.js';

const hex = (text: string) => Uint8Array.from(text.trim().split(/\s+/).map(value => Number.parseInt(value, 16)));
const ascii = (text: string) => Uint8Array.from(text, char => char.charCodeAt(0));

// Transcribed from [MS-OVBA] 3.2.1 to 3.2.3.
const EXAMPLES = [
	{
		name: '3.2.1 no compression',
		text: 'abcdefghijklmnopqrstuv.',
		compressed: `01 19 B0 00 61 62 63 64 65 66 67 68 00 69 6A 6B 6C
			6D 6E 6F 70 00 71 72 73 74 75 76 2E`,
	},
	{
		name: '3.2.2 normal compression',
		text: '#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa',
		compressed: `01 2F B0 00 23 61 61 61 62 63 64 65 82 66 00 70
			61 67 68 69 6A 01 38 08 61 6B 6C 00 20 6D 6E 6F
			70 06 71 02 70 04 00 72 73 74 75 76 10 77 78 79
			7A 00 2C`,
	},
	{
		name: '3.2.3 maximum compression',
		text: 'a'.repeat(73),
		compressed: '01 03 B0 02 61 45 00',
	},
];

describe('[MS-OVBA] 2.4.1 compression', () => {
	for (const example of EXAMPLES) {
		it(`compresses the ${example.name} example exactly`, () => {
			expect([...compressVbaContainer(ascii(example.text))]).toEqual([...hex(example.compressed)]);
		});
		it(`decompresses the ${example.name} example`, () => {
			expect(new TextDecoder().decode(decompressVbaContainer(hex(example.compressed)))).toBe(example.text);
		});
	}
});

const sample = (length: number, seed: number) => {
	// Deterministic text-like data with repeats, as module source has.
	const words = ['Dim ', 'As Long', 'End Sub', '\r\n', 'MsgBox "', 'x', 'If ', 'Then', ' = ', '1234'];
	const out: number[] = [];
	let state = seed;
	while (out.length < length) {
		state = (state * 1103515245 + 12345) >>> 0;
		const word = words[state % words.length]!;
		for (const char of word) out.push(state & 0x100 ? char.charCodeAt(0) : (state >>> 9) & 0xff);
	}
	return Uint8Array.from(out.slice(0, length));
};

describe('compression round trips', () => {
	it.each([0, 1, 2, 3, 4095, 4096, 4097, 8192, 20000])('round-trips %i bytes of mixed data', length => {
		const data = sample(length, length + 7);
		expect(decompressVbaContainer(compressVbaContainer(data))).toEqual(data);
	});

	it('encodes empty input as the bare signature byte', () => {
		expect([...compressVbaContainer(new Uint8Array())]).toEqual([0x01]);
		expect(decompressVbaContainer(Uint8Array.of(0x01))).toEqual(new Uint8Array());
	});

	it('stores an incompressible full chunk as a raw chunk', () => {
		let state = 1;
		const data = Uint8Array.from({ length: 4096 }, () => (state = (state * 48271) % 0x7fffffff) & 0xff);
		const compressed = compressVbaContainer(data);
		expect(compressed.length).toBe(1 + 2 + 4096);
		expect(compressed[1]! | (compressed[2]! << 8)).toBe(0x3fff);
		expect(decompressVbaContainer(compressed)).toEqual(data);
	});

	it('pads a short incompressible final chunk to 4096 bytes as the raw-chunk rule requires', () => {
		let state = 9;
		const random = Uint8Array.from({ length: 4096 + 3700 }, () => (state = (state * 48271) % 0x7fffffff) & 0xff);
		const decompressed = decompressVbaContainer(compressVbaContainer(random));
		expect(decompressed.length).toBe(8192);
		expect(decompressed.subarray(0, random.length)).toEqual(random);
		expect(decompressed.subarray(random.length).every(byte => byte === 0)).toBe(true);
	});

	it('uses the widest copy-token length field near a chunk start', () => {
		// After one byte the bit count is 4 (lengths up to 4098), so one token covers the other 4095 bytes.
		const run = new Uint8Array(4096).fill(0x61);
		const compressed = compressVbaContainer(run);
		expect([...compressed.subarray(0, 7)]).toEqual([0x01, 0x03, 0xb0, 0x02, 0x61, 0xfc, 0x0f]);
		expect(decompressVbaContainer(compressed)).toEqual(run);
	});
});

describe('malformed compressed containers', () => {
	const expectCode = (bytes: number[], code: string, maxBytes?: number) => {
		try {
			decompressVbaContainer(Uint8Array.from(bytes), maxBytes === undefined ? {} : { maxBytes });
			expect.unreachable('expected a VbaError');
		} catch (error) {
			expect(error).toBeInstanceOf(VbaError);
			expect((error as VbaError).code).toBe(code);
		}
	};
	it('rejects a wrong signature byte', () => expectCode([0x00, 0x03, 0xb0, 0x02, 0x61, 0x45, 0x00], 'malformed-compression'));
	it('rejects empty input', () => expectCode([], 'malformed-compression'));
	it('rejects a wrong chunk signature', () => expectCode([0x01, 0x03, 0x80, 0x02, 0x61, 0x45, 0x00], 'malformed-compression'));
	it('rejects a truncated chunk header', () => expectCode([0x01, 0x03], 'malformed-compression'));
	it('rejects a truncated copy token', () => expectCode([0x01, 0x02, 0xb0, 0x02, 0x61, 0x45], 'malformed-compression'));
	it('rejects a copy token that points before the chunk', () => expectCode([0x01, 0x01, 0xb0, 0x01, 0x45, 0x00], 'malformed-compression'));
	it('rejects a raw chunk with a short size', () => expectCode([0x01, 0x05, 0x30, 1, 2, 3, 4, 5, 6, 7], 'malformed-compression'));
	it('rejects a truncated raw chunk', () => expectCode([0x01, 0xff, 0x3f, 1, 2, 3], 'malformed-compression'));
	it('stops a decompression bomb at maxBytes', () => {
		// Each 7-byte chunk expands to 73 bytes; 1000 chunks would be 73,000 bytes.
		const bomb = [0x01];
		for (let index = 0; index < 1000; index++) bomb.push(0x03, 0xb0, 0x02, 0x61, 0x45, 0x00);
		expectCode(bomb, 'limit-exceeded', 10_000);
	});
});
