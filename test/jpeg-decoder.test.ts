import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { bitmapFile } from '../src/chart-picture/bitmap.js';
import { decodeJpeg } from '../src/utils/jpeg-decoder.js';

/** Pictures of 20 by 12 pixels made with libjpeg (Pillow), and its pixels at (0, 0), (10, 6), (19, 3) and (5, 11). */
const samples: [string, string, number[][]][] = [
	['sequential', '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAA0JCgsKCA0LCgsODg0PEyAVExISEyccHhcgLikxMC4pLSwzOko+MzZGNywtQFdBRkxOUlNSMj5aYVpQYEpRUk//2wBDAQ4ODhMREyYVFSZPNS01T09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT0//wAARCAAMABQDASIAAhEBAxEB/8QAFgABAQEAAAAAAAAAAAAAAAAABQYA/8QAHxAAAQMDBQAAAAAAAAAAAAAAAAMEIgURIQECEjEy/8QAFgEBAQEAAAAAAAAAAAAAAAAABAUG/8QAHBEAAgICAwAAAAAAAAAAAAAAAAIBAwURBBMx/9oADAMBAAIRAxEAPwCSb0nqIo3o97RH2rZLERdq1SxElpdNnobg5J40TOyjR8mLpNqjw0iYT1QaNco+j//Z', [[0, 6, 0], [116, 126, 63], [221, 62, 56], [76, 209, 58]]],
	['progressive with restarts', '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAA0JCgsKCA0LCgsODg0PEyAVExISEyccHhcgLikxMC4pLSwzOko+MzZGNywtQFdBRkxOUlNSMj5aYVpQYEpRUk//2wBDAQ4ODhMREyYVFSZPNS01T09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT09PT0//wgARCAAMABQDASIAAhEBAxEB/8QAFwAAAwEAAAAAAAAAAAAAAAAAAAQFA//EABUBAQEAAAAAAAAAAAAAAAAAAAME/90ABAAB/9oADAMBAAIQAxAAAAGQ1QblL//QyLoNv//EABgQAAMBAQAAAAAAAAAAAAAAAAABAgMT/9oACAEBAAEFApyP/9CcT//R4n//0plH/9OZR//UUo//xAAXEQADAQAAAAAAAAAAAAAAAAAAAQQD/9oACAEDAQE/AcKWf//QVTP/xAAXEQADAQAAAAAAAAAAAAAAAAAAARIC/9oACAECAQE/AVuj/9CT/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQAGPwJ//9B//9F//9J//9N//9R//8QAGhABAAIDAQAAAAAAAAAAAAAAADFRARFhIf/aAAgBAQABPyHi/9Dg/9HHiH//0qj/06z/1NOH/9oADAMBAAIAAwAAABDX/9D7/8QAFhEBAQEAAAAAAAAAAAAAAAAAABEB/9oACAEDAQE/EMMf/9CF/8QAFxEBAAMAAAAAAAAAAAAAAAAAAAERMf/aAAgBAgEBPxCbT//Qq//EABcQAQEBAQAAAAAAAAAAAAAAAAARITH/2gAIAQEAAT8Q4H//0KQ//9Fn/9LGf//Twn//1IJ//9k=', [[0, 6, 0], [116, 126, 63], [221, 62, 56], [76, 209, 58]]],
	['four inks', '/9j/7gAOQWRvYmUAZAAAAAAA/9sAQwAQCwwODAoQDg0OEhEQExgoGhgWFhgxIyUdKDozPTw5Mzg3QEhcTkBEV0U3OFBtUVdfYmdoZz5NcXlwZHhcZWdj/8AAFAgADAAUBEMRAE0RAFkRAEsRAP/EABgAAQEBAQEAAAAAAAAAAAAAAAAGBAcF/8QAIxAAAQMBCQEBAAAAAAAAAAAAAAEDBRECBBIUFTNBUmIiQv/aAA4EQwBNAFkASwAAPwCUi+DwtB8EKy1jOgFhF8DQfBuZjsf5BU3faQaD4NlmDrZrhByaL4OiZNnqYY6yi0qCwi+Bk2epUxzDa0qgKm77SDJs9SjYujKtJ8g//9k=', [[2, 1, 0], [119, 121, 58], [227, 62, 57], [61, 218, 54]]],
	['grey', '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAA0JCgsKCA0LCgsODg0PEyAVExISEyccHhcgLikxMC4pLSwzOko+MzZGNywtQFdBRkxOUlNSMj5aYVpQYEpRUk//wAALCAAMABQBAREA/8QAFgABAQEAAAAAAAAAAAAAAAAABQQG/8QAHxAAAQMDBQAAAAAAAAAAAAAABAADIgURIQECEjEy/9oACAEBAAA/AMkPSeopQej3tFIbKNHyrxRmsRS4orWIpRsVnhpFf//Z', [[0, 0, 0], [116, 116, 116], [109, 109, 109], [152, 152, 152]]],
];
const bytes = (text: string): Uint8Array => Uint8Array.from(Buffer.from(text, 'base64'));

describe('JPEG pictures', () => {
	it.each(samples)('decodes a %s file as libjpeg does', (_name, text, expected) => {
		const { width, height, rgba } = decodeJpeg(bytes(text))!;
		expect([width, height]).toEqual([20, 12]);
		[[0, 0], [10, 6], [19, 3], [5, 11]].forEach(([x, y], i) => {
			const at = (y! * width + x!) * 4;
			expect(rgba[at + 3]).toBe(255);
			expected[i]!.forEach((value, c) => expect(Math.abs(rgba[at + c]! - value), `${x},${y}`).toBeLessThanOrEqual(3));
		});
	});

	it('keeps what a cut file still holds and refuses others', () => {
		const file = bytes(samples[1]![1]);
		expect(decodeJpeg(file.slice(0, file.length - 40))).toMatchObject({ width: 20, height: 12 });
		expect(decodeJpeg(file.slice(0, 200))).toBeUndefined();
		expect(decodeJpeg(new Uint8Array([0xff, 0xd8, 0xff]))).toBeUndefined();
		// Lossless and arithmetic-coded frames.
		const frame = file.findIndex((byte, i) => byte === 0xff && file[i + 1] === 0xc2);
		for (const kind of [0xc3, 0xc9]) expect(decodeJpeg(file.map((byte, i) => (i === frame + 1 ? kind : byte)))).toBeUndefined();
		// A size that would need gigabytes.
		expect(decodeJpeg(file.map((byte, i) => (i >= frame + 5 && i < frame + 9 ? 0xff : byte)))).toBeUndefined();
	});

	it('never throws for changed bytes', () => {
		const file = bytes(samples[1]![1]);
		for (let i = 2; i < file.length; i++) {
			const changed = file.slice();
			changed[i]! ^= 0x5a;
			expect(() => decodeJpeg(changed)).not.toThrow();
		}
	});

	it('becomes a bitmap of a metafile', () => {
		const file = new Uint8Array(readFileSync(new URL('./fixtures/doc/objects-input-b.jpg', import.meta.url)));
		expect(bitmapFile(file)).toMatchObject({ width: 80, height: 40 });
	});
});
