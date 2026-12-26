import { describe, expect, it } from 'vitest';

import { decodeJpeg } from '../src/utils/jpeg-decoder.js';

/** Pictures of 24 by 20 pixels written by Pillow 12.3, and what Pillow reads at some places. */
const PICTURES: Readonly<Record<string, { readonly file: string; readonly pixels: readonly (readonly [number, number, string])[] }>> = {
	baseline: {
		file: '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCAAUABgDAREAAhEBAxEB/8QAFwABAQEBAAAAAAAAAAAAAAAACAcJBP/EACQQAAEBBAsAAAAAAAAAAAAAAAAFBiIjoQQWGDEyZGajpeLj/8QAGgEAAQUBAAAAAAAAAAAAAAAACAQFBgcJCv/EACURAAECAwcFAAAAAAAAAAAAAAADBQQXITFhZaKj4uMCFlFjZP/aAAwDAQACEQMRAD8AihRRpqWsbzn9DwksThhyCYWj7zWJtc7KnHXbJbvUlshMT0eUap94ZrcRpRY01hxnsD52l78u4BiXP15N4YElibochetH3hRtrnZUJxpSUcbzAFE1BokpVGdcKPWW6/IgbYhSlT//2Q==',
		pixels: [[2, 2, 'FB140A'], [12, 3, '14C827'], [3, 16, '1E29DD'], [12, 17, 'F0F0F0'], [20, 10, '9F6559'], [23, 19, 'B7BD59']],
	},
	progressive: {
		file: '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wgARCAAUABgDAREAAhEBAxEB/8QAFwABAQEBAAAAAAAAAAAAAAAABwYDCP/EABkBAAMBAQEAAAAAAAAAAAAAAAQGBwUICf/dAAQAAv/aAAwDAQACEAMQAAABiUTpq2H8/v/QOyaVjri//9FKXUswIqX/0iG9YnecF2//07BHH//EABoQAAICAwAAAAAAAAAAAAAAAAADBBACFBb/2gAIAQEAAQUCr//QVCN0/9HjRUI//9Kv/9NSsT//xAAfEQACAQIHAAAAAAAAAAAAAAAABBACFgNjZKGi4eL/2gAIAQMBAT8Bj//QWZL903Pyf//RtzN27FmT/9KP/9NbEqP/xAAgEQACAQEJAAAAAAAAAAAAAAAAAgMQARUWYmShouHi/9oACAECAQE/Aaf/0HnMBanh6P/RunPt2POf/9Kn/9N3tP/EABsQAAIBBQAAAAAAAAAAAAAAAAAQMTI0oaPh/9oACAEBAAY/Al//0IKMn//RvNfSD//SX//TP//EABkQAAMAAwAAAAAAAAAAAAAAAAAQITHw8f/aAAgBAQABPyFf/9DGNuD/0Ve//9Jf/9OSH//aAAwDAQACAAMAAAAQ7//Q8//R4//S8//TP//EABcRAAMBAAAAAAAAAAAAAAAAAAAQITH/2gAIAQMBAT8QX//Qxq3/0R8af//SX//Tgp//xAAXEQADAQAAAAAAAAAAAAAAAAAAEGFR/9oACAECAQE/EF//0Krf/9Eyp//SX//T0n//xAAYEAACAwAAAAAAAAAAAAAAAAAAEDHB8f/aAAgBAQABPxBf/9DATf/RKgof/9Jf/9Mb/9k=',
		pixels: [[2, 2, 'FB140A'], [12, 3, '14C827'], [3, 16, '1E29DD'], [12, 17, 'F0F0F0'], [20, 10, '9F6559'], [23, 19, 'B7BD59']],
	},
	halfColour: {
		file: '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCAAUABgDASIAAhEBAxEB/8QAFwABAAMAAAAAAAAAAAAAAAAAAAcICf/EACQQAQABAQUJAAAAAAAAAAAAAAAFBgQWIiOhGDEyZGajpeLj/8QAFwEAAwEAAAAAAAAAAAAAAAAABQYIB//EAC0RAAADBgQCCwAAAAAAAAAAAAACEQEFBhITMQMEISIHFBUWIzNCRFGBg8HC/9oADAMBAAIRAxEAPwCFE1q2X25Lu+rSjY06w8Z9iA+YDiJzU+ey0k6pvw2qiLYzfVlwwcf3nlI+6L6tnr0K0+jSSz0pe8YVVlNZUTVFYM44mieHL0E+xNE7svQNGK/t9xrbvibsGbhU5vMCkuKfkvk/Aml2+P2+xTSJirNhwAIOxTGnuDzvOagzUf/Z',
		pixels: [[2, 2, 'F6160A'], [12, 3, '18C626'], [3, 16, '1D29DD'], [12, 17, 'F0F0F2'], [20, 10, 'A2635A'], [23, 19, 'BBB962']],
	},
	grey: {
		file: '/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/wAALCAAUABgBAREA/8QAFwABAQEBAAAAAAAAAAAAAAAACAcJBP/EACQQAAEBBAsAAAAAAAAAAAAAAAAFBiIjoQQWGDEyZGajpeLj/9oACAEBAAA/AIoWsPCSxOGHI467ZLd6mlFjTWHGewYElibocgnG8wNElKozrh//2Q==',
		pixels: [[2, 2, '585858'], [12, 3, '808080'], [3, 16, '3A3A3A'], [12, 17, 'F0F0F0'], [20, 10, '757575'], [23, 19, 'B0B0B0']],
	},
	ink: {
		file: '/9j/7gAOQWRvYmUAZAAAAAAA/9sAQwADAgIDAgIDAwMDBAMDBAUIBQUEBAUKBwcGCAwKDAwLCgsLDQ4SEA0OEQ4LCxAWEBETFBUVFQwPFxgWFBgSFBUU/8AAFAgAFAAYBEMRAE0RAFkRAEsRAP/EABsAAAICAwEAAAAAAAAAAAAAAAAJBwgEBgoF/8QAJxABAAACCQMFAAAAAAAAAAAAABlnBxYXQ2OBoabkBFNkZaKj4eL/2gAOBEMATQBZAEsAAD8AaKW+WIam5mj4EoA2uja6yJHskwdFhg1SMfKLcvEYVW/J9n2kKEFNnbfLDxIOE3dtcs/qzb1H4P0kOErNXbvKCRqNrrIueyTB0V6BV6m5rQdGDoWbsFH6NrrJWWrXQdom8P/Z',
		pixels: [[2, 2, 'FA140A'], [12, 3, '14C828'], [3, 16, '1E28DC'], [12, 17, 'F0F0F0'], [20, 10, 'A1645A'], [23, 19, 'B8BD5A']],
	},
};
const bytes = (value: string): Uint8Array => new Uint8Array(Buffer.from(value, 'base64'));

describe('JPEG pixels', () => {
	it.each(Object.entries(PICTURES))('reads a %s file like Pillow', (name, { file, pixels }) => {
		const image = decodeJpeg(bytes(file))!;
		expect([image.width, image.height, image.rgba.length]).toEqual([24, 20, 24 * 20 * 4]);
		// Pillow smooths colour that is stored at half the size; this decoder repeats it.
		const near = name === 'halfColour' ? 8 : 4;
		for (const [x, y, color] of pixels) {
			const at = (y * 24 + x) * 4;
			[...Buffer.from(color, 'hex')].forEach((value, i) => expect(Math.abs(image.rgba[at + i]! - value)).toBeLessThanOrEqual(near));
			expect(image.rgba[at + 3]).toBe(255);
		}
	});
	it('gives nothing for damaged files and other formats', () => {
		const file = bytes(PICTURES.baseline!.file);
		expect(decodeJpeg(new Uint8Array(0))).toBeUndefined();
		expect(decodeJpeg(Uint8Array.of(0x89, 0x50, 0x4e, 0x47))).toBeUndefined();
		expect(decodeJpeg(file.subarray(0, 100))).toBeUndefined();
		const frame = file.findIndex((byte, i) => byte === 0xff && file[i + 1] === 0xc0);
		const huge = file.slice();
		huge.set([0xff, 0xff, 0xff, 0xff], frame + 5);
		expect(decodeJpeg(huge)).toBeUndefined();
		const arithmetic = file.slice();
		arithmetic[frame + 1] = 0xc9;
		expect(decodeJpeg(arithmetic)).toBeUndefined();
	});
	it('never throws for changed bytes', () => {
		const file = bytes(PICTURES.progressive!.file);
		for (let i = 2; i < file.length; i++) {
			const changed = file.slice();
			changed[i]! ^= 0x5a;
			expect(() => decodeJpeg(changed)).not.toThrow();
		}
	});
});
