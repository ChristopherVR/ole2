import { createHash } from 'node:crypto';
import { describe, expect, it } from 'vitest';
import { createVbaProject, decodeVbaText, encodeVbaText, isVbaCodePageSupported, readVbaProject, writeVbaProject } from '../src/vba.js';

const page = 1361;
const lone = [0xd4, 0xd5, 0xd6, 0xd7, 0xdf, 0xfa, 0xfb, 0xfc, 0xfd, 0xfe, 0xff];

describe('Korean Johab', () => {
	it('decodes every pair of bytes as Windows does', () => {
		// SHA-256 over what MultiByteToWideChar gives for page 1361, with U+FFFD where it refuses.
		const hash = createHash('sha256');
		for (let lead = 0x84; lead < 0xfa; lead++)
			if (!lone.includes(lead))
				for (let trail = 0; trail < 256; trail++) hash.update(decodeVbaText(Uint8Array.of(lead, trail), page)[0]!, 'utf16le');
		expect(hash.digest('hex')).toBe('34dd35429674696d853376863611b2177b5ad94abea9e1b5681770b471fbf0b1');
	});

	it('encodes what it decodes', () => {
		const text = '한글 뷁 가힣 漢字 韓國 ㎏ → ☆ \u1100\u1161\u11a8 A\\1';
		expect(isVbaCodePageSupported(page)).toBe(true);
		expect(decodeVbaText(encodeVbaText(text, page), page)).toBe(text);
		expect([...encodeVbaText('한글', page)]).toEqual([0xd0, 0x65, 0x8b, 0x69]);
		let count = 0;
		for (let code = 0xac00; code < 0xd7a4; code++) if (encodeVbaText(String.fromCharCode(code), page).length === 2) count++;
		expect(count).toBe(11172);
		const all = Uint8Array.from(lone);
		expect(encodeVbaText(decodeVbaText(all, page), page)).toEqual(all);
		expect(() => encodeVbaText('é', page)).toThrow('U+E9');
	});

	it('keeps ASCII after damaged bytes', () => {
		expect(decodeVbaText(Uint8Array.of(0x88, 0x0d, 0x0a, 0x88), page)).toBe('\ufffd\r\n\ufffd');
	});

	it('keeps a project of this page', () => {
		const project = createVbaProject({ host: 'excel', codePage: page, name: '계산' });
		project.modules[0]!.source += "' 합계\r\n";
		const read = readVbaProject(writeVbaProject(project));
		expect(read.info).toMatchObject({ codePage: page, name: '계산' });
		expect(read.modules[0]!.source).toContain('합계');
		expect(read.report?.diagnostics).toEqual([]);
	});
});
