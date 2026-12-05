import { describe, expect, it } from 'vitest';
import { decryptVbaData, encryptVbaData, readVbaProtection, unprotectedVbaProtection, vbaProjectKey } from '../src/vba-protection.js';

// [MS-OVBA] 3.1 PROJECT stream example values and their documented decryption.
const SPEC_ID = '{917DED54-440B-4FD1-A5C1-74ACF261E600}';
const SPEC = { cmg: '0705D8E3D8EDDBF1DBF1DBF1DBF1', dpb: '0E0CD1ECDFF4E7F5E7F5E7', gc: '1517CAF1D6F9D7F9D706' };

describe('[MS-OVBA] 2.4.3 data encryption', () => {
	it('derives the example ProjKey 0xDF from the project ID', () => {
		expect(vbaProjectKey(SPEC_ID)).toBe(0xdf);
	});

	it('decrypts the example CMG, DPB and GC values', () => {
		expect(decryptVbaData(SPEC.cmg)).toEqual({ seed: 0x07, version: 2, projectKey: 0xdf, data: new Uint8Array(4) });
		expect(decryptVbaData(SPEC.dpb)).toEqual({ seed: 0x0e, version: 2, projectKey: 0xdf, data: Uint8Array.of(0) });
		expect(decryptVbaData(SPEC.gc)).toEqual({ seed: 0x15, version: 2, projectKey: 0xdf, data: Uint8Array.of(0xff) });
	});

	it('re-encrypts the examples byte for byte from their seeds (ignored bytes 0x07)', () => {
		expect(encryptVbaData(new Uint8Array(4), SPEC_ID, 0x07)).toBe(SPEC.cmg);
		expect(encryptVbaData(Uint8Array.of(0), SPEC_ID, 0x0e)).toBe(SPEC.dpb);
		expect(encryptVbaData(Uint8Array.of(0xff), SPEC_ID, 0x15)).toBe(SPEC.gc);
	});

	it('round-trips arbitrary data for every seed', () => {
		const data = Uint8Array.from({ length: 29 }, (_, index) => (index * 37) & 0xff);
		for (let seed = 0; seed < 256; seed++) expect(decryptVbaData(encryptVbaData(data, SPEC_ID, seed))?.data).toEqual(data);
	});

	it('rejects malformed hex and inconsistent lengths', () => {
		expect(decryptVbaData('')).toBeUndefined();
		expect(decryptVbaData('XYZ')).toBeUndefined();
		expect(decryptVbaData(SPEC.cmg.slice(0, -2))).toBeUndefined();
		expect(decryptVbaData('00'.repeat(5000))).toBeUndefined();
	});
});

describe('protection summary', () => {
	it('reports the example project as unprotected and visible', () => {
		expect(readVbaProtection(SPEC.cmg, SPEC.dpb, SPEC.gc)).toMatchObject({ locked: false, protectionState: 0, passwordProtected: false, visible: true });
	});

	it('reports a password and a project locked for viewing without decoding the hash', () => {
		const hash = Uint8Array.from({ length: 29 }, (_, index) => index + 1);
		const protection = readVbaProtection(
			encryptVbaData(Uint8Array.of(7, 0, 0, 0), SPEC_ID, 3),
			encryptVbaData(hash, SPEC_ID, 4),
			encryptVbaData(Uint8Array.of(0), SPEC_ID, 5),
		);
		expect(protection).toMatchObject({ locked: true, protectionState: 7, passwordProtected: true, visible: false });
	});

	it('keeps undecodable values opaque and does not claim a state', () => {
		const protection = readVbaProtection('nonsense', '', 'AB');
		expect(protection).toEqual({ cmg: 'nonsense', dpb: '', gc: 'AB', locked: false });
	});

	it('builds unprotected values that decode as such', () => {
		expect(unprotectedVbaProtection(SPEC_ID)).toMatchObject({ locked: false, protectionState: 0, passwordProtected: false, visible: true });
	});
});
