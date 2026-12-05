/**
 * [MS-OVBA] 2.4.3 Data Encryption, the reversible obfuscation of the
 * PROJECT stream's CMG, DPB and GC values, and the protection summary read
 * from them. This only reports whether a project is protected; a password
 * hash ([MS-OVBA] 2.4.4) is kept opaque and is never attacked.
 *
 * @module vba-protection
 */

/** Decoded content of an [MS-OVBA] 2.4.3.1 Encrypted Data Structure. */
export interface VbaEncryptedData {
	readonly seed: number;
	readonly version: number;
	readonly projectKey: number;
	readonly data: Uint8Array;
}

/** Protection state the PROJECT stream reports. Undefined fields could not be decoded. */
export interface VbaProtection {
	/** Opaque CMG, DPB and GC hex values, written back verbatim. */
	readonly cmg: string;
	readonly dpb: string;
	readonly gc: string;
	/** [MS-OVBA] 2.3.1.15 ProjectProtectionState bits (fUserProtection 1, fFileProtection 2, fVBEProtection 4). */
	readonly protectionState?: number;
	/** True when the project has a password ([MS-OVBA] 2.3.1.16 data other than a single zero byte). */
	readonly passwordProtected?: boolean;
	/** False when the project is locked for viewing ([MS-OVBA] 2.3.1.17 state 0x00). */
	readonly visible?: boolean;
	/** True when the project is password protected, locked for viewing or has protection bits set. */
	readonly locked: boolean;
}

const MAX_ENCRYPTED_BYTES = 4096;

function hexBytes(text: string): Uint8Array | undefined {
	if (text.length % 2 || text.length > MAX_ENCRYPTED_BYTES * 2 || !/^[0-9A-Fa-f]*$/.test(text)) return undefined;
	const out = new Uint8Array(text.length / 2);
	for (let index = 0; index < out.length; index++) out[index] = Number.parseInt(text.slice(index * 2, index * 2 + 2), 16);
	return out;
}

/** [MS-OVBA] 2.4.3.3 Decryption of a hex-encoded value; undefined when it is malformed. */
export function decryptVbaData(hex: string): VbaEncryptedData | undefined {
	const bytes = hexBytes(hex);
	if (!bytes || bytes.length < 7) return undefined;
	const seed = bytes[0]!;
	const versionEnc = bytes[1]!;
	const projKeyEnc = bytes[2]!;
	const version = seed ^ versionEnc;
	const projectKey = seed ^ projKeyEnc;
	let unencrypted1 = projectKey;
	let encrypted1 = projKeyEnc;
	let encrypted2 = versionEnc;
	let at = 3;
	const next = (): number | undefined => {
		if (at >= bytes.length) return undefined;
		const byteEnc = bytes[at++]!;
		const byte = (byteEnc ^ ((encrypted2 + unencrypted1) & 0xff)) & 0xff;
		encrypted2 = encrypted1;
		encrypted1 = byteEnc;
		unencrypted1 = byte;
		return byte;
	};
	const ignored = (seed & 6) / 2;
	for (let index = 0; index < ignored; index++) if (next() === undefined) return undefined;
	let length = 0;
	for (let index = 0; index < 4; index++) {
		const byte = next();
		if (byte === undefined) return undefined;
		length += byte * 2 ** (8 * index);
	}
	if (length !== bytes.length - at) return undefined;
	const data = new Uint8Array(length);
	for (let index = 0; index < length; index++) data[index] = next()!;
	return { seed, version, projectKey, data };
}

/** [MS-OVBA] 2.4.3.2 ProjKey: the byte sum of the ProjectCLSID text (with braces). */
export function vbaProjectKey(projectClsid: string): number {
	let key = 0;
	for (let index = 0; index < projectClsid.length; index++) key = (key + (projectClsid.charCodeAt(index) & 0xff)) & 0xff;
	return key;
}

/**
 * [MS-OVBA] 2.4.3.2 Encryption, returned as the upper-case hex text the
 * PROJECT stream stores. The ignored bytes are 0x07, as in the examples.
 */
export function encryptVbaData(data: Uint8Array, projectClsid: string, seed: number): string {
	const out: number[] = [];
	const s = seed & 0xff;
	const projectKey = vbaProjectKey(projectClsid);
	const versionEnc = s ^ 2;
	const projKeyEnc = s ^ projectKey;
	out.push(s, versionEnc, projKeyEnc);
	let unencrypted1 = projectKey;
	let encrypted1 = projKeyEnc;
	let encrypted2 = versionEnc;
	const put = (byte: number) => {
		const byteEnc = (byte ^ ((encrypted2 + unencrypted1) & 0xff)) & 0xff;
		out.push(byteEnc);
		encrypted2 = encrypted1;
		encrypted1 = byteEnc;
		unencrypted1 = byte;
	};
	for (let index = 0; index < (s & 6) / 2; index++) put(0x07);
	for (let index = 0; index < 4; index++) put(Math.floor(data.length / 2 ** (8 * index)) & 0xff);
	for (const byte of data) put(byte);
	return out.map(byte => byte.toString(16).toUpperCase().padStart(2, '0')).join('');
}

/** Summarise the CMG, DPB and GC values of a PROJECT stream. */
export function readVbaProtection(cmg: string, dpb: string, gc: string): VbaProtection {
	const state = decryptVbaData(cmg);
	const password = decryptVbaData(dpb);
	const visibility = decryptVbaData(gc);
	const protectionState =
		state && state.data.length === 4
			? (state.data[0]! | (state.data[1]! << 8) | (state.data[2]! << 16) | (state.data[3]! << 24)) >>> 0
			: undefined;
	const passwordProtected = password ? !(password.data.length === 1 && password.data[0] === 0) : undefined;
	const visible = visibility && visibility.data.length === 1 ? visibility.data[0] !== 0 : undefined;
	const locked =
		passwordProtected === true || visible === false || (protectionState !== undefined && protectionState !== 0);
	return {
		cmg, dpb, gc, locked,
		...(protectionState === undefined ? {} : { protectionState }),
		...(passwordProtected === undefined ? {} : { passwordProtected }),
		...(visible === undefined ? {} : { visible }),
	};
}

/** Protection values of an unprotected, visible project with no password. */
export function unprotectedVbaProtection(projectClsid: string): VbaProtection {
	const key = vbaProjectKey(projectClsid);
	// Seeds vary with the project so equal fields do not share ciphertext; any seed is valid.
	const cmg = encryptVbaData(new Uint8Array(4), projectClsid, (key + 0x17) & 0xff);
	const dpb = encryptVbaData(new Uint8Array(1), projectClsid, (key + 0x2e) & 0xff);
	const gc = encryptVbaData(Uint8Array.of(0xff), projectClsid, (key + 0x45) & 0xff);
	return readVbaProtection(cmg, dpb, gc);
}
