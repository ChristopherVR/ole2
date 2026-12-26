/**
 * The password of a VBA project ([MS-OVBA] 2.4.4) and the protection that goes
 * with it. A password is only ever compared with the one the caller gives:
 * nothing here finds out, removes or replaces a password the caller does not know.
 *
 * @module vba-password
 */

import { sha1 } from './utils/digests/sha1.js';
import { encodeVbaText } from './vba-codepage.js';
import { VbaError } from './vba-limits.js';
import type { VbaProject } from './vba-model.js';
import { decryptVbaData, encryptVbaData, readVbaProtection, unprotectedVbaProtection } from './vba-protection.js';

/** A project with a password has no CLSID of its own ([MS-OVBA] 2.3.1.2). */
const NIL = '{00000000-0000-0000-0000-000000000000}';
const HASH_BYTES = 29;
const KEY_BYTES = 4;
/** The editor cuts a longer one, so nobody could type it there. */
const MAX_PASSWORD = 31;
/** ProjectProtectionState with fVBEProtected, which the editor sets together with a password. */
const PROTECTED_BY_EDITOR = Uint8Array.of(4, 0, 0, 0);

/** What a project's password and lock should become. */
export interface VbaProtectionChange {
	/** The new password; omitted keeps the present one, and null removes it. */
	password?: string | null;
	/** Whether the editor shows the code only after the password; omitted keeps it. */
	lockForViewing?: boolean;
	/** The present password, which every change of a protected project needs. */
	currentPassword?: string;
}

function hashOf(password: string, key: Uint8Array, codePage: number): Uint8Array {
	const text = encodeVbaText(password, codePage);
	const bytes = new Uint8Array(text.length + key.length);
	bytes.set(text);
	bytes.set(key, text.length);
	return sha1(bytes);
}

/** [MS-OVBA] 2.4.4.2: zero bytes are stored as ones, with a bit for each byte that tells which. */
function encodeHash(key: Uint8Array, hash: Uint8Array): Uint8Array {
	const data = new Uint8Array(HASH_BYTES);
	data[0] = 0xff;
	let bits = 0;
	[...key, ...hash].forEach((byte, index) => {
		if (byte) bits |= 1 << index;
		data[4 + index] = byte || 1;
	});
	data[1] = bits & 0xff;
	data[2] = (bits >>> 8) & 0xff;
	data[3] = (bits >>> 16) & 0xff;
	return data;
}

function decodeHash(data: Uint8Array): { key: Uint8Array; hash: Uint8Array } | undefined {
	if (data.length !== HASH_BYTES || data[0] !== 0xff || data[HASH_BYTES - 1] !== 0) return undefined;
	const bits = data[1]! | (data[2]! << 8) | (data[3]! << 16);
	const all = data.slice(4, HASH_BYTES - 1).map((byte, index) => ((bits >>> index) & 1 ? byte : 0));
	return { key: all.subarray(0, KEY_BYTES), hash: all.subarray(KEY_BYTES) };
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
	let difference = a.length ^ b.length;
	for (let index = 0; index < a.length; index++) difference |= a[index]! ^ (b[index] ?? 0);
	return difference === 0;
}

/**
 * Whether `password` is the password of the project. A project without a password
 * matches only the empty one. Undefined when the stored value cannot be read.
 */
export function verifyVbaPassword(project: VbaProject, password: string): boolean | undefined {
	const { protection } = project;
	if (protection.passwordProtected === undefined) return undefined;
	if (!protection.passwordProtected) return password === '';
	const data = decryptVbaData(protection.dpb)!.data;
	const { codePage } = project.info;
	try {
		const stored = decodeHash(data);
		if (stored) return sameBytes(hashOf(password, stored.key, codePage), stored.hash);
		// [MS-OVBA] 2.4.4.1: older versions store the text itself, with a zero byte behind it.
		return data[data.length - 1] === 0 ? sameBytes(encodeVbaText(password, codePage), data.subarray(0, -1)) : undefined;
	} catch (error) {
		if (error instanceof VbaError && error.code === 'unencodable-text') return false;
		throw error;
	}
}

function randomBytes(length: number): Uint8Array {
	return globalThis.crypto.getRandomValues(new Uint8Array(length));
}

/** A new project CLSID with braces. */
export function randomVbaProjectId(): string {
	const hex = [...randomBytes(16)].map(byte => byte.toString(16).toUpperCase().padStart(2, '0')).join('');
	return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-A${hex.slice(17, 20)}-${hex.slice(20)}}`;
}

/**
 * Set, change or remove the password of a project, and lock it for viewing or
 * unlock it, as the Protection page of the editor's project properties does.
 * A protected project changes only when `currentPassword` is right.
 */
export function setVbaProtection(project: VbaProject, change: VbaProtectionChange): void {
	const { protection } = project;
	const { password, currentPassword } = change;
	// A value that cannot be read may hide a password, so it is not replaced either.
	const readable = protection.passwordProtected !== undefined && protection.visible !== undefined;
	if (!readable && (protection.cmg || protection.dpb || protection.gc)) {
		throw new VbaError('invalid-model', 'The protection of this project cannot be read');
	}
	if (protection.passwordProtected && verifyVbaPassword(project, currentPassword ?? '') !== true) {
		throw new VbaError('wrong-password', 'The current password of this project is missing or wrong');
	}
	if (password !== undefined && password !== null && (typeof password !== 'string' || !password || /[\0-\x1f]/.test(password) || encodeVbaText(password, project.info.codePage).length > MAX_PASSWORD)) {
		throw new VbaError('invalid-model', `A project password has 1 to ${MAX_PASSWORD} bytes in the code page of the project`);
	}
	const hidden = change.lockForViewing ?? protection.visible === false;
	const next = password === undefined && protection.passwordProtected ? currentPassword! : (password ?? undefined);
	const seed = (): number => randomBytes(1)[0]!;
	if (next === undefined) {
		const projectId = project.projectId === NIL && protection.passwordProtected ? randomVbaProjectId() : project.projectId;
		const open = unprotectedVbaProtection(projectId);
		project.projectId = projectId;
		project.protection = hidden ? readVbaProtection(open.cmg, open.dpb, encryptVbaData(Uint8Array.of(0), projectId, seed())) : open;
		return;
	}
	const key = randomBytes(KEY_BYTES);
	const data = encodeHash(key, hashOf(next, key, project.info.codePage));
	project.projectId = NIL;
	project.protection = readVbaProtection(
		encryptVbaData(PROTECTED_BY_EDITOR, NIL, seed()),
		encryptVbaData(data, NIL, seed()),
		encryptVbaData(Uint8Array.of(hidden ? 0 : 0xff), NIL, seed()),
	);
}
