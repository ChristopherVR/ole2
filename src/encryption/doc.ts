/**
 * Password protection of Word documents ([MS-DOC] 2.2.6).
 *
 * The WordDocument stream (after its first 68 bytes), the table stream and the
 * Data stream are encrypted. The RC4 schemes keep their header at the start of
 * the table stream; every structure in that stream is addressed from the FIB,
 * so the space is made by moving those addresses.
 *
 * @module encryption/doc
 */

import { UnsupportedOle2EditError } from '../ole2-document-error.js';
import type { CompoundFileNode } from '../ole2-tree-write.js';
import { BlockCipher, openRc4, openXor, readRc4Header, type CipherParameters, type OfficeCipher } from './ciphers.js';
import { Ole2PasswordError } from '../ole2-document-error.js';

const BLOCK = 512;
const PLAIN_FIB = 68;
const FLAGS = 0x0a;
const L_KEY = 0x0e;
const ENCRYPTED = 0x0100;
const OBFUSCATED = 0x8000;
const PN_NEXT = 0x08;
const FC_LCB = 0x9a;
/** FibRgFcLcb pairs that are not table stream positions: undo data and a FILETIME ([MS-DOC] 2.5.6, 2.5.8). */
const NOT_TABLE = new Set([77, 78, 79, 87, 119]);

const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

/** The streams a document's password protects. */
export interface DocStreams<T> {
	word: T;
	table: T;
	data?: T;
}
/** Name of the table stream this document uses. */
export const docTableName = (word: Uint8Array): string => (viewOf(word).getUint16(FLAGS, true) & 0x0200 ? '1Table' : '0Table');

export const isEncryptedDoc = (word: Uint8Array): boolean =>
	word.length >= PLAIN_FIB && viewOf(word).getUint16(0, true) === 0xa5ec && (viewOf(word).getUint16(FLAGS, true) & ENCRYPTED) !== 0;

export interface DocProtection {
	parameters: CipherParameters;
	open(password: string): OfficeCipher;
}

export function readDocProtection(word: Uint8Array, table: Uint8Array | undefined): DocProtection {
	const view = viewOf(word), key = view.getUint32(L_KEY, true);
	if (view.getUint16(FLAGS, true) & OBFUSCATED)
		return {
			parameters: { scheme: 'xor', keyBits: 16, encryptsProperties: false },
			open: (password) => openXor(key >>> 16, key & 0xffff, password, true),
		};
	if (!table || key > table.length)
		throw new Ole2PasswordError('unsupported-encryption', 'The document has no readable encryption header.');
	const header = table.subarray(0, key);
	return { parameters: readRc4Header(header).parameters, open: (password) => openRc4(header, password) };
}

function cipherStreams(streams: DocStreams<CompoundFileNode>, cipher: OfficeCipher): void {
	const apply = (bytes: Uint8Array): Uint8Array =>
		cipher instanceof BlockCipher ? cipher.stream(bytes, BLOCK) : cipher.stream(bytes);
	const word = apply(streams.word.data!);
	word.set(streams.word.data!.subarray(0, PLAIN_FIB));
	streams.word.data = word;
	streams.table.data = apply(streams.table.data!);
	if (streams.data?.data) streams.data.data = apply(streams.data.data);
}

/** Start of the FIB of the AutoText entries of a template, which is encrypted with the text; undefined without one. */
function secondFib(word: Uint8Array): number | undefined {
	const view = viewOf(word), at = view.getUint16(PN_NEXT, true) * 512;
	return at && at + FC_LCB <= word.length && view.getUint16(at, true) === 0xa5ec ? at : undefined;
}

function setProtection(word: Uint8Array, flags: number, key: number, fib = 0): void {
	const view = viewOf(word);
	view.setUint16(fib + FLAGS, (view.getUint16(fib + FLAGS, true) & ~(ENCRYPTED | OBFUSCATED)) | flags, true);
	view.setUint32(fib + L_KEY, key, true);
}

/** Decrypt in place. The header's space in the table stream stays, zeroed, so nothing moves. */
export function decryptDoc(streams: DocStreams<CompoundFileNode>, cipher: OfficeCipher): void {
	cipherStreams(streams, cipher);
	if (cipher instanceof BlockCipher) streams.table.data!.fill(0, 0, cipher.header.length);
	const word = streams.word.data!, second = secondFib(word);
	setProtection(word, 0, 0);
	if (second !== undefined) setProtection(word, 0, 0, second);
}

/** Make the first `size` bytes of the table stream free, moving its contents when they are in use. */
function reserveHeader(streams: DocStreams<CompoundFileNode>, size: number): void {
	const word = streams.word.data!, table = streams.table.data!, view = viewOf(word);
	const refuse = (): never => {
		throw new UnsupportedOle2EditError('unsupported-document-layout');
	};
	const used: number[] = [];
	let first = table.length;
	const second = secondFib(word);
	if (second === undefined && view.getUint16(PN_NEXT, true) !== 0) refuse();
	for (const fib of second === undefined ? [0] : [0, second]) {
		const pairs = fib + FC_LCB;
		if (word.length < pairs || view.getUint16(fib + 0x20, true) !== 14 || view.getUint16(fib + 0x3e, true) !== 22) refuse();
		const count = view.getUint16(pairs - 2, true);
		if (pairs + count * 8 > word.length) refuse();
		for (let i = 0; i < count; i++) {
			const at = pairs + i * 8;
			if (NOT_TABLE.has(i) || view.getUint32(at + 4, true) === 0) continue;
			used.push(at);
			first = Math.min(first, view.getUint32(at, true));
		}
	}
	if (first >= size) return;
	const moved = new Uint8Array(table.length + size);
	moved.set(table, size);
	streams.table.data = moved;
	for (const at of used) view.setUint32(at, view.getUint32(at, true) + size, true);
}

export function encryptDoc(streams: DocStreams<CompoundFileNode>, cipher: OfficeCipher): void {
	streams.word.data = new Uint8Array(streams.word.data!);
	const second = secondFib(streams.word.data);
	if (!(cipher instanceof BlockCipher)) {
		const key = ((cipher.key << 16) | cipher.verifier) >>> 0;
		if (second !== undefined) setProtection(streams.word.data, ENCRYPTED | OBFUSCATED, key, second);
		cipherStreams(streams, cipher);
		setProtection(streams.word.data!, ENCRYPTED | OBFUSCATED, key);
		return;
	}
	reserveHeader(streams, cipher.header.length);
	if (second !== undefined) setProtection(streams.word.data, ENCRYPTED, cipher.header.length, second);
	cipherStreams(streams, cipher);
	streams.table.data!.set(cipher.header);
	setProtection(streams.word.data!, ENCRYPTED, cipher.header.length);
}
