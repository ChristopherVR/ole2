/**
 * Password protection of PowerPoint presentations ([MS-PPT] 2.3.7).
 *
 * Every persist object is encrypted under its own identifier, except the
 * CryptSession10Container that holds the header. A protected file has exactly
 * one user edit, so both directions write the live objects as a single save.
 *
 * @module encryption/ppt
 */

import { Ole2PasswordError, UnsupportedOle2EditError } from '../ole2-document-error.js';
import type { CompoundFileNode } from '../ole2-tree-write.js';
import { buildPersistDirectory, type UserEditChain } from '../ppt/persist-directory.js';
import { cipherPictures } from '../ppt/rc4-cryptoapi-streams.js';
import { PptParseError } from '../ppt/record-stream.js';
import { HEADER_TOKEN_ENCRYPTED, HEADER_TOKEN_PLAIN, RT } from '../ppt/record-types.js';
import { record } from '../ppt/writer/byte-writer.js';
import { buildPersistDirectoryAtom } from '../ppt/writer/persist-writer.js';
import { openRc4, readRc4Header, type BlockCipher, type CipherParameters } from './ciphers.js';

const HEADER = 8;
const TOKEN = 12;
const CURRENT_EDIT = 16;
const PLAIN_EDIT = 28;
const MAX_PERSIST_ID = 0xffffe;
const MAX_STREAM = 0x7fffffff;

const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

export interface PptStreams<T> {
	document: T;
	user: T;
	pictures?: T;
}

export interface PptProtection {
	parameters: CipherParameters;
	open(password: string): BlockCipher;
	chain: UserEditChain;
	sessionId: number;
}

function readChain(document: Uint8Array, user: Uint8Array): { chain: UserEditChain; editOffset: number } | undefined {
	if (user.length < 20 || viewOf(user).getUint16(2, true) !== RT.CurrentUserAtom) return undefined;
	const editOffset = viewOf(user).getUint32(CURRENT_EDIT, true);
	try {
		return { chain: buildPersistDirectory(viewOf(document), editOffset), editOffset };
	} catch (error) {
		if (error instanceof PptParseError || error instanceof RangeError) return undefined;
		throw error;
	}
}

/** The encryption session of a presentation, or undefined for an unprotected or unreadable one. */
export function readPptProtection(document: Uint8Array, user: Uint8Array): PptProtection | undefined {
	const chain = readChain(document, user)?.chain;
	const sessionId = chain?.currentEdit.encryptSessionPersistIdRef;
	const marked = user.length >= 16 && viewOf(user).getUint32(TOKEN, true) === HEADER_TOKEN_ENCRYPTED;
	if (!chain || sessionId === undefined) {
		if (marked) throw new Ole2PasswordError('unsupported-encryption', 'The presentation has no readable encryption session.');
		return undefined;
	}
	const at = chain.directory.get(sessionId);
	const view = viewOf(document);
	const end = at === undefined ? 0 : at + HEADER + view.getUint32(at + 4, true);
	if (at === undefined || end > document.length || view.getUint16(at + 2, true) !== RT.CryptSession10Container)
		throw new Ole2PasswordError('unsupported-encryption', 'The presentation has no readable encryption session.');
	const header = document.subarray(at + HEADER, end);
	return { parameters: readRc4Header(header).parameters, open: (password) => openRc4(header, password), chain, sessionId };
}

/** Write objects as one save: the objects, the directory and the user edit. */
function writeSave(
	streams: PptStreams<CompoundFileNode>,
	objects: ReadonlyArray<readonly [number, Uint8Array]>,
	editOffset: number,
	session: { id: number } | undefined,
): void {
	const offsets: Array<[number, number]> = [];
	let length = 0;
	for (const [id, bytes] of objects) {
		offsets.push([id, length]);
		length += bytes.length;
	}
	const directory = buildPersistDirectoryAtom(offsets.sort((a, b) => a[0] - b[0]));
	const size = HEADER + PLAIN_EDIT + (session ? 4 : 0);
	if (length + directory.length + size > MAX_STREAM) throw new UnsupportedOle2EditError('presentation-too-large');
	const out = new Uint8Array(length + directory.length + size);
	let at = 0;
	for (const [, bytes] of objects) {
		out.set(bytes, at);
		at += bytes.length;
	}
	out.set(directory, at);
	const edit = at + directory.length;
	// lastSlideIdRef, version, docPersistIdRef and lastView carry over.
	out.set(streams.document.data!.subarray(editOffset, editOffset + HEADER + PLAIN_EDIT), edit);
	const view = viewOf(out);
	view.setUint32(edit + 4, size - HEADER, true);
	view.setUint32(edit + 16, 0, true);
	view.setUint32(edit + 20, at, true);
	if (session) {
		view.setUint32(edit + 28, Math.max(view.getUint32(edit + 28, true), session.id), true);
		view.setUint32(edit + 36, session.id, true);
	}
	streams.document.data = out;
	const user = new Uint8Array(streams.user.data!);
	viewOf(user).setUint32(TOKEN, session ? HEADER_TOKEN_ENCRYPTED : HEADER_TOKEN_PLAIN, true);
	viewOf(user).setUint32(CURRENT_EDIT, edit, true);
	streams.user.data = user;
}

const byOffset = (chain: UserEditChain): Array<[number, number]> => [...chain.directory].sort((a, b) => a[1] - b[1]);

export function decryptPpt(streams: PptStreams<CompoundFileNode>, protection: PptProtection, cipher: BlockCipher): void {
	const stream = streams.document.data!;
	const objects: Array<[number, Uint8Array]> = [];
	let previous = 0;
	for (const [id, offset] of byOffset(protection.chain)) {
		if (id === protection.sessionId) continue;
		const header = cipher.block(stream.subarray(offset, offset + HEADER), id);
		const end = offset + HEADER + viewOf(header).getUint32(4, true);
		if (offset < previous || end > stream.length)
			throw new Ole2PasswordError('unsupported-encryption', 'The encrypted presentation has overlapping or truncated objects.');
		previous = end;
		objects.push([id, cipher.block(stream.subarray(offset, end), id)]);
	}
	writeSave(streams, objects, viewOf(streams.user.data!).getUint32(CURRENT_EDIT, true), undefined);
	if (streams.pictures?.data) streams.pictures.data = cipherPictures(streams.pictures.data, cipher.key(0), 'decrypt').bytes;
}

export function encryptPpt(streams: PptStreams<CompoundFileNode>, cipher: BlockCipher): void {
	const stream = streams.document.data!, view = viewOf(stream);
	const read = readChain(stream, streams.user.data!);
	if (!read || read.chain.currentEdit.encryptSessionPersistIdRef !== undefined)
		throw new UnsupportedOle2EditError('unsupported-presentation');
	const { chain, editOffset } = read;
	const objects: Array<[number, Uint8Array]> = [];
	let total = 0, highest = view.getUint32(editOffset + 28, true);
	for (const [id, offset] of byOffset(chain)) {
		const end = offset + HEADER + view.getUint32(offset + 4, true);
		total += end - offset;
		if (end > stream.length || total > MAX_STREAM) throw new UnsupportedOle2EditError('unsupported-presentation');
		highest = Math.max(highest, id);
		objects.push([id, cipher.block(stream.subarray(offset, end), id)]);
	}
	const id = highest + 1;
	if (id > MAX_PERSIST_ID) throw new UnsupportedOle2EditError('too-many-persist-objects');
	objects.push([id, record(RT.CryptSession10Container, cipher.header, 0, true)]);
	writeSave(streams, objects, editOffset, { id });
	if (streams.pictures?.data) {
		const pictures = cipherPictures(streams.pictures.data, cipher.key(0), 'encrypt');
		// The walk stops at a gap; pictures behind one must not stay readable.
		if (streams.pictures.data.subarray(pictures.end).some((byte) => byte !== 0))
			throw new UnsupportedOle2EditError('pictures-stream-has-gaps');
		streams.pictures.data = pictures.bytes;
	}
}
