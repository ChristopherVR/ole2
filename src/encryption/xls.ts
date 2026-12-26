/**
 * Password protection of BIFF workbooks ([MS-XLS] 2.2.10, 2.4.117).
 *
 * Record headers stay readable, and so do a few whole records and the sheet
 * positions. Every stream counts its cipher position from its own start,
 * across the unencrypted bytes. The FILEPASS record exists only while a file
 * is protected, so adding or removing it moves the absolute positions stored
 * in BOUNDSHEET, INDEX and EXTSST.
 *
 * @module encryption/xls
 */

import { Ole2PasswordError, UnsupportedOle2EditError } from '../ole2-document-error.js';
import type { CompoundFileNode } from '../ole2-tree-write.js';
import { BlockCipher, openRc4, openXor, readRc4Header, type CipherParameters, type OfficeCipher } from './ciphers.js';

const FILEPASS = 0x002f;
const BOUNDSHEET = 0x0085;
const BOF = 0x0809;
/** The first record of a workbook; Excel 2, 3 and 4 have numbers of their own. */
const FIRST = [BOF, 0x0009, 0x0209, 0x0409];
const EOF = 0x000a;
const WRITEPROTECT = 0x0086;
const MSODRAWINGGROUP = 0x00eb;
const MSODRAWING = 0x00ec;
const BLOCK = 1024;
/** BOF (every version), FILEPASS, RRDHEAD, INTERFACEHDR, USREXCL, FILELOCK, RRDINFO. */
const PLAIN_RECORDS = new Set([0x0009, 0x0209, 0x0409, BOF, FILEPASS, 0x0138, 0x00e1, 0x0194, 0x0195, 0x0196]);
/** Storages whose streams hold BIFF records, and the shared-workbook history. */
const RECORD_STORAGES = ['_SX_DB_CUR', '_SX_DB'];
const REVISION_LOG = 'Revision Log';
/** Root entries [MS-XLS] 2.2.10 moves into the encryption stream under RC4 CryptoAPI. */
export const XLS_MOVED_ENTRY = /^(?:Ctls|List Data|XML|(?:MBD|LNK)[0-9A-F]{8})$/i;
/**
 * The password Excel itself uses, and tries without asking, for workbooks that
 * are write-protected but may be opened by anyone ([MS-XLS] behavior notes).
 */
export const EXCEL_DEFAULT_PASSWORD = 'VelvetSweatshop';

const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

interface FilePass {
	/** Record header offset and total size. */
	at: number;
	size: number;
	parameters: CipherParameters;
	open(password: string): OfficeCipher;
}

const malformed = (): never => {
	throw new Ole2PasswordError('unsupported-encryption', 'The FILEPASS record is not supported.');
};

/** The FILEPASS record of a workbook stream, or undefined for an unprotected one. */
export function readFilePass(stream: Uint8Array): FilePass | undefined {
	const view = viewOf(stream);
	for (let at = 0; at + 4 <= stream.length; ) {
		const op = view.getUint16(at, true), length = view.getUint16(at + 2, true);
		if (at === 0 && !FIRST.includes(op)) return undefined;
		if (at + 4 + length > stream.length || op === EOF) return undefined;
		if (op !== FILEPASS) {
			at += 4 + length;
			continue;
		}
		const data = stream.subarray(at + 4, at + 4 + length), dv = viewOf(data);
		// Excel 5.0/95 and earlier have XOR obfuscation only and no type field.
		if (length === 4 || (length === 6 && dv.getUint16(0, true) === 0)) {
			const key = dv.getUint16(length - 4, true), verifier = dv.getUint16(length - 2, true);
			return {
				at, size: 4 + length,
				parameters: { scheme: 'xor', keyBits: 16, encryptsProperties: false },
				open: (password) => openXor(key, verifier, password),
			};
		}
		if (length < 6 || dv.getUint16(0, true) !== 1) return malformed();
		const header = data.subarray(2);
		return {
			at, size: 4 + length,
			parameters: readRc4Header(header).parameters,
			open: (password) => openRc4(header, password),
		};
	}
	return undefined;
}

/** Apply a cipher to a stream of BIFF records. */
function cipherRecords(stream: Uint8Array, cipher: OfficeCipher, mode: 'encrypt' | 'decrypt'): Uint8Array {
	const view = viewOf(stream);
	const out = cipher instanceof BlockCipher ? cipher.stream(stream, BLOCK) : new Uint8Array(stream);
	const plain = (start: number, end: number) => out.set(stream.subarray(start, end), start);
	let at = 0;
	while (at + 4 <= stream.length) {
		const op = view.getUint16(at, true), length = view.getUint16(at + 2, true);
		const start = at + 4, end = start + length;
		if (end > stream.length) break;
		if (!(cipher instanceof BlockCipher))
			out.set(cipher.records(stream.subarray(start, end), (start + length) & 15, mode), start);
		plain(at, PLAIN_RECORDS.has(op) ? end : op === BOUNDSHEET ? Math.min(end, start + 4) : start);
		at = end;
	}
	if (mode === 'encrypt' && stream.subarray(at).some((byte) => byte !== 0))
		throw new UnsupportedOle2EditError('workbook-has-bytes-outside-records');
	plain(at, stream.length);
	return out;
}

/** Replace `size` bytes at `at` with `insert` and move the absolute positions behind them. */
function spliceRecord(stream: Uint8Array, at: number, size: number, insert: Uint8Array): Uint8Array {
	const delta = insert.length - size;
	const out = new Uint8Array(stream.length + delta);
	out.set(stream.subarray(0, at));
	out.set(insert, at);
	out.set(stream.subarray(at + size), at + insert.length);
	const view = viewOf(out);
	const shift = (offset: number, end: number) => {
		if (offset + 4 > end) return;
		const value = view.getUint32(offset, true);
		if (value >= at + size) view.setUint32(offset, value + delta, true);
	};
	const biff8 = out.length >= 6 && view.getUint16(4, true) === 0x0600;
	for (let pos = 0; pos + 4 <= out.length; ) {
		const op = view.getUint16(pos, true), start = pos + 4, end = start + view.getUint16(pos + 2, true);
		if (end > out.length) break;
		if (op === BOUNDSHEET) shift(start, end);
		// Index.ibXF, then the position of each DBCELL.
		else if (op === 0x020b) for (let i = start + (biff8 ? 12 : 8); i + 4 <= end; i += 4) shift(i, end);
		// ExtSST.rgISSTInf: position, offset in the record, reserved.
		else if (op === 0x00ff) for (let i = start + 2; i + 8 <= end; i += 8) shift(i, end);
		pos = end;
	}
	return out;
}

function hasRecord(stream: Uint8Array, ops: readonly number[]): boolean {
	const view = viewOf(stream);
	for (let at = 0; at + 4 <= stream.length; at += 4 + view.getUint16(at + 2, true))
		if (ops.includes(view.getUint16(at, true))) return true;
	return false;
}

/** Whether a BIFF8 workbook has shapes, pictures, charts, controls or comments. */
export const hasDrawings = (stream: Uint8Array): boolean => hasRecord(stream, [MSODRAWINGGROUP, MSODRAWING]);

function filePassRecord(cipher: OfficeCipher, biff8: boolean): Uint8Array {
	let data: Uint8Array;
	if (cipher instanceof BlockCipher) {
		data = new Uint8Array(2 + cipher.header.length);
		data[0] = 1;
		data.set(cipher.header, 2);
	} else {
		data = new Uint8Array(biff8 ? 6 : 4);
		viewOf(data).setUint16(data.length - 4, cipher.key, true);
		viewOf(data).setUint16(data.length - 2, cipher.verifier, true);
	}
	const out = new Uint8Array(4 + data.length);
	viewOf(out).setUint16(0, FILEPASS, true);
	viewOf(out).setUint16(2, data.length, true);
	out.set(data, 4);
	return out;
}

const isRecordStream = (node: CompoundFileNode): boolean =>
	node.data !== undefined &&
	(node.path.length === 1
		? node.path[0]!.toUpperCase() === REVISION_LOG.toUpperCase()
		: node.path.length === 2 && RECORD_STORAGES.includes(node.path[0]!.toUpperCase()));

function eachRecordStream(
	nodes: readonly CompoundFileNode[],
	cipher: OfficeCipher,
	mode: 'encrypt' | 'decrypt',
): void {
	for (const node of nodes) if (isRecordStream(node)) node.data = cipherRecords(node.data!, cipher, mode);
}

export function decryptXls(
	nodes: readonly CompoundFileNode[],
	workbook: CompoundFileNode,
	pass: FilePass,
	cipher: OfficeCipher,
): void {
	const plain = cipherRecords(workbook.data!, cipher, 'decrypt');
	workbook.data = spliceRecord(plain, pass.at, pass.size, new Uint8Array());
	eachRecordStream(nodes, cipher, 'decrypt');
}

export function encryptXls(
	nodes: readonly CompoundFileNode[],
	workbook: CompoundFileNode,
	cipher: OfficeCipher,
): void {
	const stream = workbook.data!, view = viewOf(stream);
	if (stream.length < 8 || view.getUint16(0, true) !== BOF)
		throw new UnsupportedOle2EditError('unsupported-workbook');
	const biff8 = view.getUint16(4, true) === 0x0600;
	if (!biff8 && cipher instanceof BlockCipher)
		throw new UnsupportedOle2EditError('excel-95-supports-xor-obfuscation-only');
	// Excel 16 reports every tested XOR-obfuscated workbook with drawings or comments as damaged.
	if (biff8 && !(cipher instanceof BlockCipher) && hasDrawings(stream))
		throw new UnsupportedOle2EditError('excel-rejects-xor-obfuscated-drawings; use another encryption scheme');
	let at = 4 + view.getUint16(2, true);
	if (at + 4 <= stream.length && view.getUint16(at, true) === WRITEPROTECT) at += 4 + view.getUint16(at + 2, true);
	if (at > stream.length) throw new UnsupportedOle2EditError('unsupported-workbook');
	workbook.data = cipherRecords(spliceRecord(stream, at, 0, filePassRecord(cipher, biff8)), cipher, 'encrypt');
	eachRecordStream(nodes, cipher, 'encrypt');
}
