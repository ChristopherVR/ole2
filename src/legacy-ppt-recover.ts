/**
 * Makes a damaged presentation open again when only its save history is
 * broken: the pointer to the last save, or the records that lead to it. The
 * slides, masters and pictures themselves stay byte for byte as they are.
 *
 * @module legacy-ppt-recover
 */

import { CfbDocument } from './cfb-document.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { readPptSlideTexts, PptTextError } from './legacy-ppt-text.js';
import { HEADER_TOKEN_ENCRYPTED, RT } from './legacy-ppt-record-types.js';
import { buildCurrentUserStream } from './ppt/writer/current-user-writer.js';
import { buildPersistDirectoryAtom, buildUserEditAtom } from './ppt/writer/persist-writer.js';

/**
 * `intact`: nothing had to change. `save`: a save that is still complete is the current one again.
 * `directories`: no save was, and a new one was made from the lists of objects that the saves left.
 */
export type PptRecoveryMode = 'intact' | 'save' | 'directories';
export interface PptRecovery {
	readonly mode: PptRecoveryMode;
	/** A file that `parsePpt` and PowerPoint open. */
	readonly data: Uint8Array;
	/** Number of later saves that could not be used, so that their changes are lost. Only with `save`. */
	readonly skippedSaves: number;
	/** Why stricter ways did not work. */
	readonly diagnostics: readonly string[];
}
interface Top {
	type: number;
	at: number;
	end: number;
}
const DOCUMENT = 'PowerPoint Document';
const CURRENT_USER = 'Current User';
/** A file with more broken saves than this is given up. */
const MAX_TRIES = 64;

function topRecords(view: DataView): Top[] {
	const found: Top[] = [];
	for (let at = 0; at + 8 <= view.byteLength; ) {
		const end = at + 8 + view.getUint32(at + 4, true);
		const type = view.getUint16(at + 2, true);
		if (end > view.byteLength || !type) break;
		found.push({ type, at, end });
		at = end;
	}
	return found;
}
/** Where each object is, by the last list that names it. */
function objectsOf(view: DataView, top: readonly Top[]): Map<number, number> {
	const starts = new Map(top.map((item) => [item.at, item.type]));
	const objects = new Map<number, number>();
	for (const { type, at, end } of top) {
		if (type !== RT.PersistDirectoryAtom) continue;
		for (let next = at + 8; next + 4 <= end; ) {
			const word = view.getUint32(next, true);
			const count = word >>> 20;
			next += 4;
			if (!count || count * 4 > end - next) break;
			for (let i = 0; i < count; i++, next += 4) {
				const offset = view.getUint32(next, true);
				if (starts.has(offset) && starts.get(offset) !== RT.PersistDirectoryAtom && starts.get(offset) !== RT.UserEditAtom) objects.set((word & 0xfffff) + i, offset);
			}
		}
	}
	return objects;
}

/** Repair the save history of a presentation. Throws `PptTextError` when no usable save can be found. */
export function recoverPpt(input: Uint8Array): PptRecovery {
	const diagnostics: string[] = [];
	/** Why the file cannot be read; undefined when it can. */
	const problem = (bytes: Uint8Array): string | undefined => {
		try {
			readPptSlideTexts(bytes);
			return undefined;
		} catch (error) {
			if (error instanceof PptTextError && error.code === 'encrypted') throw error;
			return (error as Error).message;
		}
	};
	const first = problem(input);
	if (first === undefined) return { mode: 'intact', data: input, skippedSaves: 0, diagnostics };
	diagnostics.push(`Current save: ${first}`);

	const source = readCompoundFileStream(input, [DOCUMENT]);
	if (!source) throw new PptTextError('corrupt', 'Missing PowerPoint Document stream');
	const user = readCompoundFileStream(input, [CURRENT_USER]);
	const token = user && user.length >= 16 ? new DataView(user.buffer, user.byteOffset, user.byteLength).getUint32(12, true) : undefined;
	if (token === HEADER_TOKEN_ENCRYPTED || readCompoundFileStream(input, ['EncryptedSummary'])) throw new PptTextError('encrypted', 'An encrypted presentation cannot be recovered');
	const view = new DataView(source.buffer, source.byteOffset, source.byteLength);
	const top = topRecords(view);
	const written = (edit: number, content?: Uint8Array): Uint8Array => {
		const next = new CfbDocument(input);
		const put = (name: string, bytes: Uint8Array): void => {
			if (next.root.children.some((item) => item.name === name)) next.stream([name]).bytes = bytes;
			else next.createStream([name], bytes);
		};
		if (content) put(DOCUMENT, content);
		put(CURRENT_USER, buildCurrentUserStream(edit, false));
		return next.serialize();
	};

	const saves = top.filter((item) => item.type === RT.UserEditAtom).reverse();
	for (const [i, save] of saves.slice(0, MAX_TRIES).entries()) {
		const data = written(save.at);
		const reason = problem(data);
		if (reason === undefined) return { mode: 'save', data, skippedSaves: i, diagnostics };
		diagnostics.push(`Save at ${save.at}: ${reason}`);
	}

	const objects = objectsOf(view, top);
	const types = new Map(top.map((item) => [item.at, item.type]));
	const documents = [...objects].filter(([, offset]) => types.get(offset) === RT.Document);
	if (documents.length !== 1) throw new PptTextError('corrupt', `No usable save was found: ${diagnostics.join('; ')}`);
	const length = top.at(-1)!.end;
	const directory = buildPersistDirectoryAtom([...objects]);
	const edit = buildUserEditAtom({ offsetPersistDirectory: length, docPersistIdRef: documents[0]![0], maxPersistWritten: Math.max(...objects.keys()), lastSlideId: 256 });
	const content = new Uint8Array(length + directory.length + edit.length);
	content.set(source.subarray(0, length));
	content.set(directory, length);
	content.set(edit, length + directory.length);
	const data = written(length + directory.length, content);
	const reason = problem(data);
	if (reason !== undefined) throw new PptTextError('corrupt', `No usable save was found: ${[...diagnostics, reason].join('; ')}`);
	return { mode: 'directories', data, skippedSaves: 0, diagnostics };
}
