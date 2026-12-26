/**
 * The edits of `CompoundFile` on a file in memory, at once.
 *
 * @module cfb-in-place
 */
import { openContainer, type Container } from './cfb-access/container.js';
import { clearUnused, transact } from './cfb-access/edits.js';
import { MemoryFile, runSync, type Step } from './cfb-access/io.js';
import type { Transaction } from './cfb-access/transaction.js';

/** Edit a copy of the file in place: sectors, padding and metadata that the edit does not concern stay. */
export function editInPlace(input: Uint8Array, clear: boolean, edit: (tx: Transaction, file: Container) => Step<unknown>): Uint8Array {
	const memory = new MemoryFile(input), file = runSync(openContainer(memory));
	runSync(transact(file, clear, (tx) => edit(tx, file)));
	return memory.bytes();
}

/**
 * A copy of a compound file in which everything that no stream uses is zero:
 * sectors and mini sectors that edits have released, and the rest of a stream's
 * last sector. The length and the place of every stream stay. Bytes that a
 * stream itself holds and does not use are not found. Throws
 * `UnsupportedOle2EditError` for an irregular container.
 */
export function clearUnusedSectors(input: Uint8Array): Uint8Array {
	const memory = new MemoryFile(input);
	runSync(clearUnused(runSync(openContainer(memory))));
	return memory.bytes();
}
