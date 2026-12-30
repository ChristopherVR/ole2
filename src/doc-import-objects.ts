/**
 * Embedded objects and ActiveX controls that come along with text of another
 * document: their storages join the object pool of this one.
 *
 * @module doc-import-objects
 */
import { putStorage } from './doc-edit-objects.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import type { Companion } from './doc-import-notes.js';
import { isPool, poolNodes } from './doc-ole-storage.js';
import type { ObjectStorage } from './doc-ole-storage.js';
import { listCompoundFile } from './ole2-tree-write.js';
import type { CompoundFileNode } from './ole2-tree-write.js';

const LAST_NUMBER = 0x7fffffff;

/** Storages by the numbers the text has for them. */
export class ObjectImport {
	readonly #src: EditSource;
	readonly #other: EditSource;
	readonly #numbers = new Map<number, number>();
	readonly #storages = new Map<string, ObjectStorage>();
	#used: Set<number> | undefined;
	#theirs: readonly CompoundFileNode[] | undefined;

	/** Objects in the texts read so far. Several can share a storage. */
	count = 0;

	constructor(src: EditSource, other: EditSource) {
		this.#src = src;
		this.#other = other;
	}

	/** Number of a storage here: the one it had, unless that is taken. */
	readonly number = (was: number): number => {
		const known = this.#numbers.get(was);
		if (known !== undefined) return known;
		this.#used ??= new Set(listCompoundFile(this.#src.base).nodes.filter((n) => isPool(n) && n.path.length === 2).map((n) => Number(n.path[1]!.slice(1))));
		this.#theirs ??= listCompoundFile(this.#other.bytes).nodes;
		const own = this.#theirs.find((n) => isPool(n) && n.path.length === 2 && n.path[1] === `_${was}`), nodes = poolNodes(this.#theirs, `_${was}`);
		if (!own || !nodes.length) return skip('unsupported-content');
		let is = was;
		while (this.#used.has(is)) is = is >= LAST_NUMBER ? 1 : is + 1;
		this.#used.add(is);
		this.#numbers.set(was, is);
		this.#storages.set(`_${is}`, { clsid: own.clsid ?? new Uint8Array(16), nodes });
		return is;
	};

	/** The storages, to be written before the text that names them. */
	companion(): Companion | undefined {
		const storages = this.#storages;
		if (!storages.size) return undefined;
		return {
			items: { oleObjects: this.count },
			before: () => [(s) => {
				let { base } = s;
				for (const [name, storage] of storages) base = putStorage({ ...s, base }, name, storage);
				return { bytes: writeEdit({ ...s, base }, { tables: new Map() }), text: s.ctx.text, moves: [], base };
			}],
		};
	}
}
