/**
 * One edit transaction over a presentation: tracks the persist objects it
 * changes, refuses objects whose bytes belong to something else too, and
 * decides what happens to OOXML mirrors.
 *
 * @module ppt/edit/session
 */

import { parseUserEditAtom } from '../persist-directory.js';
import { PptParseError, readRecordOrThrow } from '../record-stream.js';
import { viewOf, type PptNode } from './record-node.js';
import type { PptBaseline, PptPackage } from './persist-package.js';
import { hasMirror, removeMirror } from './shape-props.js';
import type { PptGradientShape } from './fill-effects.js';
import type { TableChanges } from './tables.js';
import type { FoundShape } from './shape-tree.js';
import { refuse } from './text-body.js';

export class EditSession {
	readonly pkg: PptPackage;
	readonly discardMirrors: boolean;
	/** Edits also change the OOXML copies, once they are complete; see ooxml/sync. */
	readonly updateMirrors: boolean;
	readonly #changes = new Map<number, PptNode>();
	readonly #removed = new Set<number>();
	/** Kind of the gradients given to shapes in this session; the records show a round one as rectangular. */
	readonly gradients = new WeakMap<PptNode, PptGradientShape>();
	/** Rows, columns and merged cells that changed in this session, by the identifier of the table. */
	readonly tableChanges = new Map<number, TableChanges>();
	#nextId: number;
	#pictures: Uint8Array | undefined;
	/** Slide shown when the presentation opens; set when the old one is deleted. */
	lastSlideId: number | undefined;

	constructor(pkg: PptPackage, discardMirrors: boolean, updateMirrors = false) {
		this.pkg = pkg;
		this.discardMirrors = discardMirrors;
		this.updateMirrors = updateMirrors;
		this.#nextId = pkg.persistIdSeed + 1;
	}

	/** Read an object, including one created in this session. */
	read(persistId: number): PptNode {
		return this.#changes.get(persistId) ?? this.pkg.object(persistId);
	}
	has(persistId: number): boolean {
		return this.#changes.has(persistId) || (!this.#removed.has(persistId) && this.pkg.directory.has(persistId));
	}
	/** Tree of an object that will be written back. */
	edit(persistId: number, what = 'Edited'): PptNode {
		const node = this.read(persistId);
		if (!this.#changes.has(persistId)) {
			checkOwnership(this.pkg, persistId, what);
			this.#changes.set(persistId, node);
		}
		return node;
	}
	get document(): PptNode {
		return this.read(this.pkg.documentPersistId);
	}
	editDocument(): PptNode {
		return this.edit(this.pkg.documentPersistId, 'Document');
	}
	create(node: PptNode): number {
		const id = this.#nextId++;
		this.#changes.set(id, node);
		return id;
	}
	remove(persistId: number): void {
		this.#changes.delete(persistId);
		this.#removed.add(persistId);
	}
	get pictures(): Uint8Array {
		return this.#pictures ?? this.pkg.pictures ?? new Uint8Array();
	}
	set pictures(value: Uint8Array) {
		this.#pictures = value;
	}

	/**
	 * Newer PowerPoint versions read a shape's OOXML copy (metroBlob) instead
	 * of its binary records, so changing only the latter could be ignored.
	 */
	releaseMirrors(found: FoundShape, reason: string): void {
		if (!this.updateMirrors) this.dropMirrors(found, reason);
	}
	/** The same for edits that a copy cannot follow, so that updating does not help. */
	dropMirrors(found: FoundShape, reason: string): void {
		for (const shape of [found.shape, ...found.groups]) {
			if (!hasMirror(shape)) continue;
			if (!this.discardMirrors) refuse(reason);
			removeMirror(shape);
		}
	}

	/** Whether anything would be written. */
	get dirty(): boolean {
		return (
			this.#removed.size > 0 ||
			this.#pictures !== undefined ||
			[...this.#changes].some(([id, node]) => !this.pkg.unchanged(id, node))
		);
	}
	/** Objects as they will be written, for checking the committed result. */
	get changes(): ReadonlyMap<number, PptNode> {
		return this.#changes;
	}
	commit(baseline: PptBaseline): Uint8Array {
		return this.pkg.commit(this.#changes, {
			baseline,
			removed: this.#removed,
			...(this.#pictures ? { pictures: this.#pictures } : {}),
			...(this.lastSlideId === undefined ? {} : { lastSlideId: this.lastSlideId }),
		});
	}
}

/**
 * An object that overlaps another live object or the save history cannot be
 * understood from its own records. Two identifiers for exactly the same
 * record are fine: the edited one gets its own copy.
 */
function checkOwnership(pkg: PptPackage, persistId: number, what: string): void {
	const view = viewOf(pkg.stream);
	const extent = (offset: number): [number, number] => {
		const record = readRecordOrThrow(view, offset);
		const end = record.dataOffset + record.recLen;
		if (end > view.byteLength) throw new PptParseError('Unbounded live persist object prevents a safe edit');
		return [offset, end];
	};
	const own = pkg.directory.get(persistId);
	if (own === undefined) throw new PptParseError(`Missing persist object ${persistId}`);
	const [start, end] = extent(own);
	const overlaps = (offset: number): boolean => {
		const [from, to] = extent(offset);
		return start < to && from < end;
	};
	for (const [id, offset] of pkg.directory)
		if (id !== persistId && offset !== own && overlaps(offset))
			refuse(`${what} container overlaps another live persist object`);
	const visited = new Set<number>();
	for (let offset = pkg.editOffset; offset; ) {
		if (visited.has(offset) || visited.size >= 10000) refuse('Invalid save history');
		visited.add(offset);
		const edit = parseUserEditAtom(view, offset);
		if (overlaps(offset) || overlaps(edit.offsetPersistDirectory))
			refuse(`${what} container overlaps save-history metadata`);
		offset = edit.offsetLastEdit;
	}
}
