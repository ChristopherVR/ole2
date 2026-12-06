/**
 * Remembers what `readVbaProject` saw, so the writer can return the
 * original bytes and entries for an unedited project. Keyed by object
 * identity: a cloned project is written by regenerating (module source
 * bytes travel on the model itself, see `VbaModule.originalSource`).
 *
 * @module vba-project-state
 */

import { asVbaBytes } from './vba-limits.js';
import type { VbaModule, VbaPreservedEntry, VbaProject } from './vba-model.js';

interface ReadState {
	snapshot: unknown;
	entries: readonly VbaPreservedEntry[];
	original?: Uint8Array;
}

const projects = new WeakMap<VbaProject, ReadState>();

function clone(value: unknown): unknown {
	const bytes = ArrayBuffer.isView(value) ? asVbaBytes(value) : undefined;
	if (bytes) return new Uint8Array(bytes);
	if (Array.isArray(value)) return value.map(clone);
	if (value && typeof value === 'object') {
		const out: Record<string, unknown> = {};
		for (const [key, item] of Object.entries(value)) out[key] = clone(item);
		return out;
	}
	return value;
}

function equal(a: unknown, b: unknown): boolean {
	if (a === b) return true;
	if (ArrayBuffer.isView(a) || ArrayBuffer.isView(b)) {
		const x = asVbaBytes(a);
		const y = asVbaBytes(b);
		return x !== undefined && y !== undefined && x.length === y.length && x.every((byte, index) => byte === y[index]);
	}
	if (Array.isArray(a) || Array.isArray(b)) {
		return Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((item, index) => equal(item, b[index]));
	}
	if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
	const keysA = Object.keys(a).filter(key => (a as Record<string, unknown>)[key] !== undefined);
	const keysB = Object.keys(b).filter(key => (b as Record<string, unknown>)[key] !== undefined);
	return keysA.length === keysB.length && keysA.every(key => equal((a as Record<string, unknown>)[key], (b as Record<string, unknown>)[key]));
}

/** Record a freshly read project with every entry of its storage. */
export function rememberVbaProject(project: VbaProject, entries: readonly VbaPreservedEntry[], original?: Uint8Array): void {
	projects.set(project, { snapshot: clone(project), entries: clone(entries) as VbaPreservedEntry[], ...(original ? { original } : {}) });
}

/** True when `project` was read by `readVbaProject` and has not been changed since. */
export function isVbaProjectUnchanged(project: VbaProject): boolean {
	const state = projects.get(project);
	return state !== undefined && equal(state.snapshot, project);
}

/** The compound file a project was read from, when it is unchanged and was read from bytes whose root is the project. */
export function originalVbaProjectBytes(project: VbaProject): Uint8Array | undefined {
	const state = projects.get(project);
	return state?.original && isVbaProjectUnchanged(project) ? new Uint8Array(state.original) : undefined;
}

/** Every storage and stream of an unchanged project as read (copies). */
export function originalVbaProjectEntries(project: VbaProject): VbaPreservedEntry[] | undefined {
	const state = projects.get(project);
	return state && isVbaProjectUnchanged(project) ? (clone(state.entries) as VbaPreservedEntry[]) : undefined;
}

/** The exact source bytes read for a module whose text and code page are unchanged. */
export function originalVbaSourceBytes(module: VbaModule, codePage: number): Uint8Array | undefined {
	const original = module.originalSource;
	return original && original.codePage === codePage && original.text === module.source
		? asVbaBytes(original.bytes)
		: undefined;
}
