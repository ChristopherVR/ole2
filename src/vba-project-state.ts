/**
 * Remembers what `readVbaProject` saw, so the writer can return the
 * original bytes for an unedited project and reuse a module's exact source
 * bytes while its text is unchanged.
 *
 * @module vba-project-state
 */

import type { VbaModule, VbaProject } from './vba-model.js';

interface ReadState {
	snapshot: unknown;
	original?: Uint8Array;
}

const projects = new WeakMap<VbaProject, ReadState>();
const sources = new WeakMap<VbaModule, { text: string; bytes: Uint8Array }>();

function clone(value: unknown): unknown {
	if (value instanceof Uint8Array) return new Uint8Array(value);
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
	if (a instanceof Uint8Array || b instanceof Uint8Array) {
		return a instanceof Uint8Array && b instanceof Uint8Array && a.length === b.length && a.every((byte, index) => byte === b[index]);
	}
	if (Array.isArray(a) || Array.isArray(b)) {
		return Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((item, index) => equal(item, b[index]));
	}
	if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
	const keysA = Object.keys(a).filter(key => (a as Record<string, unknown>)[key] !== undefined);
	const keysB = Object.keys(b).filter(key => (b as Record<string, unknown>)[key] !== undefined);
	return keysA.length === keysB.length && keysA.every(key => equal((a as Record<string, unknown>)[key], (b as Record<string, unknown>)[key]));
}

/** Record a freshly read project. */
export function rememberVbaProject(project: VbaProject, sourceBytes: ReadonlyMap<VbaModule, Uint8Array>, original?: Uint8Array): void {
	for (const [module, bytes] of sourceBytes) sources.set(module, { text: module.source, bytes });
	projects.set(project, { snapshot: clone(project), ...(original ? { original } : {}) });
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

/** The exact source bytes read for a module whose text is unchanged. */
export function originalVbaSourceBytes(module: VbaModule): Uint8Array | undefined {
	const state = sources.get(module);
	return state && state.text === module.source ? state.bytes : undefined;
}
