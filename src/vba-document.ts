/**
 * The macro project of a Word, Excel, PowerPoint or Visio document, as the
 * `vba` property of its model. Macros are text here: nothing runs them.
 *
 * @module vba-document
 */

import { UnsupportedOle2EditError } from './ole2-document-error.js';
import type { VbaDocumentPart, VbaModuleInfo, VbaModuleOwner, VbaStore } from './vba-document-types.js';
import { createVbaForm, editVbaForm, readVbaForm, type VbaFormEditor } from './vba-form.js';
import type { VbaForm, VbaNewForm } from './vba-form-types.js';
import { resolveVbaLimits, VbaBudget, VbaError } from './vba-limits.js';
import type { VbaModule, VbaProject } from './vba-model.js';
import { randomVbaProjectId, setVbaProtection, verifyVbaPassword, type VbaProtectionChange } from './vba-password.js';
import { createVbaModule, createVbaProject, type VbaCreateOptions } from './vba-project-create.js';
import { removeVbaModule, renameVbaModule } from './vba-project-edit.js';
import { originalVbaProjectEntries } from './vba-project-state.js';
import { readVbaSignature, type VbaSignature, type VbaSignatureKind } from './vba-signature.js';
import { checkVbaSignature, makeVbaSignature, signatureBlob, type VbaSignatureCheck, type VbaSigner } from './vba-signature-check.js';

/** A module to add. */
export interface VbaNewModule {
	readonly name: string;
	/** `procedural`, the default, is what the editor calls a module. */
	readonly kind?: 'procedural' | 'class';
	readonly code?: string;
}

/** Settings of a new project. */
export type VbaNewProject = Pick<VbaCreateOptions, 'name' | 'codePage' | 'lcid' | 'references'>;

/** How the project is protected. */
export interface VbaProjectProtection {
	readonly passwordProtected: boolean;
	/** The editor shows the code only after the password. */
	readonly lockedForViewing: boolean;
	/** Whether `unlock` was given the password, or none is needed. */
	readonly unlocked: boolean;
}

const refuse = (reason: string): never => {
	throw new UnsupportedOle2EditError(reason);
};
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
const isSameOwner = (a: VbaModuleOwner, b: VbaModuleOwner): boolean => JSON.stringify(a) === JSON.stringify(b);

/** Run an operation of the project codec, with its errors as those of the document models. */
function guarded<T>(run: () => T): T {
	try {
		return run();
	} catch (error) {
		throw documentError(error);
	}
}
const documentError = (error: unknown): unknown => (error instanceof VbaError ? Object.assign(new UnsupportedOle2EditError(`vba-${error.code}`), { cause: error }) : error);

const ATTRIBUTE = /^\ufeff?Attribute VB_[^\r\n]*(?:\r\n|\r|\n|$)/i;

/** Split a source into the attributes the editor hides at its top, and the code. */
function splitSource(source: string): { head: string; code: string } {
	let at = 0;
	for (let line; (line = ATTRIBUTE.exec(source.slice(at))) && line[0]; ) at += line[0].length;
	return { head: source.slice(0, at), code: source.slice(at) };
}

function joinSource(head: string, code: string): string {
	if (typeof code !== 'string' || /\0/.test(code) || /^\ufeff?Attribute VB_/im.test(code)) refuse('vba-invalid-code');
	const body = code.replace(/\r\n|\r|\n/g, '\r\n');
	return head + (body && !body.endsWith('\r\n') ? `${body}\r\n` : body);
}

export class VbaDocument {
	readonly #store: VbaStore;
	#password: string | undefined;

	/** @internal */
	constructor(store: VbaStore) {
		this.#store = store;
	}

	/** Whether the document has a macro project. */
	get exists(): boolean {
		return this.#store.exists();
	}

	#read(): VbaProject {
		return guarded(() => this.#store.read()) ?? refuse('vba-project-missing');
	}

	#verify(project: VbaProject, password: string): boolean {
		return guarded(() => (this.#store.unlocks ? this.#store.unlocks(password) : verifyVbaPassword(project, password)) === true);
	}

	#isUnlocked(project: VbaProject): boolean {
		const { cmg, dpb, gc, passwordProtected } = project.protection;
		if (passwordProtected === undefined) return !cmg && !dpb && !gc;
		return !passwordProtected || (this.#password !== undefined && this.#verify(project, this.#password));
	}

	/** The project, when its code may be seen: always, or after `unlock`. */
	#open(properties = false): VbaProject {
		const project = this.#read();
		const { passwordProtected, visible } = project.protection;
		const free = !properties && passwordProtected !== undefined && visible === true;
		if (!free && !this.#isUnlocked(project)) refuse('vba-project-locked');
		return project;
	}

	/** Name of the project; undefined without one. */
	get name(): string | undefined {
		return this.exists ? this.#read().info.name : undefined;
	}

	/** Modules in the order of the project; empty without one. */
	get modules(): readonly VbaModuleInfo[] {
		if (!this.exists) return Object.freeze([]);
		const project = this.#read();
		const parts = this.#store.parts(project);
		return Object.freeze(
			project.modules.map((module) => {
				const part = module.kind === 'document' ? parts.find((item) => item.module !== undefined && same(item.module, module.name)) : undefined;
				return Object.freeze({
					name: module.name,
					kind: module.kind,
					...(part ? { owner: Object.freeze({ ...part.owner }) } : {}),
					description: module.docString,
					private: module.private,
				});
			}),
		);
	}

	/** Code of a module, as the editor shows it: without the attributes at the top. */
	code(name: string): string {
		return splitSource(this.#module(this.#open(), name).source).code;
	}

	/** A detached copy of the whole project, for reading what this class has no member for. */
	read(): VbaProject | undefined {
		return this.exists ? this.#open() : undefined;
	}

	#module(project: VbaProject, name: string): VbaModule {
		return project.modules.find((item) => same(item.name, name)) ?? refuse('vba-module-not-found');
	}

	#write(project: VbaProject | undefined, parts: readonly VbaDocumentPart[]): void {
		guarded(() => this.#store.write(project, parts));
	}

	#change<T>(change: (project: VbaProject) => T, properties = false): T {
		const project = this.#open(properties);
		const parts = this.#store.parts(project);
		const documents = (): string => JSON.stringify(project.modules.filter(({ kind }) => kind === 'document').map(({ name }) => name));
		const before = documents();
		const result = guarded(() => change(project));
		// These modules belong to the document and its sheets, which have their own ways to change.
		if (documents() !== before) refuse('vba-document-module');
		this.#write(project, parts);
		return result;
	}

	/** Create a project with the document modules that the application gives a new one. */
	create(options: VbaNewProject = {}): void {
		if (this.exists) refuse('vba-project-exists');
		const taken: string[] = [];
		const parts = this.#store.parts(undefined).map((part) => (part.expected ? { ...part, module: freeName(part, taken) } : part));
		const project = guarded(() =>
			createVbaProject({
				projectId: randomVbaProjectId(),
				...options,
				host: this.#store.host,
				documentModules: parts.flatMap(({ module, base }) => (module === undefined ? [] : [{ name: module, base }])),
			}),
		);
		this.#password = undefined;
		this.#write(project, parts);
	}

	/** Remove the project with all its modules and forms. */
	remove(): void {
		if (!this.exists) return;
		const parts = this.#store.parts(undefined).map(({ module: _module, ...part }) => part);
		this.#write(undefined, parts);
		this.#password = undefined;
	}

	addModule(module: VbaNewModule): void {
		this.#change((project) => {
			if (project.modules.some(({ name, streamName }) => same(name, module.name) || same(streamName, module.name))) refuse('vba-module-exists');
			const added = createVbaModule({ kind: module.kind ?? 'procedural', name: module.name });
			added.source = joinSource(added.source, module.code ?? '');
			project.modules.push(added);
		});
	}

	/** Give a part of the document that has no module one, such as a slide with controls. Returns its name. */
	addDocumentModule(owner: VbaModuleOwner, code = ''): string {
		const project = this.#open();
		const parts = this.#store.parts(project);
		const part = parts.find((item) => isSameOwner(item.owner, owner)) ?? refuse('vba-invalid-owner');
		if (part.module !== undefined) refuse('vba-module-exists');
		const name = freeName(part, takenNames(project));
		const module = createVbaModule({ kind: 'document', name, base: part.base });
		module.source = joinSource(module.source, code);
		project.modules.push(module);
		this.#write(project, parts.map((item) => (item === part ? { ...item, module: name } : item)));
		return name;
	}

	/** Replace the code of a module. Its hidden attributes stay. */
	setCode(name: string, code: string): void {
		this.#change((project) => {
			const module = this.#module(project, name);
			module.source = joinSource(splitSource(module.source).head, code);
		});
	}

	/** Rename a module. The code name of a sheet follows; code that mentions the old name does not. */
	renameModule(name: string, newName: string): void {
		const project = this.#open();
		const module = this.#module(project, name);
		const parts = this.#store.parts(project);
		if (module.kind === 'document' && !this.#store.renames) refuse('vba-document-module');
		const old = module.name;
		if (same(newName, project.info.name)) refuse('vba-module-exists');
		guarded(() => renameVbaModule(project, name, newName));
		this.#write(project, parts.map((part) => (part.module !== undefined && same(part.module, old) ? { ...part, module: newName } : part)));
	}

	/** Remove a module, class or form. The module of a sheet goes with its sheet. */
	removeModule(name: string): void {
		this.#change((project) => {
			if (this.#module(project, name).kind === 'document') refuse('vba-document-module');
			removeVbaModule(project, name);
		});
	}

	/** A form with its controls, as plain data; undefined when the project has no such form. */
	form(name: string): VbaForm | undefined {
		if (!this.exists) return undefined;
		const project = this.#open();
		return guarded(() => readVbaForm(project, name));
	}

	/** Add a form with its controls and code. */
	addForm(form: VbaNewForm): void {
		this.#change((project) => {
			if (project.modules.some(({ name, streamName }) => same(name, form.name) || same(streamName, form.name))) refuse('vba-module-exists');
			createVbaForm(project, { ...form, code: joinSource('', form.code ?? '') });
		});
	}

	/** Change a form and the controls on it. Nothing is stored when `change` throws. */
	editForm(name: string, change: (form: VbaFormEditor) => void): void {
		this.#change((project) => {
			if (this.#module(project, name).kind !== 'designer') refuse('vba-not-a-form');
			editVbaForm(project, name, change);
		});
	}

	/** Change anything else in the project, such as its references or description. The document modules
	 * and the protection stay as they are. Nothing is stored when `change` throws. */
	edit(change: (project: VbaProject) => void): void {
		this.#change((project) => {
			const state = (): string => JSON.stringify([project.protection, project.projectId]);
			const before = state();
			change(project);
			if (state() !== before) refuse('vba-protection-change');
		}, true);
	}

	/** How the project is protected; undefined without one. */
	get protection(): VbaProjectProtection | undefined {
		if (!this.exists) return undefined;
		const project = this.#read();
		const { passwordProtected, visible } = project.protection;
		return Object.freeze({
			passwordProtected: passwordProtected ?? !!project.protection.dpb,
			lockedForViewing: visible === false,
			unlocked: this.#isUnlocked(project),
		});
	}

	/** Digital signatures of the project, as they are stored; `verifySignatures` checks them. Every change of
	 * the project removes them, because they fit only the project that was signed. */
	get signatures(): readonly VbaSignature[] {
		return Object.freeze((this.#store.signatures?.() ?? []).map((item) => guarded(() => readVbaSignature(item))));
	}

	/** The stored bytes of the project, which signatures are about. */
	#stored(): { entries: NonNullable<ReturnType<typeof originalVbaProjectEntries>>; budget: VbaBudget } {
		const entries = originalVbaProjectEntries(this.#read()) ?? refuse('vba-project-missing');
		return { entries, budget: new VbaBudget(resolveVbaLimits()) };
	}

	/** Check every signature: whether it is right, and whether it is about the project as it is now. Whether
	 * to trust the certificate is not checked: anyone can make a signature with a certificate of their own. */
	async verifySignatures(): Promise<readonly VbaSignatureCheck[]> {
		const checks: VbaSignatureCheck[] = [];
		try {
			for (const { kind, signature } of this.signatures) {
				const { entries, budget } = this.#stored();
				checks.push(await checkVbaSignature(kind, signature, entries, budget));
			}
		} catch (error) {
			throw documentError(error);
		}
		return Object.freeze(checks);
	}

	/** Sign the project, in place of the signatures that it has: in all three forms, like Office 16, or in
	 * those named by `kinds`. Do it last, because every later change of the project removes them. */
	async sign(signer: VbaSigner, kinds: readonly VbaSignatureKind[] = ['legacy', 'agile', 'v3']): Promise<void> {
		if (!this.#store.sign) refuse('vba-signature-place-unknown');
		const { entries } = this.#stored();
		const same = (): boolean => JSON.stringify(entries.map(({ path, data }) => [path, data && [...data]])) === JSON.stringify(this.#stored().entries.map(({ path, data }) => [path, data && [...data]]));
		try {
			const signatures = [];
			for (const kind of new Set(kinds)) signatures.push({ kind, blob: signatureBlob(await makeVbaSignature(kind, signer, entries, new VbaBudget(resolveVbaLimits())), signer.certificates[0]!) });
			// The signer may take its time, and the project may have changed since.
			if (!same()) refuse('vba-project-changed');
			this.#store.sign!(signatures);
		} catch (error) {
			throw documentError(error);
		}
	}

	/** Give the password of the project, which code that is locked for viewing and changes of project
	 * settings need. Returns whether it is right. */
	unlock(password: string): boolean {
		const right = this.#verify(this.#read(), password);
		if (right) this.#password = password;
		return right;
	}

	/** Set, change or remove the password, and lock the code for viewing. A project with a password needs
	 * the present one, here as `currentPassword` or before in `unlock`. */
	setProtection(change: VbaProtectionChange): void {
		const project = this.#read();
		guarded(() => setVbaProtection(project, { ...change, ...((change.currentPassword ?? this.#password) === undefined ? {} : { currentPassword: change.currentPassword ?? this.#password! }) }));
		this.#write(project, this.#store.parts(project));
		if (change.password !== undefined) this.#password = change.password ?? undefined;
		else if (change.currentPassword !== undefined) this.#password = change.currentPassword;
	}
}

/** Names that a new module of the project cannot have. */
export const takenNames = (project: VbaProject): string[] => [project.info.name, ...project.modules.flatMap(({ name, streamName }) => [name, streamName])];

/** A free name for the module of a document part, which is added to `taken`. */
export function freeName(part: Pick<VbaDocumentPart, 'stem' | 'numbered' | 'fixed'>, taken: string[]): string {
	const used = (name: string): boolean => taken.some((item) => same(item, name));
	let name = part.stem;
	if (part.fixed && used(name)) refuse('vba-module-exists');
	if (part.numbered || used(name)) for (let number = 1; used((name = part.stem + number)); ) number++;
	taken.push(name);
	return name;
}
