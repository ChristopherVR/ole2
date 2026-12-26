/**
 * What a document model has to offer for its `vba` property, and what that
 * property reports.
 *
 * @module vba-document-types
 */

import type { VbaModuleKind, VbaProject } from './vba-model.js';
import type { VbaHost } from './vba-project-create.js';
import type { VbaStoredSignature } from './vba-signature.js';

/** The part of a document whose events a document module handles. */
export type VbaModuleOwner =
	| { readonly kind: 'document' }
	/** `index` counts all sheets of the workbook. */
	| { readonly kind: 'sheet'; readonly index: number }
	| { readonly kind: 'slide'; readonly slideId: number };

/** A module of the project. */
export interface VbaModuleInfo {
	readonly name: string;
	readonly kind: VbaModuleKind;
	/** For a document module: what it belongs to, when that is known. */
	readonly owner?: VbaModuleOwner;
	readonly description: string;
	/** Whether other projects cannot see the module. */
	readonly private: boolean;
}

/** A part of a document that has a document module, or could have one. */
export interface VbaDocumentPart {
	readonly owner: VbaModuleOwner;
	/** `Attribute VB_Base` of its module. */
	readonly base: string;
	/** Name of its module; undefined while it has none. */
	readonly module?: string;
	/** Name for a new module, to which a number is added when it is taken or `numbered` is set. */
	readonly stem: string;
	readonly numbered?: boolean;
	/** The module can have no other name than `stem`. */
	readonly fixed?: boolean;
	/** A new project has a module for this part. */
	readonly expected: boolean;
}

/** Where a document keeps its project. */
export interface VbaStore {
	readonly host: VbaHost;
	/** Whether the host lets document modules be renamed and keeps the names. */
	readonly renames: boolean;
	exists(): boolean;
	read(): VbaProject | undefined;
	/** Document parts, matched to the modules of the project. */
	parts(project: VbaProject | undefined): readonly VbaDocumentPart[];
	/** Store the project without its signatures, which no longer fit, or remove it. `parts` have the names that their modules have now. */
	write(project: VbaProject | undefined, parts: readonly VbaDocumentPart[]): void;
	/** Whether a password is right, where the format keeps it in another way than a project does. */
	unlocks?(password: string): boolean;
	/** Signatures of the project, where the format has a place for them. */
	signatures?(): readonly VbaStoredSignature[];
	/** Store signatures in place of those that are there. */
	sign?(signatures: readonly VbaStoredSignature[]): void;
}
