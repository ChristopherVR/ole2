/**
 * The macro project of a `.doc` file, which is its storage `Macros`.
 *
 * @module vba-store-doc
 */

import { hasVbaStorage, withVbaStorage } from './vba-container.js';
import { VbaDocument } from './vba-document.js';
import { VBA_DOCUMENT_BASES } from './vba-project-create.js';
import { readVbaProject } from './vba-project-read.js';
import { setVariableSignatures, variableSignatures, withoutVariableSignatures, type VbaVariables } from './vba-signature.js';

const STORAGE = 'Macros';

/** What the document model lends to its macro project. */
export interface DocVbaHost {
	bytes(): Uint8Array;
	/** Change the storages of the file and leave its text alone. */
	edit(change: (file: Uint8Array) => Uint8Array): void;
	document: VbaVariables;
}

export function docVba(host: DocVbaHost): VbaDocument {
	const exists = (): boolean => hasVbaStorage(host.bytes(), STORAGE);
	return new VbaDocument({
		host: 'word',
		renames: true,
		exists,
		read: () => (exists() ? readVbaProject(host.bytes(), { storagePath: [STORAGE] }) : undefined),
		parts: (project) => {
			const module = project?.modules.find(({ kind }) => kind === 'document')?.name;
			return [{ owner: { kind: 'document' }, base: VBA_DOCUMENT_BASES.wordDocument, stem: 'ThisDocument', expected: true, ...(module === undefined ? {} : { module }) }];
		},
		write: (project) => withoutVariableSignatures(host.document, () => host.edit((file) => withVbaStorage(file, STORAGE, project))),
		signatures: () => variableSignatures(host.document),
		sign: (signatures) => setVariableSignatures(host.document, signatures),
	});
}
