/**
 * The macro project of a `.ppt` presentation.
 *
 * @module vba-store-ppt
 */

import type { EditSession } from './ppt/edit/session.js';
import { hasProject, readProject, slideParts, writeProject } from './ppt/edit/vba.js';
import type { OleDocumentProperties } from './ole-document-properties.js';
import { VbaDocument } from './vba-document.js';
import { propertySignature } from './vba-signature.js';

/** What the presentation model lends to its macro project. */
export interface PptVbaHost {
	read(): EditSession;
	edit(change: (session: EditSession) => void): void;
	properties(): OleDocumentProperties;
}

export function pptVba(host: PptVbaHost): VbaDocument {
	return new VbaDocument({
		host: 'powerpoint',
		// PowerPoint names the modules of slides after their identifiers whenever it opens a file.
		renames: false,
		exists: () => hasProject(host.read()),
		read: () => readProject(host.read()),
		parts: (project) => slideParts(host.read(), project),
		write: (project) => host.edit((session) => writeProject(session, project)),
		signatures: propertySignature(host.properties),
	});
}
