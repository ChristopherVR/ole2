/**
 * The macro project of an `.xls` workbook: the storage `_VBA_PROJECT_CUR`, the
 * records that announce it, and the code names of the workbook and its sheets.
 *
 * @module vba-store-xls
 */

import { workbookStream } from './legacy-excel-edit-container.js';
import { workbookParts, writeWorkbookProject, XLS_VBA_STORAGE } from './legacy-excel-vba-modules.js';
import { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { VbaDocument } from './vba-document.js';
import { hasVbaStorage } from './vba-container.js';
import { readVbaProject } from './vba-project-read.js';
import type { OleDocumentProperties } from './ole-document-properties.js';
import { propertySignature } from './vba-signature.js';

/** What the workbook model lends to its macro project. */
export interface XlsVbaHost {
	bytes(): Uint8Array;
	/** Excel 97-2003 rather than 5.0/95, whose macros have another form. */
	current(): boolean;
	edit(apply: (editor: XlsWorkbookEditor) => void): void;
	properties(): OleDocumentProperties;
}

export function xlsVba(host: XlsVbaHost): VbaDocument {
	const exists = (): boolean => host.current() && hasVbaStorage(host.bytes(), XLS_VBA_STORAGE);
	return new VbaDocument({
		host: 'excel',
		renames: true,
		exists,
		read: () => (exists() ? readVbaProject(host.bytes(), { storagePath: [XLS_VBA_STORAGE] }) : undefined),
		parts: (project) => (host.current() ? workbookParts(new XlsWorkbookEditor(workbookStream(host.bytes()).bytes), project) : []),
		write: (project, parts) => host.edit((editor) => writeWorkbookProject(editor, project, parts)),
		signatures: propertySignature(host.properties),
	});
}
