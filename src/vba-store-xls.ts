/**
 * The macro project of an `.xls` workbook: the storage `_VBA_PROJECT_CUR`, the
 * records that announce it, and the code names of the workbook and its sheets.
 *
 * @module vba-store-xls
 */

import { workbookStream } from './legacy-excel-edit-container.js';
import { nameControls, workbookParts, writeWorkbookProject, XLS_VBA_STORAGE, type SheetControls } from './legacy-excel-vba-modules.js';
import { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { VbaDocument } from './vba-document.js';
import { hasVbaStorage } from './vba-container.js';
import { readVbaProject } from './vba-project-read.js';
import { biff5MacroLock, biff5Project } from './legacy-excel-biff5-macros.js';
import type { OleDocumentProperties } from './ole-document-properties.js';
import type { VbaProject } from './vba-model.js';
import { propertySignatures } from './vba-signature.js';
import { VBA3_STORAGE } from './vba3.js';

/** What the workbook model lends to its macro project. */
export interface XlsVbaHost {
	bytes(): Uint8Array;
	/** Excel 97-2003 rather than 5.0/95, whose macros have another form. */
	current(): boolean;
	/** ActiveX controls of each sheet. */
	controls(): SheetControls;
	edit(apply: (editor: XlsWorkbookEditor) => void): void;
	properties(): OleDocumentProperties;
}

export function xlsVba(host: XlsVbaHost): VbaDocument {
	const exists = (): boolean => hasVbaStorage(host.bytes(), host.current() ? XLS_VBA_STORAGE : VBA3_STORAGE);
	const read = (): VbaProject | undefined => {
		if (!exists()) return undefined;
		return host.current() ? readVbaProject(host.bytes(), { storagePath: [XLS_VBA_STORAGE] }) : biff5Project(host.bytes());
	};
	const signatures = propertySignatures(host.properties);
	return new VbaDocument({
		host: 'excel',
		renames: true,
		exists,
		read,
		parts: (project) => (host.current() ? workbookParts(new XlsWorkbookEditor(workbookStream(host.bytes()).bytes), project) : []),
		write: (project, parts) => {
			if (project) nameControls(project, parts, host.controls());
			host.edit((editor) => writeWorkbookProject(editor, project, parts));
		},
		signatures: signatures.signatures,
		get sign() {
			return host.current() ? signatures.sign : undefined;
		},
		get unlocks() {
			const lock = host.current() ? undefined : biff5MacroLock(workbookStream(host.bytes()).bytes);
			return lock && ((password: string) => lock.opens(password));
		},
	});
}
