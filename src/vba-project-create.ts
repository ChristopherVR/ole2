/**
 * `createVbaProject`: a minimal new project for a host, with the document
 * modules and references that host gives a new project, and module source
 * headers ([MS-OVBA] 3.1.3) for new modules. Values mirror projects Excel,
 * Word, PowerPoint and Visio 16 save through their documented COM object
 * model (see `test/fixtures/vba`).
 *
 * @module vba-project-create
 */

import { VbaError } from './vba-limits.js';
import type { VbaModule, VbaModuleKind, VbaProject, VbaReference } from './vba-model.js';
import { unprotectedVbaProtection } from './vba-protection.js';

export type VbaHost = 'excel' | 'word' | 'powerpoint' | 'visio';

/** `Attribute VB_Base` values of common document modules. */
export const VBA_DOCUMENT_BASES = Object.freeze({
	excelWorkbook: '0{00020819-0000-0000-C000-000000000046}',
	excelWorksheet: '0{00020820-0000-0000-C000-000000000046}',
	excelChart: '0{00020821-0000-0000-C000-000000000046}',
	wordDocument: '1Normal.ThisDocument',
	visioDocument: '0{00021A21-0000-0000-C000-000000000046}',
	classModule: '0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}',
});

/** A document module to create: its name and `Attribute VB_Base`. */
export interface VbaDocumentModuleSpec {
	name: string;
	base: string;
}

export interface VbaCreateOptions {
	host: VbaHost;
	/** Project name; defaults to `VBAProject` (`Project` for Word). */
	name?: string;
	/**
	 * Document modules; defaults to ThisWorkbook and Sheet1 (Excel), ThisDocument (Word and Visio),
	 * none for PowerPoint. A string for Excel is the workbook module first, worksheets after; for Word
	 * and Visio, the document.
	 */
	documentModules?: readonly (string | VbaDocumentModuleSpec)[];
	/** Project CLSID with braces; defaults to the nil GUID. */
	projectId?: string;
	/** References; defaults to those the host adds to a new project. */
	references?: VbaReference[];
	/** PROJECTSYSKIND; defaults to 3 (64-bit Windows). */
	sysKind?: number;
	/** PROJECTCODEPAGE; defaults to 1252. */
	codePage?: number;
	/** PROJECTLCID and PROJECTLCIDINVOKE; defaults to 0x409. */
	lcid?: number;
}

const STDOLE: VbaReference = {
	kind: 'registered', name: 'stdole',
	libid: '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation',
};
const OFFICE: VbaReference = {
	kind: 'registered', name: 'Office',
	libid: '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.0#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library',
};
const NORMAL: VbaReference = { kind: 'project', name: 'Normal', libidAbsolute: '*\\CNormal', libidRelative: '*\\CNormal', majorVersion: 0, minorVersion: 0 };

/** The `Attribute` header the VBA editor writes at the top of a module of each kind. */
export function vbaModuleHeader(kind: VbaModuleKind, name: string, base?: string): string {
	const line = (key: string, value: string) => `Attribute ${key} = ${value}\r\n`;
	let header = line('VB_Name', `"${name}"`);
	if (kind === 'procedural') return header;
	const document = kind === 'document';
	header += line('VB_Base', `"${base ?? VBA_DOCUMENT_BASES.classModule}"`);
	header += line('VB_GlobalNameSpace', 'False') + line('VB_Creatable', 'False');
	header += line('VB_PredeclaredId', document || kind === 'designer' ? 'True' : 'False');
	header += line('VB_Exposed', document ? 'True' : 'False');
	header += line('VB_TemplateDerived', document && base?.startsWith('1') ? 'True' : 'False');
	header += line('VB_Customizable', document ? 'True' : 'False');
	return header;
}

/** Options for `createVbaModule`. */
export interface VbaModuleSpec {
	kind: Exclude<VbaModuleKind, 'designer'>;
	name: string;
	/** Code after the attribute header; line ends become CRLF. */
	code?: string;
	/** `Attribute VB_Base` for document and class modules. */
	base?: string;
}

/** A new module whose source is the standard header followed by `code`. */
export function createVbaModule({ kind, name, code = '', base }: VbaModuleSpec): VbaModule {
	if (!['procedural', 'document', 'class'].includes(kind)) throw new VbaError('invalid-model', `Cannot create a ${String(kind)} module`);
	if (!/^[\p{L}][\p{L}\p{N}_]*$/u.test(name) || name.length > 31) throw new VbaError('invalid-model', `Invalid module name ${JSON.stringify(name)}`);
	const body = code.replace(/\r\n|\r|\n/g, '\r\n');
	return {
		name, streamName: name, kind, docString: '', helpContext: 0, readOnly: false, private: kind !== 'procedural' && kind !== 'document',
		source: vbaModuleHeader(kind, name, base) + (body && !body.endsWith('\r\n') ? `${body}\r\n` : body),
		...(kind === 'document' ? { documentTypeLibVersion: '&H00000000' } : {}),
	};
}

function documentSpecs(options: VbaCreateOptions): VbaDocumentModuleSpec[] {
	const { host } = options;
	const given = options.documentModules;
	if (!given) {
		if (host === 'excel') return [{ name: 'ThisWorkbook', base: VBA_DOCUMENT_BASES.excelWorkbook }, { name: 'Sheet1', base: VBA_DOCUMENT_BASES.excelWorksheet }];
		if (host === 'word') return [{ name: 'ThisDocument', base: VBA_DOCUMENT_BASES.wordDocument }];
		if (host === 'visio') return [{ name: 'ThisDocument', base: VBA_DOCUMENT_BASES.visioDocument }];
		return [];
	}
	return given.map((item, index) => {
		if (typeof item !== 'string') return item;
		if (host === 'excel') return { name: item, base: index === 0 ? VBA_DOCUMENT_BASES.excelWorkbook : VBA_DOCUMENT_BASES.excelWorksheet };
		if (host === 'word') return { name: item, base: VBA_DOCUMENT_BASES.wordDocument };
		if (host === 'visio') return { name: item, base: VBA_DOCUMENT_BASES.visioDocument };
		throw new VbaError('invalid-model', `Document module ${item} needs an explicit base for ${host}`);
	});
}

/** A minimal valid project for a new macro-enabled document of `host`. */
export function createVbaProject(options: VbaCreateOptions): VbaProject {
	const { host } = options;
	if (!['excel', 'word', 'powerpoint', 'visio'].includes(host)) throw new VbaError('invalid-model', `Unknown VBA host ${String(host)}`);
	const projectId = options.projectId ?? '{00000000-0000-0000-0000-000000000000}';
	if (!/^\{[0-9A-Fa-f]{8}(-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}$/.test(projectId)) throw new VbaError('invalid-model', 'projectId must be a braced GUID');
	const lcid = options.lcid ?? 0x409;
	const references = options.references ?? (host === 'word' ? [STDOLE, NORMAL, OFFICE] : [STDOLE, OFFICE]);
	return {
		info: {
			sysKind: options.sysKind ?? 3,
			...(host === 'excel' || host === 'powerpoint' ? { compatVersion: 6 } : {}),
			lcid, lcidInvoke: lcid, codePage: options.codePage ?? 1252,
			name: options.name ?? (host === 'word' ? 'Project' : 'VBAProject'),
			docString: '', helpFile: '', helpContext: 0, libFlags: 0, versionMajor: 1, versionMinor: 0, constants: '',
		},
		references: references.map(reference => ({ ...reference })),
		modules: documentSpecs(options).map(spec => createVbaModule({ kind: 'document', name: spec.name, base: spec.base })),
		projectId,
		packages: [],
		versionCompatible32: '393222000',
		extraProperties: [],
		protection: unprotectedVbaProtection(projectId),
		hostExtenders: ['&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000'],
		workspace: [],
		extraSections: [],
		preserved: [],
	};
}
