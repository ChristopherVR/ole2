/**
 * The VBA project model read from and written to an [MS-OVBA] project
 * storage. Strings are decoded: dir records prefer their Unicode copy and
 * fall back to the code page text.
 *
 * @module vba-model
 */

import type { VbaProtection } from './vba-protection.js';

/** [MS-OVBA] 2.3.4.2.1 PROJECTINFORMATION. */
export interface VbaProjectInfo {
	/** PROJECTSYSKIND: 0 Win16, 1 Win32, 2 Macintosh, 3 Win64. */
	sysKind: number;
	/** PROJECTCOMPATVERSION, when present. */
	compatVersion?: number;
	lcid: number;
	lcidInvoke: number;
	/** PROJECTCODEPAGE: the code page of module source, PROJECT and MBCS dir text. */
	codePage: number;
	name: string;
	docString: string;
	/** PROJECTHELPFILEPATH HelpFile1 (HelpFile2 is written as the same value). */
	helpFile: string;
	helpContext: number;
	libFlags: number;
	versionMajor: number;
	versionMinor: number;
	/** PROJECTCONSTANTS (conditional compilation arguments). */
	constants: string;
}

interface VbaReferenceBase {
	/** REFERENCENAME, when present. */
	name?: string;
}
/** [MS-OVBA] 2.3.4.2.2.5 REFERENCEREGISTERED: an Automation type library. */
export interface VbaRegisteredReference extends VbaReferenceBase {
	kind: 'registered';
	libid: string;
}
/** [MS-OVBA] 2.3.4.2.2.6 REFERENCEPROJECT: another VBA project. */
export interface VbaProjectReference extends VbaReferenceBase {
	kind: 'project';
	libidAbsolute: string;
	libidRelative: string;
	majorVersion: number;
	minorVersion: number;
}
/** [MS-OVBA] 2.3.4.2.2.3 REFERENCECONTROL (with its optional REFERENCEORIGINAL). */
export interface VbaControlReference extends VbaReferenceBase {
	kind: 'control';
	libidOriginal?: string;
	libidTwiddled: string;
	/** The REFERENCENAME inside the control record (NameRecordExtended), when present. */
	extendedName?: string;
	libidExtended: string;
	/** OriginalTypeLib GUID as `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`. */
	originalTypeLib: string;
	cookie: number;
}
/** A REFERENCEORIGINAL record with no control record after it (kept as written). */
export interface VbaOriginalReference extends VbaReferenceBase {
	kind: 'original';
	libidOriginal: string;
}
export type VbaReference = VbaRegisteredReference | VbaProjectReference | VbaControlReference | VbaOriginalReference;

/** How a module appears in the project ([MS-OVBA] 2.3.1.4 to 2.3.1.7, 2.3.4.2.3.2.8). */
export type VbaModuleKind = 'procedural' | 'document' | 'class' | 'designer';

/** [MS-OVBA] 2.3.4.2.3.2 MODULE with its decoded source. */
export interface VbaModule {
	name: string;
	/** Stream name in the VBA storage (usually equal to `name`). */
	streamName: string;
	kind: VbaModuleKind;
	docString: string;
	helpContext: number;
	readOnly: boolean;
	private: boolean;
	/** Module source text, including its `Attribute` lines, with CRLF line ends. */
	source: string;
	/** The `&H` DocTlibVer of a `Document=` line ([MS-OVBA] 2.3.1.4); defaults to `&H00000000`. */
	documentTypeLibVersion?: string;
	/**
	 * The source bytes as read. While `source` and the project code page still
	 * equal `text` and `codePage`, the writer stores `bytes` unchanged, so text
	 * that does not survive decoding (for example U+FFFD) is not re-encoded.
	 * Plain data: survives `structuredClone` and spreads.
	 */
	originalSource?: VbaOriginalSource;
}

/** Module source bytes kept from reading. */
export interface VbaOriginalSource {
	codePage: number;
	text: string;
	bytes: Uint8Array;
}

/** A storage or stream kept verbatim (designer storages such as `UserForm1`, `PROJECTlk`, extra streams). */
export interface VbaPreservedEntry {
	/** Path below the project root storage, e.g. `['UserForm1', 'f']`. */
	path: string[];
	/** Stream bytes; absent for a storage. */
	data?: Uint8Array;
	clsid?: Uint8Array;
	stateBits?: number;
}

/** A project read from, or to be written as, an [MS-OVBA] project root storage. */
export interface VbaProject {
	info: VbaProjectInfo;
	references: VbaReference[];
	modules: VbaModule[];
	/** PROJECT `ID=` value, the project CLSID with braces. */
	projectId: string;
	/** PROJECT `Package=` GUIDs of designer packages. */
	packages: string[];
	/** PROJECT `ExeName32=` value, when present. */
	exeName32?: string;
	/** PROJECT `VersionCompatible32=` value, when present. */
	versionCompatible32?: string;
	/** PROJECT property lines this codec does not model, verbatim and in order. */
	extraProperties: string[];
	protection: VbaProtection;
	/** `[Host Extender Info]` lines (HostExtenderRef), verbatim. */
	hostExtenders: string[];
	/** `[Workspace]` lines (ProjectWorkspace), verbatim; lines for missing modules are dropped on write. */
	workspace: string[];
	/** Sections after `[Workspace]` that this codec does not model, verbatim. */
	extraSections: string[];
	/** Root storage CLSID, when set. */
	rootClsid?: Uint8Array;
	/**
	 * Entries outside the regenerated set, copied on write. A designer module's
	 * storage is the root storage named by its `streamName` ([MS-OVBA] 2.2.10).
	 */
	preserved: VbaPreservedEntry[];
	/** What `readVbaProject` found; informational, never written. Absent on created projects. */
	report?: VbaReadReport;
}

/** Read-only facts about a project as read. */
export interface VbaReadReport {
	/** True when the storage contained `VBA/_VBA_PROJECT`. */
	hasVbaProjectStream: boolean;
	/** `_VBA_PROJECT` Version field (0xFFFF means version independent). */
	vbaProjectVersion?: number;
	/** Non-fatal irregularities met while reading. */
	diagnostics: string[];
}
