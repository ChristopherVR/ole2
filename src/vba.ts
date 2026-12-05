/**
 * [MS-OVBA] VBA project codec: compression, the dir, PROJECT and PROJECTwm
 * streams, module source, and reading, writing and creating whole project
 * storages (`vbaProject.bin`, `.doc` `Macros`, `.xls` `_VBA_PROJECT_CUR`).
 * Also available as the `@christophervr/ole2/vba` subpath.
 *
 * @module vba
 */

export { VbaError, DEFAULT_VBA_LIMITS, resolveVbaLimits, type VbaErrorCode, type VbaLimits } from './vba-limits.js';
export { compressVbaContainer, decompressVbaContainer, type VbaDecompressOptions } from './vba-compression.js';
export { decodeVbaText, encodeVbaText, isVbaCodePageSupported } from './vba-codepage.js';
export {
	decryptVbaData, encryptVbaData, readVbaProtection, unprotectedVbaProtection, vbaProjectKey,
	type VbaEncryptedData, type VbaProtection,
} from './vba-protection.js';
export type {
	VbaControlReference, VbaModule, VbaModuleKind, VbaOriginalReference, VbaPreservedEntry, VbaProject, VbaProjectInfo,
	VbaProjectReference, VbaReference, VbaRegisteredReference,
} from './vba-model.js';
export { readVbaProject, type VbaReadOptions } from './vba-project-read.js';
export { writeVbaProject, writeVbaProjectNodes, VERSION_INDEPENDENT_VBA_PROJECT, type VbaWriteOptions } from './vba-project-write.js';
export { isVbaProjectUnchanged } from './vba-project-state.js';
export {
	createVbaModule, createVbaProject, vbaModuleHeader, VBA_DOCUMENT_BASES,
	type VbaCreateOptions, type VbaDocumentModuleSpec, type VbaHost,
} from './vba-project-create.js';
