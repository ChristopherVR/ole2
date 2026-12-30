/**
 * [MS-OVBA] VBA project codec: compression, the dir, PROJECT and PROJECTwm
 * streams, module source, and reading, writing and creating whole project
 * storages (`vbaProject.bin`, `.doc` `Macros`, `.xls` `_VBA_PROJECT_CUR`).
 * Also available as the `@christophervr/ole2/vba` subpath.
 *
 * @module vba
 */

export { VbaError, DEFAULT_VBA_LIMITS, resolveVbaLimits, asVbaBytes, type VbaErrorCode, type VbaLimits } from './vba-limits.js';
export { compressVbaContainer, decompressVbaContainer, type VbaDecompressOptions } from './vba-compression.js';
export { decodeVbaText, encodeVbaText, isVbaCodePageSupported } from './vba-codepage.js';
export {
	decryptVbaData, encryptVbaData, readVbaProtection, unprotectedVbaProtection, vbaProjectKey,
	type VbaEncryptedData, type VbaProtection,
} from './vba-protection.js';
export { setVbaProtection, verifyVbaPassword, type VbaProtectionChange } from './vba-password.js';
export type {
	VbaControlReference, VbaModule, VbaModuleKind, VbaOriginalReference, VbaOriginalSource, VbaPreservedEntry, VbaProject, VbaProjectInfo,
	VbaProjectReference, VbaReadReport, VbaReference, VbaRegisteredReference,
} from './vba-model.js';
export { readVbaProject, type VbaReadOptions } from './vba-project-read.js';
export { writeVbaProject, writeVbaProjectNodes, VERSION_INDEPENDENT_VBA_PROJECT, type VbaWriteOptions } from './vba-project-write.js';
export { isVbaProjectUnchanged } from './vba-project-state.js';
export {
	createVbaModule, createVbaProject, vbaModuleHeader, VBA_DOCUMENT_BASES,
	type VbaCreateOptions, type VbaDocumentModuleSpec, type VbaHost, type VbaModuleSpec,
} from './vba-project-create.js';
export { removeVbaModule, renameVbaModule } from './vba-project-edit.js';
export type { VbaSignature, VbaSignatureKind } from './vba-signature.js';
export {
	signVbaProject, verifyVbaSignature,
	type DigestName, type VbaSignatureCheck, type VbaSignatureOptions, type VbaSignatureTimestamp, type VbaSigner, type X509Certificate,
} from './vba-signature-check.js';
export { VbaDocument, type VbaNewModule, type VbaNewProject, type VbaProjectProtection } from './vba-document.js';
export type { VbaModuleInfo, VbaModuleOwner } from './vba-document-types.js';
export { createVbaForm, editVbaForm, readVbaForm, VbaFormEditor } from './vba-form.js';
export type { VbaLibraryClass, VbaLibrarySettings, VbaLibrarySettingsChange, VbaNewToolbarButton } from './vba-form-library.js';
export type { VbaLibraryTab, VbaListColumn, VbaListImage, VbaStatusPanel, VbaToolbarButton, VbaToolbarMenu } from './vba-form-library-items.js';
export type {
	VbaForm, VbaFormChange, VbaFormColor, VbaFormControl, VbaFormControlChange, VbaFormControlType, VbaFormFont, VbaFormSurface, VbaFormTab, VbaNewForm, VbaNewFormControl,
} from './vba-form-types.js';
export type { VbaSystemColor } from './vba-form-values.js';
export { readVbaUserForm } from './vba-designer.js';
export type { VbaUserFormDesign, VbaUserFormControlDesign } from './vba-designer-types.js';
export { readXlsMacros, type XlsMacroIssue, type XlsMacroModule, type XlsMacroProject } from './vba3.js';
