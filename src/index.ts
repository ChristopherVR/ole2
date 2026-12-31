export { parseOle2 as parseCompoundFile } from './ole2-parser-read.js';
export * from './ole2-document.js';
export * from './ole2-document-base.js';
export { decryptOfficeDocument, encryptOfficeDocument, readOfficeEncryption } from './office-encryption.js';
export {
	decryptOfficeDocumentWithKeys, protectOfficeDocumentWithExtension, protectOfficeDocumentWithRights, readOfficeDataSpaces, readOfficeKeyProtection, type OfficeCertificateKey, type OfficeCertificateProtection,
	type OfficeDataSpace, type OfficeExtensibleProtection, type OfficeExtensionOptions, type OfficeKeyProtection, type OfficeKeySource, type OfficeProtectedContent, type OfficeRightsOptions, type OfficeRightsProtection,
	type OfficeTransform, type OfficeUserLicense,
} from './office-key-protection.js';
export type { OfficeCertificateRecipient, OfficeEncryption, OfficeEncryptionOptions, OfficeEncryptionScheme, OoxmlEncryptionHash, OoxmlEncryptionScheme } from './office-encryption.js';
export * from './doc-document.js';
export type * from './doc-edit-format-types.js';
export type {
	DocEditableAutoText, DocEditableBookmark, DocEditableTag, DocEditableCell, DocEditableComment, DocEditableContainer, DocEditableField, DocEditableHeaderFooter, DocEditablePicture, DocEditableRevision, DocEditableShape, DocEditableShapeMember,
	DocEditableNote, DocEditableParagraph, DocEditableFormField, DocEditableObject, DocEditableList, DocEditableListInstance, DocEditableListLevel, DocEditableRow, DocEditableRun, DocEditableSection, DocEditableStyle, DocEditableTable, DocEditableTextBox,
	DocNewParagraphOptions,
} from './doc-edit-handles.js';
export type { DocCellFormatChange, DocRowFormatChange, DocSectionFormatChange } from './doc-edit-layout.js';
export type { DocNewFieldOptions, DocNewHyperlinkOptions } from './doc-edit-fields.js';
export type { DocNewPictureOptions } from './doc-edit-pictures.js';
export type { DocNewMemberOptions } from './doc-edit-groups.js';
export type { DocNewFloatingPictureOptions, DocNewShapeOptions, DocShapeFormatChange, DocWordArtChange } from './doc-edit-shapes.js';
export type { DocNewColumnOptions, DocNewTableOptions } from './doc-edit-tables.js';
export type { DocTableRemovalOptions } from './doc-edit-table-removal.js';
export type { DocFormField, DocFormFieldType, DocFormTextType } from './doc-form-fields.js';
export type { DocNewGraphOptions, DocNewObjectOptions } from './doc-edit-objects.js';
export { drawObjectPicture } from './object-picture/index.js';
export type { ObjectPictureSource, PictureSize } from './object-picture/index.js';
export type { DocControl, DocControlChange, DocControlPreviewOptions, DocControlType, DocNewControlOptions } from './doc-edit-controls.js';
export type { DocGraphChange, DocGraphData, DocGraphSeries, DocGraphType, DocNewGraph } from './doc-graph.js';
export type { DocObjectFile, DocObjectSource } from './doc-ole-storage.js';
export type { DocFormFieldChange, DocNewFormFieldOptions } from './doc-edit-forms.js';
export type { DocFieldQuestion, DocFieldUpdate, DocIncludedContent, DocIncludedDocument, DocIncludedPicture, DocIncludeRequest, DocUpdateFieldOptions } from './doc-edit-field-results.js';
export type { DocFieldLayout, DocMeasuredFont } from './doc-edit-field-entries.js';
export type { DocControlState, DocControlStreams, DocOtherControlOptions } from './doc-edit-other-controls.js';
export type { DocEntryField } from './doc-unlisted-fields.js';
export type { DocTag, DocTagAttribute } from './doc-tags.js';
export type { DocNewTag, DocNewXmlTag } from './doc-edit-tags.js';
export type { DocVariable } from './doc-variables.js';
export type { DocAutoTextType, DocNewAutoTextOptions } from './doc-autotext.js';
export type { DocRevision, DocRevisionType } from './doc-edit-revisions.js';
export type { DocChangeAuthor } from './doc-edit-record.js';
export type { DocApplyTableStyleOptions, DocTablePartChange, DocTableStyleChange } from './doc-edit-table-styles.js';
export type { DocTableStyleFormat, DocTableStyleOptions } from './doc-table-styles.js';
export { createDoc } from './doc-create.js';
export type { DocCreateOptions } from './doc-create.js';
export type { DocCompactOptions } from './doc-compact.js';
export type { DocCompactLoss } from './doc-compact-damage.js';
export type { VsdCompactOptions } from './vsd-compact.js';
export type { DocNewStyleOptions } from './doc-edit-styles.js';
export type { DocListLevelFormatChange, DocNewListOptions } from './doc-edit-lists.js';
export type { NewCommentOptions as DocNewCommentOptions } from './doc-edit-notes.js';
export type { StyleChange as DocStyleFormatChange } from './doc-edit-styles.js';
export * from './xls-document.js';
export { createXls, type XlsCreateOptions } from './xls-create.js';
export * from './ppt-document.js';
export { createPpt, type CreatePptOptions } from './create-ppt.js';
export { preparePptDeck } from './ppt-deck.js';
export * from './vsd-document.js';
export * from './pub-document.js';
export { createPub, type CreatePubOptions } from './create-pub.js';
export { createVsd, type VsdCreateOptions } from './create-vsd.js';
export { upgradePublisher98, type PubUpgradeResult } from './upgrade-pub98.js';
export { upgradeVsd, type VsdUpgradeResult } from './upgrade-vsd.js';
export * from './pub/publisher98.js';
export { VsdError, type VsdTransform, type VsdEndpoints, type VsdGeometry, type VsdGeometryRow, type VsdEllipseGeometry, type VsdCurveGeometry, type VsdGeometrySection } from './vsd-reader.js';
export type { VsdCell, VsdFormulaResult } from './vsd-cell-edit.js';
export type { VsdFieldChanges, VsdTextField } from './vsd-fields.js';
export type { VsdIconColor } from './vsd-icon.js';
export type { VsdNewShape, VsdPoint } from './vsd-structure.js';
export type { VsdGeometryFlags, VsdNewGeometryRow } from './vsd-geometry-edit.js';
export type { VsdFont, VsdStyle, VsdStyleIds } from './vsd-styles.js';
export type { VsdConnection } from './vsd-connections.js';
export type { VsdComment, VsdCommentChanges, VsdNewComment } from './vsd-comments.js';
export type { VsdContainerResize, VsdNewContainer } from './vsd-containers.js';
export type { VsdFormulaLocale, VsdFormulaSettings, VsdTextMeasure, VsdTextMeasureRequest } from './vsd-formula-settings.js';
export type { VsdConnectorRouting, VsdSimpleRoute } from './vsd-routing.js';
export type { VsdActionChanges, VsdActionRow, VsdConnectionPoint, VsdHyperlinkChanges, VsdHyperlinkRow, VsdPropertyChanges, VsdPropertyRow, VsdRowValue, VsdUserChanges, VsdUserRow } from './vsd-rows.js';
export type { VsdNewPage, VsdPageUnit } from './vsd-pages.js';
export type { VsdCurvePoint, VsdNurbsPoint } from './vsd-geometry.js';
export type { VsdCharacterFormat, VsdColor, VsdFillFormat, VsdLayer, VsdLineFormat, VsdParagraphFormat, VsdPicture, VsdTextBlockFormat, VsdTextRun } from './vsd-format.js';
export type { VsdCharacterChanges, VsdFillChanges, VsdLayerChanges, VsdLineChanges, VsdParagraphChanges, VsdRgb, VsdTextBlockChanges, VsdTextRange } from './vsd-format-edit.js';
export * from './ole2-parser-types.js';
export * from './ole2-parser-write.js';
export * from './ole2-tree-write.js';
export {
	buildCompoundFileParts, type CompoundFileParts, type CompoundFilePartsNode, type CompoundFileReadableStream, type CompoundFileStreamData, type CompoundFileStreamSource,
} from './ole2-tree-parts.js';
export {
	CompoundFile, CompoundFileIoError, CompoundFileStreamReader, openCompoundFile, type CompoundFileBlob, type CompoundFileEntryMetadata, type CompoundFileHandle, type CompoundFileInput,
	type CompoundFileOpenOptions, type CompoundFilePath, type CompoundFileSource, type CompoundFileSyncHandle, type CompoundFileTarget,
} from './cfb-file.js';
export { clearUnusedSectors } from './cfb-in-place.js';
export { convertSvgToEmf, isSvg, type SvgConversionOptions } from './svg-to-emf.js';
export * from './doc-sprm.js';
export * from './doc-char-props.js';
export * from './doc-para-props.js';
export * from './doc-fkp-runs.js';
export * from './doc-fonts.js';
export * from './doc-styles.js';
export * from './doc-style-resolve.js';
export * from './doc-lists.js';
export type { DocListNumber } from './doc-list-numbers.js';
export * from './doc-formatting.js';
export * from './ole-document-doc-cfb.js';
export * from './ole-document-doc-cp1252.js';
export * from './ole-document-doc-editor.js';
export * from './ole-document-doc-fib.js';
export * from './ole-document-doc-fkp.js';
export * from './ole-document-doc-pieces.js';
export * from './legacy-excel-types.js';
export * from './legacy-excel-cfb.js';
export * from './legacy-excel-biff8.js';
export * from './legacy-excel-biff8-writer.js';
export * from './legacy-office-detect.js';
export * from './legacy-ppt-record-stream.js';
export * from './legacy-ppt-record-types.js';
export * from './legacy-ppt-writer.js';
export * from './ole-summary-properties.js';
export {
	FMTID_DOCUMENT_SUMMARY_INFORMATION, FMTID_SUMMARY_INFORMATION, FMTID_USER_DEFINED_PROPERTIES, OLE_PROPERTY_TYPES,
} from './ole-property-types.js';
export type {
	OleArrayDimension, OleProperty, OlePropertyDamage, OlePropertyEdit, OlePropertyEditFailure, OlePropertyEditOptions, OlePropertyReadOptions, OlePropertyEditResult, OlePropertyScalar, OlePropertySet,
	OlePropertySetStream, OlePropertyTypeName, OlePropertyValue,
} from './ole-property-types.js';
export { createOlePropertySetStream, editOlePropertySets, readOlePropertySets } from './ole-property-sets.js';
export {
	createOlePropertySetStorage, editOlePropertySetStorage, listOlePropertySets, olePropertySetName, readOlePropertySetStorage, type OlePropertyElement, type OlePropertySetLocation, type OlePropertySetStorage,
	type OlePropertyStorageCreateOptions, type OlePropertyStorageEdit, type OlePropertyStorageElement, type OlePropertyStorageFailure, type OlePropertyStorageResult,
} from './ole-property-storage.js';
export * from './ole-document-properties.js';
export * from './legacy-office-metadata.js';
export * from './legacy-visio-inspect.js';
export * from './legacy-publisher-inspect.js';
export { readCompoundFileStream, replaceCompoundFileStream } from './ole2-stream-edit.js';
export {
	resizeCompoundFileStream, type CompoundFileStreamResizeFailure, type CompoundFileStreamResizeOptions, type CompoundFileStreamResizeResult,
} from './ole2-stream-resize.js';
export * from './legacy-ppt-writer.js';
export * from './legacy-excel-workbook.js';
export { readXlsWorkspace, type XlsWorkspace, type XlsWorkspaceFile } from './legacy-excel-old-workspace.js';
export * from './legacy-ppt-text.js';
export * from './legacy-ppt-text-salvage.js';
export * from './legacy-ppt-recover.js';
export * from './legacy-ppt-text-replace.js';
export * from './legacy-excel-biff8-edit.js';
export { createXlsNumericCell } from './legacy-excel-create-numeric-cell.js';
export type { XlsCreateNumericCell, XlsCreateNumericCellFailure, XlsCreateNumericCellResult } from './legacy-excel-create-numeric-cell.js';
export * from './legacy-excel-create-cell.js';
export * from './legacy-excel-string-scalar-conversion.js';
export * from './legacy-excel-preserved-string-cell.js';
export * from './doc-objects-types.js';
export { readDocObjects } from './doc-objects.js';
export { parseFieldInstruction } from './doc-field-instruction.js';
export type { ParsedInstruction } from './doc-field-instruction.js';
export { readDocFields } from './doc-fields.js';
export { readDocBookmarks } from './doc-bookmarks.js';
export { readInlinePictures } from './doc-pictures.js';
export { readOleObjects, readCompObjProgId } from './doc-ole-objects.js';
export { readDocDrawing, readFloatingShapes } from './doc-shapes.js';
export { decodeBlip, decodeBStore } from './doc-blip.js';
export { inflateZlib, inflateRaw, DocInflateError } from './doc-inflate.js';
export { openDocObjects } from './doc-objects-context.js';
export type { DocObjectsContext } from './doc-objects-context.js';
export * from './doc-brc.js';
export * from './doc-limits.js';
export * from './doc-papx-index.js';
export * from './doc-story.js';
export * from './doc-table-props.js';
export * from './doc-tables.js';
export * from './doc-sections.js';
export * from './doc-headers-footers.js';
export * from './doc-notes.js';
export * from './doc-structure.js';
export * from './doc-model-types.js';
export { readDocModel } from './doc-model.js';
export * from './vba.js';
