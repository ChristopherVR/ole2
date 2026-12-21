export { parseOle2 as parseCompoundFile } from './ole2-parser-read.js';
export * from './ole2-document.js';
export * from './ole2-document-base.js';
export * from './doc-document.js';
export type * from './doc-edit-format-types.js';
export type {
	DocEditableBookmark, DocEditableCell, DocEditableComment, DocEditableContainer, DocEditableField, DocEditableHeaderFooter,
	DocEditableNote, DocEditableParagraph, DocEditableList, DocEditableListLevel, DocEditableRow, DocEditableRun, DocEditableSection, DocEditableStyle, DocEditableTable, DocEditableTextBox,
	DocNewParagraphOptions,
} from './doc-edit-handles.js';
export type { DocCellFormatChange, DocRowFormatChange, DocSectionFormatChange } from './doc-edit-layout.js';
export type { DocNewColumnOptions, DocNewTableOptions } from './doc-edit-tables.js';
export type { DocListLevelFormatChange } from './doc-edit-lists.js';
export type { NewCommentOptions as DocNewCommentOptions } from './doc-edit-notes.js';
export type { StyleChange as DocStyleFormatChange } from './doc-edit-styles.js';
export * from './xls-document.js';
export * from './ppt-document.js';
export * from './vsd-document.js';
export { VsdError, type VsdTransform, type VsdEndpoints, type VsdGeometry, type VsdGeometryRow, type VsdEllipseGeometry, type VsdCurveGeometry, type VsdGeometrySection } from './vsd-reader.js';
export type { VsdCurvePoint, VsdNurbsPoint } from './vsd-geometry.js';
export type { VsdCharacterFormat, VsdColor, VsdFillFormat, VsdLayer, VsdLineFormat, VsdParagraphFormat, VsdPicture, VsdTextBlockFormat, VsdTextRun } from './vsd-format.js';
export type { VsdCharacterChanges, VsdFillChanges, VsdLayerChanges, VsdLineChanges, VsdParagraphChanges, VsdRgb, VsdTextBlockChanges, VsdTextRange } from './vsd-format-edit.js';
export * from './ole2-parser-types.js';
export * from './ole2-parser-write.js';
export * from './ole2-tree-write.js';
export * from './doc-sprm.js';
export * from './doc-char-props.js';
export * from './doc-para-props.js';
export * from './doc-fkp-runs.js';
export * from './doc-fonts.js';
export * from './doc-styles.js';
export * from './doc-style-resolve.js';
export * from './doc-lists.js';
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
	OleProperty, OlePropertyEdit, OlePropertyEditFailure, OlePropertyEditResult, OlePropertyScalar, OlePropertySet,
	OlePropertySetStream, OlePropertyTypeName, OlePropertyValue,
} from './ole-property-types.js';
export { createOlePropertySetStream, editOlePropertySets, readOlePropertySets } from './ole-property-sets.js';
export * from './ole-document-properties.js';
export * from './legacy-office-metadata.js';
export * from './legacy-visio-inspect.js';
export * from './legacy-publisher-inspect.js';
export * from './ole2-stream-edit.js';
export * from './ole2-stream-resize.js';
export * from './legacy-ppt-writer.js';
export * from './legacy-excel-workbook.js';
export * from './legacy-ppt-text.js';
export * from './legacy-ppt-text-salvage.js';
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
