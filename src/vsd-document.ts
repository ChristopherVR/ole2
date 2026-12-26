/** Binary Visio v11 model: stored values, with formats resolved through masters and styles. */
import type { VbaDocument } from './vba-document.js';
import { vsdVba } from './vba-store-vsd.js';
import { leadAfterVsdDeletion, leadAroundVsdShape, leadBeforeVsdConnector } from './vsd-route-events.js';
import { deleteVsdShapeOrGuide, duplicateVsdShapeWithComments } from './vsd-shape-lifecycle.js';
import { addVsdComment, deleteVsdComment, editVsdComment, readVsdComments, type VsdComment, type VsdCommentChanges, type VsdNewComment } from './vsd-comments.js';
import { addVsdContainer, editVsdMember, isVsdContainer, moveVsdContainer, readVsdContainers, readVsdMembers, resizeVsdContainer, type VsdNewContainer } from './vsd-containers.js';
import { withVsdFormulaSettings, type VsdFormulaSettings } from './vsd-formula-settings.js';
import { isMarkedNewVsdDrawing, withVsdRouting, type VsdConnectorRouting, type VsdSimpleRoute } from './vsd-routing.js';
import { copyVsdMasterFrom } from './vsd-transfer.js';
import { upgradeVsdDrawing } from './vsd-upgrade.js';
import { compactVsdDrawing, type VsdCompactOptions } from './vsd-compact.js';
import { Ole2DocumentBase, UnsupportedOle2EditError, type Ole2DocumentCapabilities } from './ole2-document-base.js';
import { isVsdBareStream, readVsdDrawing, validateVsdInput, VsdError, type VsdDrawingData, type VsdVersion, type VsdShapeKind, type VsdEndpoints, type VsdTransform, type VsdGeometry, type VsdGeometrySection } from './vsd-reader.js';
import { addVsdMasterContainer } from './vsd-gallery-containers.js';
import { replaceVsdShapeText, replaceVsdShapeTransform } from './vsd-writer.js';
import { editVsdEndpoints, editVsdGeometryRow, refreshVsdTextReaders, VsdPageSheets } from './vsd-shape-edit.js';
import { readVsdNamedCell, setVsdFormula, type VsdCell, type VsdFormulaResult } from './vsd-cell-edit.js';
import { readVsdNames, VsdFormats, type VsdCharacterFormat, type VsdFillFormat, type VsdLayer, type VsdLineFormat, type VsdParagraphFormat, type VsdPicture, type VsdTextBlockFormat, type VsdTextRun } from './vsd-format.js';
import { editVsdCharacters, editVsdFill, editVsdLayer, editVsdLine, editVsdParagraphs, editVsdTextBlock, type VsdCharacterChanges, type VsdFillChanges, type VsdLayerChanges, type VsdLineChanges, type VsdParagraphChanges, type VsdTextBlockChanges, type VsdTextRange } from './vsd-format-edit.js';
import type { VsdCurvePoint, VsdNurbsPoint } from './vsd-geometry.js';
import { addVsdGeometryRow, addVsdGeometrySection, deleteVsdGeometryRow, deleteVsdGeometrySection, editVsdGeometryFlags, editVsdGeometryPoints, type VsdGeometryFlags, type VsdNewGeometryRow } from './vsd-geometry-edit.js';
import { addVsdConnector, connectVsdPoint, disconnectVsdShape } from './vsd-connect.js';
import { readVsdGlue, type VsdConnection } from './vsd-connections.js';
import { addVsdConnectionPoint, deleteVsdAction, deleteVsdConnectionPoint, deleteVsdProperty, deleteVsdUserRow, editVsdConnectionPoint, readVsdActions, readVsdConnectionPoints, readVsdProperties, readVsdUserRows, setVsdAction, setVsdProperty, setVsdUserRow, type VsdActionChanges, type VsdActionRow, type VsdConnectionPoint, type VsdPropertyChanges, type VsdPropertyRow, type VsdUserChanges, type VsdUserRow, deleteVsdHyperlink, readVsdHyperlinks, setVsdHyperlink, type VsdHyperlinkChanges, type VsdHyperlinkRow } from './vsd-rows.js';
import { deleteVsdField, editVsdField, insertVsdField, readVsdFields, type VsdFieldChanges, type VsdTextField } from './vsd-fields.js';
import { addVsdLayer, deleteVsdLayer, joinVsdMasterLayers, renameVsdLayer, setVsdShapeLayers } from './vsd-layers.js';
import { replaceVsdPicture } from './vsd-pictures.js';
import { addVsdFont, addVsdStyle, deleteVsdFont, deleteVsdStyle, markVsdFont, readVsdFonts, readVsdStyleIds, readVsdStyles, setVsdShapeStyles, type VsdFont, type VsdStyle, type VsdStyleIds } from './vsd-styles.js';
import { addVsdPage, deleteVsdPage, duplicateVsdPage, editVsdBackPage, editVsdPageScale, editVsdPageSize, moveVsdPage, readVsdBackPage, readVsdPageOrder, renameVsdPage, type VsdNewPage } from './vsd-pages.js';
import { addVsdMaster, addVsdMasterFromShape, deleteVsdMaster, duplicateVsdMaster, editVsdMaster, openVsdMaster, readVsdMasterText, renameVsdMaster, setVsdMasterIcon, setVsdMasterText } from './vsd-masters.js';
import type { VsdIconColor } from './vsd-icon.js';
import { addVsdMasterInstance, addVsdShape, reorderVsdShape, readVsdShapeName, renameVsdShape, type VsdNewShape, type VsdPoint } from './vsd-structure.js';
import type { VsdSheet } from './vsd-sheet.js';

/** Replaces a document's bytes through a function of the current ones, or refuses atomically. */
type VsdEdit = (prepare: (bytes: Uint8Array) => Uint8Array, invalidReason: string) => void;
/** Runs an edit that creates something and returns its id. */
type VsdCreate = (prepare: (bytes: Uint8Array) => { bytes: Uint8Array; id: number }, invalidReason: string) => number;
/** Stored cell numbers of each editable geometry row value. */
const GEOMETRY_CELLS: Readonly<Record<string, readonly string[]>> = Object.freeze({
 moveTo: ['x','y'], lineTo: ['x','y'], arcTo: ['x','y','bow'], ellipse: ['centerX','centerY','leftX','leftY','topX','topY'],
 infiniteLine: ['x','y','secondX','secondY'], ellipticalArcTo: ['x','y','controlX','controlY','axisAngle','axisRatio'], splineStart: ['x','y','secondKnot','firstKnot','lastKnot'], splineKnot: ['x','y','knot'],
 polylineTo: ['x','y'], nurbsTo: ['x','y','knot','weight','firstKnot','firstWeight'],
});

/** Reads of one shape in the current drawing, shared by the format getters. */
interface VsdShapeSource { readonly page: { shape(id: number): VsdShape }; readonly pageData: VsdDrawingData['pages'][number]; readonly formats: VsdFormats; readonly sheet: VsdSheet; readonly sheets: VsdPageSheets }

function requireVersion(formats: VsdFormats, least: number): void {
 const { version } = formats.drawing;
 if (version < least) throw new VsdError(`version-${version}`);
}

export class VsdShape {
 #source:()=>VsdShapeSource; #read: () => VsdDrawingData['pages'][number]['shapes'][number]; #editText:(text:string)=>void; #editTransform:(value:VsdTransform)=>void; #pageAt:()=>number; #edit:VsdEdit;
 constructor(readonly id: number, pageId: () => number, edit: VsdEdit, read: () => VsdDrawingData['pages'][number]['shapes'][number], editText: (text:string)=>void, editTransform: (value:VsdTransform)=>void, source: ()=>VsdShapeSource) { this.#read=read;this.#source=source;this.#editText=editText;this.#editTransform=editTransform;this.#pageAt=pageId;this.#edit=edit;Object.freeze(this); }
 get #pageId(): number { return this.#pageAt(); }
 /** Versions 2 to 6 are read as far as their layout is known. */
 #since(version: number): void { requireVersion(this.#source().formats, version); }
 get kind(): VsdShapeKind { return this.#read().kind; }
 /** Stored name; Visio shows a shape without one as `Sheet.<id>`. Names are unique within an owner. */
 get name(): string | undefined { const {formats,pageData}=this.#source(); return readVsdShapeName(pageData, this.id, formats); }
 set name(value: string) { this.#edit(bytes => renameVsdShape(bytes, this.#pageId, this.id, value), 'invalid-name'); }
 get coordinateSpace(): 'shape-local' { return this.#read().coordinateSpace; }
 get transformCoordinateSpace(): 'parent-local' {return 'parent-local';}
 get parentId():number|undefined{return this.#read().parentId;}
 get masterPageId():number|undefined{return this.#read().masterPageId;}
 get masterShapeId():number|undefined{return this.#read().masterShapeId;}
 get unsupportedGeometry():boolean{return this.#read().unsupportedGeometry;}
 get text(): string | undefined { return this.#read().text; }
 set text(value: string) { this.#editText(value); }
 get transform(): Readonly<VsdTransform> | undefined { const value=this.#read().transform; return value && Object.freeze({...value}); }
 /** Read any ShapeSheet cell by its Visio name, such as `Width`, `User.Total` or `Geometry1.X2`. */
 cell(name: string): VsdCell { return readVsdNamedCell(this.#source().sheets, this.id, name); }
 /** Give a cell a formula as Visio writes it in English, such as `Width*0.5`. Its result is calculated,
  * and so are the cells that read it. A formula that cannot be calculated needs a `result` to store. */
 setFormula(name: string, formula: string, result?: VsdFormulaResult): void { this.#edit(bytes => setVsdFormula(bytes, this.#pageId, this.id, name, formula, result), 'invalid-formula'); }
 /** Changed values become constants. Unchanged ones keep their formulas and may be recalculated,
  * so a new width also moves a local pin that is stored as `Width*0.5`. */
 set transform(value: VsdTransform) { this.#editTransform(value); }
 /** Ends of a one-dimensional shape; undefined for other shapes. */
 get endpoints(): Readonly<VsdEndpoints> | undefined { const value=this.#read().endpoints; return value && Object.freeze({...value}); }
 set endpoints(value: VsdEndpoints) {
  this.#edit(bytes => {
   const {beginX,beginY,endX,endY} = value;
   return editVsdEndpoints(bytes, this.#pageId, this.id, {beginX,beginY,endX,endY});
  }, 'invalid-endpoints');
 }
 /** Stored text, or the master shape's text while this shape has none of its own. */
 get effectiveText(): string | undefined { return this.text ?? this.#source().sheet.master?.shape.text; }
 /** Line values in effect: the shape's own, its master's or its style's. */
 get line(): VsdLineFormat | undefined { const {formats,sheet}=this.#source(); return formats.line(sheet); }
 get fill(): VsdFillFormat | undefined { const {formats,sheet}=this.#source(); return formats.fill(sheet); }
 get textBlock(): VsdTextBlockFormat | undefined { const {formats,sheet}=this.#source(); return formats.textBlock(sheet); }
 /** Character formats over `effectiveText`. */
 get characterRuns(): readonly VsdTextRun<VsdCharacterFormat>[] { const {formats,sheet}=this.#source(); return formats.characters(sheet, this.effectiveText?.length ?? 0); }
 get paragraphRuns(): readonly VsdTextRun<VsdParagraphFormat>[] { const {formats,sheet}=this.#source(); return formats.paragraphs(sheet, this.effectiveText?.length ?? 0); }
 /** Indexes into the page's `layers`. */
 get layerIndexes(): readonly number[] { const {formats,sheet}=this.#source(); return formats.layerIndexes(sheet); }
 /** Put the shape on exactly these layers of the page. */
 setLayerIndexes(indexes: readonly number[]): void { this.#edit(bytes => setVsdShapeLayers(bytes, this.#pageId, this.id, indexes), 'invalid-layer'); }
 /** Styles of this shape's own line, fill and text; a master instance without them has its master's. */
 get styleIds(): VsdStyleIds { const {sheet}=this.#source(); return readVsdStyleIds(sheet.block.bytes, sheet.header); }
 /** Give the shape other styles. Values that it sets itself stay. */
 setStyles(ids: VsdStyleIds): void { this.#edit(bytes => setVsdShapeStyles(bytes, this.#pageId, this.id, ids), 'invalid-style'); }
 get picture(): VsdPicture | undefined { const {formats,sheet}=this.#source(); return formats.picture(sheet); }
 /** Put another PNG, JPEG, GIF or TIFF file in this picture, which keeps its size and cropping. */
 setPicture(data: Uint8Array): void { this.#edit(bytes => replaceVsdPicture(bytes, this.#pageId, this.id, data), 'invalid-picture'); }
 /** Give the shape its own values; those left out stay as they are. */
 setLine(changes: VsdLineChanges): void { this.#edit(bytes => editVsdLine(bytes, this.#pageId, this.id, changes), 'invalid-format-value'); }
 setFill(changes: VsdFillChanges): void { this.#edit(bytes => editVsdFill(bytes, this.#pageId, this.id, changes), 'invalid-format-value'); }
 setTextBlock(changes: VsdTextBlockChanges): void { this.#edit(bytes => refreshVsdTextReaders(editVsdTextBlock(bytes, this.#pageId, this.id, changes), this.#pageId, this.id), 'invalid-format-value'); }
 /** Format the characters of a range of `effectiveText`, or all of them. */
 setCharacterFormat(changes: VsdCharacterChanges, range?: VsdTextRange): void { this.#edit(bytes => {
  const next = refreshVsdTextReaders(editVsdCharacters(bytes, this.#pageId, this.id, changes, range), this.#pageId, this.id), {fontId} = changes;
  return fontId === undefined ? next : markVsdFont(next, this.#pageId, fontId);
 }, 'invalid-format-value'); }
 /** Format every paragraph that a range touches, or all of them. */
 setParagraphFormat(changes: VsdParagraphChanges, range?: VsdTextRange): void { this.#edit(bytes => refreshVsdTextReaders(editVsdParagraphs(bytes, this.#pageId, this.id, changes, range), this.#pageId, this.id), 'invalid-format-value'); }
 /** Change coordinates of one row of `geometrySections[sectionIndex]`, found by its row id. */
 setGeometryRow(sectionIndex: number, rowId: number, values: Readonly<Record<string, number>>): void {
  this.#edit(bytes => {
   const row = this.#read().geometrySections[sectionIndex]?.rows.find(item => item.id === rowId);
   if (!row) throw new VsdError('missing-geometry-row');
   const names = GEOMETRY_CELLS[row.kind]!, cells = new Map<number, number>();
   for (const [name, value] of Object.entries(values)) {
    const cell = names.indexOf(name);
    if (cell < 0) throw new VsdError('invalid-geometry-value');
    cells.set(cell, value);
   }
   return editVsdGeometryRow(bytes, this.#pageId, this.id, sectionIndex, rowId, cells);
  }, 'invalid-geometry');
 }
 /** Copy this shape, with everything in it, to a place `offset` inches away; returns the copy.
  * Ends that were glued to shapes outside the copy become loose. */
 duplicate(offset: VsdPoint = { x: 0.25, y: -0.25 }): VsdShape {
  const {page}=this.#source();
  return page.shape(this.#create(bytes => duplicateVsdShapeWithComments(bytes, this.#pageId, this.id, offset), 'invalid-offset'));
 }
 /** Delete this shape, with everything in it and the comments on it. Connectors that were glued to it stay in
  * place, and formulas of other shapes that read it become constants with their last value. */
 delete(): void { this.#edit(bytes => leadAfterVsdDeletion(bytes, this.#pageId, this.id, left => deleteVsdShapeOrGuide(left, this.#pageId, this.id)), 'edit-failed'); }
 /** Insert a row into `geometrySections[sectionIndex].rows`, in front of position `index` or at the end;
  * returns its id. Coordinates follow the size of the shape from then on, as for drawn shapes. */
 addGeometryRow(sectionIndex: number, row: VsdNewGeometryRow, index?: number): number { return this.#create(bytes => addVsdGeometryRow(bytes, this.#pageId, this.id, sectionIndex, row, index), 'invalid-geometry'); }
 /** Delete a row. Refused for the first row of a path and for rows that formulas read. */
 deleteGeometryRow(sectionIndex: number, rowId: number): void { this.#edit(bytes => deleteVsdGeometryRow(bytes, this.#pageId, this.id, sectionIndex, rowId), 'invalid-geometry'); }
 /** Add a path behind the others; returns its index in `geometrySections`. */
 addGeometrySection(rows: readonly VsdNewGeometryRow[], flags?: VsdGeometryFlags): number { return this.#create(bytes => addVsdGeometrySection(bytes, this.#pageId, this.id, rows, flags), 'invalid-geometry'); }
 deleteGeometrySection(sectionIndex: number): void { this.#edit(bytes => deleteVsdGeometrySection(bytes, this.#pageId, this.id, sectionIndex), 'invalid-geometry'); }
 /** Say whether a path is filled, outlined and shown; flags left out stay as they are. */
 setGeometryFlags(sectionIndex: number, flags: VsdGeometryFlags): void { this.#edit(bytes => editVsdGeometryFlags(bytes, this.#pageId, this.id, sectionIndex, flags), 'invalid-geometry'); }
 /** Replace the `points` of a polyline or NURBS row, in the units in which they are read. */
 setGeometryPoints(sectionIndex: number, rowId: number, points: readonly (VsdCurvePoint | VsdNurbsPoint)[]): void { this.#edit(bytes => editVsdGeometryPoints(bytes, this.#pageId, this.id, sectionIndex, rowId, points), 'invalid-geometry'); }
 #create(prepare: Parameters<VsdCreate>[0], reason: string): number { let id = -1; this.#edit(bytes => { const result = prepare(bytes); id = result.id; return result.bytes; }, reason); return id; }
 /** User-defined cells, including those of the master. */
 get userRows(): readonly VsdUserRow[] { const {sheets,sheet}=this.#source(); return readVsdUserRows(sheet, sheets); }
 /** Change a user-defined cell, or add it. Numbers are stored in the unit that the cell has. */
 setUserRow(name: string, changes: VsdUserChanges): void { this.#edit(bytes => setVsdUserRow(bytes, this.#pageId, this.id, name, changes), 'invalid-row-value'); }
 deleteUserRow(name: string): void { this.#edit(bytes => deleteVsdUserRow(bytes, this.#pageId, this.id, name), 'invalid-row-value'); }
 /** Shape data, which older versions call custom properties. */
 get properties(): readonly VsdPropertyRow[] { const {sheets,sheet}=this.#source(); return readVsdProperties(sheet, sheets); }
 /** Change a field of shape data, or add it. */
 setProperty(name: string, changes: VsdPropertyChanges): void { this.#edit(bytes => setVsdProperty(bytes, this.#pageId, this.id, name, changes), 'invalid-row-value'); }
 deleteProperty(name: string): void { this.#edit(bytes => deleteVsdProperty(bytes, this.#pageId, this.id, name), 'invalid-row-value'); }
 /** Entries of the shape's shortcut menu. */
 get actions(): readonly VsdActionRow[] { const {sheets,sheet}=this.#source(); return readVsdActions(sheet, sheets); }
 /** Change an action, or add it. */
 setAction(name: string, changes: VsdActionChanges): void { this.#edit(bytes => setVsdAction(bytes, this.#pageId, this.id, name, changes), 'invalid-row-value'); }
 deleteAction(name: string): void { this.#edit(bytes => deleteVsdAction(bytes, this.#pageId, this.id, name), 'invalid-row-value'); }
 /** Fields in `effectiveText`, which holds U+FFFC in place of each. */
 get hyperlinks(): readonly VsdHyperlinkRow[] { const {sheets,sheet}=this.#source(); return readVsdHyperlinks(sheet, sheets); }
 /** Change a hyperlink, or add one when the shape has none with this name. */
 setHyperlink(name: string, changes: VsdHyperlinkChanges): void { this.#edit(bytes => setVsdHyperlink(bytes, this.#pageId, this.id, name, changes), 'invalid-row-value'); }
 deleteHyperlink(name: string): void { this.#edit(bytes => deleteVsdHyperlink(bytes, this.#pageId, this.id, name), 'invalid-row-value'); }
 /** Whether Visio treats this shape as a container or a list. */
 get isContainer(): boolean { return this.userRows.some(row => row.name === 'msvStructureType' && isVsdContainer(row.value)); }
 /** Ids of the shapes that lie in this container. */
 get containerMembers(): readonly number[] { this.#since(11); return readVsdMembers(this.#source().sheet); }
 /** Ids of the containers that this shape is in. */
 get containers(): readonly number[] { this.#since(11); return readVsdContainers(this.#source().sheet); }
 #requireContainer(): void { if (!this.isContainer) throw new UnsupportedOle2EditError('not-a-container'); }
 /** Put a shape into this container. The frame keeps its size unless `resize` is given: `'setting'` follows what
  * the container is set to do, and `'expand'` makes room for the shape in any case. */
 addContainerMember(shapeId: number, options: { readonly resize?: 'setting' | 'expand' } = {}): void { this.#requireContainer(); this.#edit(bytes => editVsdMember(bytes, this.#pageId, this.id, shapeId, true, options.resize), 'invalid-container'); }
 /** Give this container the size that its members need, as Visio's "Fit to Contents". */
 fitContainer(): void { this.#requireContainer(); this.#edit(bytes => resizeVsdContainer(bytes, this.#pageId, this.id, false), 'invalid-container'); }
 /** Make this container larger where members, or only those named, need more room. */
 expandContainer(shapeIds?: readonly number[]): void { this.#requireContainer(); this.#edit(bytes => resizeVsdContainer(bytes, this.#pageId, this.id, true, shapeIds), 'invalid-container'); }
 /** Move this container with everything in it, as when someone drags it in Visio. */
 moveContainer(x: number, y: number): void { this.#requireContainer(); this.#edit(bytes => moveVsdContainer(bytes, this.#pageId, this.id, x, y), 'invalid-container'); }
 removeContainerMember(shapeId: number): void { this.#requireContainer(); this.#edit(bytes => editVsdMember(bytes, this.#pageId, this.id, shapeId, false), 'invalid-container'); }
 /** Put this shape at a position among the shapes of its page or group; 0 is at the back. */
 reorder(index: number): void { this.#edit(bytes => reorderVsdShape(bytes, this.#pageId, this.id, index), 'invalid-shape-index'); }
 get fields(): readonly VsdTextField[] { return readVsdFields(this.#source().sheets, this.id); }
 /** Put a field into the text in front of `position`; returns its index in `fields`. The format is a picture
  * such as `0.00 u` or the number of one of Visio's own formats, by default the value as it is. */
 insertField(position: number, formula: string, format?: string | number): number { return this.#create(bytes => insertVsdField(bytes, this.#pageId, this.id, position, formula, format), 'invalid-field'); }
 setField(index: number, changes: VsdFieldChanges): void { this.#edit(bytes => editVsdField(bytes, this.#pageId, this.id, index, changes), 'invalid-field'); }
 /** Take a field out of the text. */
 deleteField(index: number): void { this.#edit(bytes => deleteVsdField(bytes, this.#pageId, this.id, index), 'invalid-field'); }
 get connectionPoints(): readonly VsdConnectionPoint[] { return readVsdConnectionPoints(this.#source().sheet); }
 /** Add a connection point that follows the size of the shape; returns its index. */
 addConnectionPoint(point: VsdPoint): number { return this.#create(bytes => addVsdConnectionPoint(bytes, this.#pageId, this.id, point), 'invalid-connection-point'); }
 /** Move a connection point to a fixed place, along with the ends that are glued to it. */
 setConnectionPoint(index: number, point: Partial<VsdPoint>): void { this.#edit(bytes => editVsdConnectionPoint(bytes, this.#pageId, this.id, index, point), 'invalid-connection-point'); }
 deleteConnectionPoint(index: number): void { this.#edit(bytes => deleteVsdConnectionPoint(bytes, this.#pageId, this.id, index), 'invalid-connection-point'); }
 /** Shapes that this connector is glued to. */
 get connections(): readonly VsdConnection[] { return Object.freeze(readVsdGlue(this.#source().sheet).map(item => Object.freeze(item))); }
 /** Glue an end of this line to a connection point of another shape. The end moves there now, and with
  * the shape later on. */
 connect(end: VsdConnection['end'], shapeId: number, pointIndex: number): void { this.#edit(bytes => connectVsdPoint(bytes, this.#pageId, this.id, end, shapeId, pointIndex), 'invalid-connection'); }
 /** Take the glue off one end or both. They stay where they are. */
 disconnect(end?: VsdConnection['end']): void { this.#edit(bytes => disconnectVsdShape(bytes, this.#pageId, this.id, end), 'invalid-connection'); }
 /** Validated drawing order of this owner's explicit children; undefined when unresolved. */
 get childShapeIds():readonly number[]|undefined {const ids=this.#read().childShapeIds;return ids&&Object.freeze([...ids]);}
 get shapeOrderIssue():string|undefined{return this.#read().shapeOrderIssue;}
 /** Explicit stored sections, including visibility flags; no rendered path evaluation. */
 get geometrySections(): readonly VsdGeometrySection[] { return Object.freeze(this.#read().geometrySections.map(section=>Object.freeze({...section,rows:Object.freeze(section.rows.map(row=>Object.freeze({...row})))}))); }
 get geometry(): readonly VsdGeometry[] { return Object.freeze(this.#read().geometry.map(row=>Object.freeze({...row}))); }
}
export class VsdPage {
 #sheets:()=>VsdPageSheets; #shapes:()=>readonly VsdShape[]; #read:()=>VsdDrawingData['pages'][number]; #formats:()=>VsdFormats; #edit:VsdEdit; #create:VsdCreate; #pageAt:(id:number)=>VsdPage;
 constructor(readonly id: number, shapes: ()=>readonly VsdShape[], read: ()=>VsdDrawingData['pages'][number], formats: ()=>VsdFormats, edit: VsdEdit, pageAt: (id:number)=>VsdPage, sheets: ()=>VsdPageSheets) {this.#sheets=sheets;this.#read=read;this.#formats=formats;this.#edit=edit;this.#shapes=shapes;this.#pageAt=pageAt;this.#create=(prepare,reason)=>{let id=-1;edit(bytes=>{const result=prepare(bytes);id=result.id;return result.bytes;},reason);return id;}; Object.freeze(this); }
 /** Every shape of the page, group members included. A handle stays valid until its shape is deleted. */
 get shapes(): readonly VsdShape[] { return this.#shapes(); }
 shape(id: number): VsdShape { const shape=this.shapes.find(item=>item.id===id); if(!shape)throw new VsdError('missing-shape'); return shape; }
 /** Add a rectangle, ellipse, line, polyline, text or picture on top of the other shapes. A picture is a PNG,
  * JPEG, GIF or TIFF file. Lengths are inches
  * from the lower left corner of the page, and the new shape has the drawing's default styles. */
 addShape(shape: VsdNewShape): VsdShape { return this.shape(this.#create(bytes=>addVsdShape(bytes,this.id,shape),'invalid-shape')); }
 /** Place an instance of one of the document's `masters` with its pin at a point. */
 addMasterInstance(masterId: number, pin: VsdPoint): VsdShape { return this.shape(this.#create(bytes=>{const added=joinVsdMasterLayers(addVsdMasterInstance(bytes,this.id,masterId,pin),this.id);return{id:added.id,bytes:leadAroundVsdShape(added.bytes,this.id,added.id)};},'invalid-shape')); }
 /** Read a cell of the page itself, such as `PageWidth` or `User.Total`. */
 cell(name: string): VsdCell { return readVsdNamedCell(this.#sheets(), 0, name); }
 /** Give a cell of the page a formula; see `VsdShape.setFormula`. */
 setFormula(name: string, formula: string, result?: VsdFormulaResult): void { this.#edit(bytes=>setVsdFormula(bytes,this.id,0,name,formula,result),'invalid-formula'); }
 /** Connections of all connectors on this page. */
 get connections(): readonly VsdConnection[] { return Object.freeze(this.shapes.flatMap(shape=>shape.connections)); }
 /** Draw a connector between two upright rectangles, which must be far enough apart for a straight
  * line or a single bend. The drawing needs Visio's `Dynamic connector` master. */
 addConnector(from: number, to: number): VsdShape { return this.shape(this.#create(bytes=>joinVsdMasterLayers(addVsdConnector(from===to?bytes:leadBeforeVsdConnector(bytes,this.id,[from,to]),this.id,from,to),this.id),'invalid-connection')); }
 /** Validated top-level drawing order. The existing shapes array remains flat. */
 get topLevelShapeIds():readonly number[]|undefined {const ids=this.#read().topLevelShapeIds;return ids&&Object.freeze([...ids]);}
 get shapeOrderIssue():string|undefined{return this.#read().shapeOrderIssue;}
 get name(): string | undefined { return this.#formats().pageName(this.id); }
 set name(value: string) { this.#edit(bytes=>renameVsdPage(bytes,this.id,value),'invalid-name'); }
 /** Page shown behind this one; undefined for none. Only background pages can be used. */
 get backgroundPageId(): number | undefined { return readVsdBackPage(this.#read()); }
 set backgroundPageId(id: number | undefined) { this.#edit(bytes=>editVsdBackPage(bytes,this.id,id),'invalid-page'); }
 /** Page size in inches of the drawing. Shapes stay where they are. */
 setSize(size: { readonly width: number; readonly height: number }): void { this.#edit(bytes=>{const {width,height}=size;return editVsdPageSize(bytes,this.id,width,height);},'invalid-page-size'); }
 /** Inches of paper per inch of the drawing, which is what `scale` reads. */
 setScale(scale: number): void { this.#edit(bytes=>editVsdPageScale(bytes,this.id,scale),'invalid-page-scale'); }
 /** Copy this page with its shapes, placed behind it. */
 duplicate(name: string): VsdPage { return this.#pageAt(this.#create(bytes=>duplicateVsdPage(bytes,this.id,name),'invalid-name')); }
 /** Delete this page. The last foreground page cannot be deleted. */
 delete(): void { this.#edit(bytes=>deleteVsdPage(bytes,this.id),'edit-failed'); }
 /** Move this page to a position among the foreground pages, counted from 0. */
 move(index: number): void { this.#edit(bytes=>moveVsdPage(bytes,this.id,index),'invalid-page-index'); }
 get comments(): readonly VsdComment[] { requireVersion(this.#formats(), 11); return readVsdComments(this.#sheets()); }
 /** Comment on the page, or on one of its shapes; returns the position in `comments`. */
 addComment(comment: VsdNewComment): number { return this.#create(bytes => addVsdComment(bytes, this.id, comment), 'invalid-comment'); }
 /** Change a comment. Its date becomes the current one unless `date` is given. */
 setComment(index: number, changes: VsdCommentChanges): void { this.#edit(bytes => editVsdComment(bytes, this.id, index, changes), 'invalid-comment'); }
 deleteComment(index: number): void { this.#edit(bytes => deleteVsdComment(bytes, this.id, index), 'invalid-comment'); }
 get hyperlinks(): readonly VsdHyperlinkRow[] { const sheets=this.#sheets(); return readVsdHyperlinks(sheets.get(0), sheets); }
 setHyperlink(name: string, changes: VsdHyperlinkChanges): void { this.#edit(bytes => setVsdHyperlink(bytes, this.id, 0, name, changes), 'invalid-row-value'); }
 deleteHyperlink(name: string): void { this.#edit(bytes => deleteVsdHyperlink(bytes, this.id, 0, name), 'invalid-row-value'); }
 /** Draw a frame around shapes of the page, behind the others, as their container. */
 addContainer(shapeIds: readonly number[], options?: VsdNewContainer): VsdShape { return this.shape(this.#create(bytes=>options?.masterId===undefined?addVsdContainer(bytes,this.id,shapeIds,options):addVsdMasterContainer(bytes,this.id,shapeIds,options.masterId,options),'invalid-container')); }
 get layers(): readonly VsdLayer[] { return this.#formats().layers(this.#read().sheetRecord); }
 setLayer(index: number, changes: VsdLayerChanges): void { this.#edit(bytes => editVsdLayer(bytes, this.id, index, changes), 'invalid-format-value'); }
 /** Add a visible, printable layer; returns its index. */
 addLayer(name: string): number { return this.#create(bytes => addVsdLayer(bytes, this.id, name), 'invalid-name'); }
 renameLayer(index: number, name: string): void { this.#edit(bytes => renameVsdLayer(bytes, this.id, index, name), 'invalid-name'); }
 /** Delete a layer. Its shapes stay, and the other layers keep their indexes. */
 deleteLayer(index: number): void { this.#edit(bytes => deleteVsdLayer(bytes, this.id, index), 'edit-failed'); }
 get background(): boolean { return this.#read().background; }
 get width(): number | undefined { return this.#read().width; }
 get height(): number | undefined { return this.#read().height; }
 /** Stored internal inches multiply by scale for rendered page coordinates. */
 get scale(): number | undefined {return this.#read().scale;}
}
/** A master: a small drawing that `page.addMasterInstance` places on pages. Its shapes are edited like those
 * of a page, and instances follow in everything that they inherit. */
export class VsdMaster {
 #view:()=>VsdMasterView; #edit:VsdEdit; #create:VsdCreate; #run:VsdEdit; #shapes:(master:VsdMaster)=>readonly VsdShape[]; #masterAt:(id:number)=>VsdMaster;
 /** `run` edits the drawing, and `edit` the content of this master. */
 constructor(readonly id: number, view: ()=>VsdMasterView, shapes: (master:VsdMaster)=>readonly VsdShape[], run: VsdEdit, edit: VsdEdit, masterAt: (id:number)=>VsdMaster) {this.#view=view;this.#shapes=shapes;this.#run=run;this.#edit=edit;this.#masterAt=masterAt;this.#create=(prepare,reason)=>{let created=-1;edit(bytes=>{const result=prepare(bytes);created=result.id;return result.bytes;},reason);return created;};Object.freeze(this);}
 get name(): string | undefined { return this.#view().name; }
 set name(value: string) { this.#run(bytes=>renameVsdMaster(bytes,this.id,value),'invalid-name'); }
 /** Tip that Visio shows for the master. */
 get prompt(): string { return this.#view().text('prompt'); }
 set prompt(value: string) { this.#run(bytes=>setVsdMasterText(bytes,this.id,'prompt',value),'invalid-master-text'); }
 /** Words that Visio's search finds, separated by commas. */
 get keywords(): string { return this.#view().text('keywords'); }
 set keywords(value: string) { this.#run(bytes=>setVsdMasterText(bytes,this.id,'keywords',value),'invalid-master-text'); }
 /** Draw the icon of 32 by 32 points that a stencil shows. Visio then keeps it as it is. */
 setIcon(colorAt: VsdIconColor): void { this.#run(bytes=>setVsdMasterIcon(bytes,this.id,colorAt),'invalid-master-icon'); }
 get shapes(): readonly VsdShape[] { return this.#shapes(this); }
 shape(id: number): VsdShape { const shape=this.shapes.find(item=>item.id===id); if(!shape)throw new VsdError('missing-shape'); return shape; }
 get topLevelShapeIds(): readonly number[] | undefined { const ids=this.#view().page.topLevelShapeIds; return ids&&Object.freeze([...ids]); }
 get width(): number | undefined { return this.#view().page.width; }
 get height(): number | undefined { return this.#view().page.height; }
 setSize(size: { readonly width: number; readonly height: number }): void { this.#edit(bytes=>{const {width,height}=size;return editVsdPageSize(bytes,this.#view().page.id,width,height);},'invalid-page-size'); }
 /** Add a shape, as on a page. */
 addShape(shape: VsdNewShape): VsdShape { return this.shape(this.#create(bytes=>addVsdShape(bytes,this.#view().page.id,shape),'invalid-shape')); }
 cell(name: string): VsdCell { return readVsdNamedCell(this.#view().sheets, 0, name); }
 setFormula(name: string, formula: string, result?: VsdFormulaResult): void { this.#edit(bytes=>setVsdFormula(bytes,this.#view().page.id,0,name,formula,result),'invalid-formula'); }
 /** Copy this master. */
 duplicate(name: string): VsdMaster { let id=-1; this.#run(bytes=>{const result=duplicateVsdMaster(bytes,this.id,name);id=result.id;return result.bytes;},'invalid-name'); return this.#masterAt(id); }
 /** Delete this master. Its instances stay and keep how they look, as shapes of their own. */
 delete(): void { this.#run(bytes=>deleteVsdMaster(bytes,this.id),'edit-failed'); }
}

/** A master laid out as a page of a copy of the drawing. */
interface VsdMasterView { readonly name: string | undefined; readonly page: VsdDrawingData['pages'][number]; readonly formats: VsdFormats; readonly sheets: VsdPageSheets; text(kind: 'prompt' | 'keywords'): string }

const CAPABILITIES: Ole2DocumentCapabilities = Object.freeze({read:Object.freeze(['v11-pages','validated-page-and-group-order','explicit-shape-transform','utf16-shape-text','move-to-line-to','stored-geometry-sections-and-arc-to','stored-ellipse-rows','stored-curve-rows','effective-line-fill-text-formats','page-names-and-layers','embedded-pictures','connections','user-property-action-and-connection-point-rows','v5-v6-drawings']),write:Object.freeze(['shape-text','literal-shape-transform','dependent-shape-transform','line-endpoints','geometry-row-values','line-fill-text-formats','layers','shapes','pages','geometry-rows','styles-and-fonts','pictures','connections','user-property-action-and-connection-point-rows','text-fields','formulas','masters']),limitations:Object.freeze(['Versions 5 and 6 are read only until `upgradeVsd` converts them; formulas are evaluated only when an edit changes a cell that they read.','Drawing order may be unresolved; flat shape arrays retain physical order and group coordinates stay local.','Text edits keep the final line feed, and edited blocks hold at most 8 MiB when decoded.','Connectors follow a moved shape only along routes that are known to equal those of Visio; other moves are refused.','Shared/overlapping VSD blocks cannot be edited; native evidence covers only declared fixture edits, not full Visio fidelity.'])});
export class VsdDocument extends Ole2DocumentBase {
 #drawing: VsdDrawingData; #formats: VsdFormats; #pages: readonly VsdPage[] = []; #handles = new Map<VsdPage, readonly VsdShape[]>(); #run: VsdEdit; readonly #sheets = new Map<number, VsdPageSheets>();
 #upgraded: Uint8Array | undefined; readonly #masters = new Map<number, VsdMaster>(); readonly #masterViews = new Map<number, VsdMasterView>(); readonly #masterHandles = new Map<number, Map<number, VsdShape>>();
 get kind(): 'vsd' {return 'vsd';}
 get version(): VsdVersion {return this.#drawing.version;}
 get pages(): readonly VsdPage[] {return this.#pages;}
 page(id: number): VsdPage {const page=this.#pages.find(item=>item.id===id);if(!page)throw new VsdError('missing-page');return page;}
 /** Ids of the foreground pages in the order in which Visio shows them; `pages` is in stored order. */
 get pageOrder(): readonly number[] {return Object.freeze([...readVsdPageOrder(this.#drawing)]);}
 /** Add an empty page behind the others, or a background page. */
 addPage(page: VsdNewPage): VsdPage {return this.page(this.#create(bytes=>addVsdPage(bytes,page),'invalid-page'));}
 /** Masters by id, which is what `shape.masterPageId` refers to. */
 get masters(): readonly {readonly id:number;readonly name:string|undefined}[] {const names=readVsdNames(this.#drawing,0x1d);return Object.freeze(this.#drawing.masters.map(({id})=>Object.freeze({id,name:names.get(id)})));}
 master(id: number): VsdMaster {
  if(!this.#drawing.masters.some(master=>master.id===id))throw new VsdError('missing-master');
  let master=this.#masters.get(id);
  if(!master)this.#masters.set(id,master=new VsdMaster(id,()=>this.#masterView(id),owner=>this.#masterShapes(owner),this.#run,this.#masterEdit(id),other=>this.master(other)));
  return master;
 }
 /** Add an empty master, or one made from a copy of a shape on a page. */
 addMaster(name: string, shape?: { readonly pageId: number; readonly shapeId: number }): VsdMaster {
  return this.master(this.#create(bytes=>shape?addVsdMasterFromShape(bytes,shape.pageId,shape.shapeId,name):addVsdMaster(bytes,name),'invalid-name'));
 }
 /** Copy a master of another drawing, with the styles and fonts that it needs. */
 addMasterFrom(source: VsdDocument, masterId: number, name?: string): VsdMaster {
  if(!(source instanceof VsdDocument)||source.version!==11)throw new UnsupportedOle2EditError('invalid-source');
  return this.master(this.#create(bytes=>copyVsdMasterFrom(bytes,source.getBytes(),masterId,name),'invalid-name'));
 }
 #masterEdit(id: number): VsdEdit { return (prepare,reason)=>this.#run(bytes=>editVsdMaster(bytes,id,prepare),reason); }
 #masterView(id: number): VsdMasterView {
  let view=this.#masterViews.get(id);
  if(!view){
   if(!this.#drawing.masters.some(master=>master.id===id))throw new VsdError('stale-master');
   // The shapes of an old master are laid out in an upgraded copy, which stays out of sight.
   const current=this.version===11?this.getBytes():this.#upgraded??=upgradeVsdDrawing(this.getBytes()).bytes;
   const {bytes,pageId}=openVsdMaster(current,id),drawing={...readVsdDrawing(bytes),version:this.version},page=drawing.pages.find(item=>item.id===pageId)!,formats=new VsdFormats(drawing);
   view={name:readVsdNames(drawing,0x1d).get(id),page,formats,sheets:new VsdPageSheets(drawing,page,formats),text:kind=>readVsdMasterText(drawing,id,kind)};
   this.#masterViews.set(id,view);
  }
  return view;
 }
 #masterShapes(master: VsdMaster): readonly VsdShape[] {
  const known=this.#masterHandles.get(master.id)??new Map<number,VsdShape>();this.#masterHandles.set(master.id,known);
  const {shapes}=this.#masterView(master.id).page;
  for(const id of known.keys())if(!shapes.some(shape=>shape.id===id))known.delete(id);
  return Object.freeze(shapes.map(({id})=>{let shape=known.get(id);if(!shape)known.set(id,shape=this.#masterShape(master,id));return shape;}));
 }
 #masterShape(master: VsdMaster, id: number): VsdShape {
  const edit=this.#masterEdit(master.id),view=()=>this.#masterView(master.id);
  const read=()=>{const shape=view().page.shapes.find(item=>item.id===id);if(!shape)throw new VsdError('stale-shape');return shape;};
  return new VsdShape(id,()=>view().page.id,edit,read,text=>edit(bytes=>replaceVsdShapeText(bytes,view().page.id,id,text),'invalid-text'),value=>edit(bytes=>replaceVsdShapeTransform(bytes,view().page.id,id,value),'invalid-transform'),()=>{const {page,formats,sheets}=view();return {page:master,pageData:page,formats,sheets,sheet:formats.sheet(read(),page.shapes)};});
 }
 /** Styles by id, which is what `shape.styleIds` refers to. */
 get styles(): readonly VsdStyle[] {return readVsdStyles(this.#drawing,this.#formats);}
 /** Add a style that takes its values from other styles, by default from `No Style`; returns its id. */
 addStyle(name: string, basedOn: VsdStyleIds = {}): number {return this.#create(bytes=>addVsdStyle(bytes,name,basedOn),'invalid-style');}
 /** Delete a style that no shape and no other style uses. */
 deleteStyle(id: number): void {this.#run(bytes=>deleteVsdStyle(bytes,id),'edit-failed');}
 /** Fonts by id, which is what `fontId` of a character format refers to. */
 get fonts(): readonly VsdFont[] {return readVsdFonts(this.#drawing,this.#formats);}
 /** Add a font by name; returns its id, or the id of the font with that name. */
 addFont(name: string): number {return this.#create(bytes=>addVsdFont(bytes,name),'invalid-name');}
 /** Delete a font that no text and no style uses. */
 deleteFont(id: number): void {this.#run(bytes=>deleteVsdFont(bytes,id),'edit-failed');}
 #routing: VsdConnectorRouting = 'exact'; readonly #simpleRoutes = new Map<string, VsdSimpleRoute>();
 /** What an edit does with a routed connector whose path in Visio is not known. `exact`, the default, refuses
  * the edit. `simple` draws a plain path between the shapes and lists the connector in `simpleRoutes`. */
 get connectorRouting(): VsdConnectorRouting {return this.#routing;}
 set connectorRouting(value: VsdConnectorRouting) {if(value!=='exact'&&value!=='simple')throw new UnsupportedOle2EditError('invalid-connector-routing');this.#routing=value;}
 #formulaSettings: VsdFormulaSettings = {};
 /** What formulas need to know about the system and about fonts. Without `locale`, results that show a date or an
  * amount of money in the format of the system are refused, and without `measureText` `TEXTWIDTH` and `TEXTHEIGHT`. */
 get formulaSettings(): VsdFormulaSettings {return this.#formulaSettings;}
 set formulaSettings(value: VsdFormulaSettings) {this.#formulaSettings=Object.freeze({...value});}
 /** Connectors that edits of this document gave a path which Visio may draw otherwise once their shapes move. */
 get simpleRoutes(): readonly VsdSimpleRoute[] {return Object.freeze([...this.#simpleRoutes.values()].filter(({pageId,connectorId})=>this.#drawing.pages.some(page=>page.id===pageId&&page.shapes.some(shape=>shape.id===connectorId))));}
 #create(prepare: Parameters<VsdCreate>[0], reason: string): number {let id=-1;this.#run(bytes=>{const result=prepare(bytes);id=result.id;return result.bytes;},reason);return id;}
 #vba: VbaDocument | undefined;
 /** The macro project of the drawing. Its macros are text here and never run. */
 get vba(): VbaDocument {return this.#vba??=vsdVba({drawing:()=>this.#drawing,edit:change=>this.#run(change,'edit-failed')});}
 /** Rewrite the file without the bytes that nothing refers to, such as deleted pictures and the names of deleted pages. It is the only change that versions 2 to 6 allow. */
 compact(options?: VsdCompactOptions): void {this.#edit(()=>compactVsdDrawing(this.getBytes(),options),'edit-failed',true);}
 get capabilities(): Ole2DocumentCapabilities {return CAPABILITIES;}
 constructor(input: Uint8Array) {
  super(validateVsdInput(input),isVsdBareStream); this.#drawing=readVsdDrawing(this.getBytes(),true);this.#formats=new VsdFormats(this.#drawing);
  this.#run=(prepare,reason)=>this.#edit(()=>prepare(this.getBytes()),reason);this.#syncHandles();
 }
 /** Match the handles to the drawing; pages and shapes that are still there keep theirs. */
 #syncHandles(): void {
  const pages=new Map(this.#pages.map(page=>[page.id,page])),handles=new Map<VsdPage,readonly VsdShape[]>();
  this.#pages=Object.freeze(this.#drawing.pages.map(({id,shapes})=>{
   const page:VsdPage=pages.get(id)??new VsdPage(id,():readonly VsdShape[]=>{this.#page(id);return this.#handles.get(page)??[];},()=>this.#page(id),()=>this.#formats,this.#run,other=>this.page(other),()=>this.#pageSheets(id));
   const known=new Map((this.#handles.get(page)??[]).map(shape=>[shape.id,shape]));
   handles.set(page,Object.freeze(shapes.map(shape=>known.get(shape.id)??this.#newShape(page,shape.id))));
   return page;
  }));
  this.#handles=handles;
 }
 #newShape(page:VsdPage,id:number):VsdShape {
  return new VsdShape(id,()=>page.id,this.#run,()=>this.#shape(page.id,id),text=>this.#edit(()=>refreshVsdTextReaders(replaceVsdShapeText(this.getBytes(),page.id,id,text),page.id,id),'invalid-text'),value=>this.#editTransform(page.id,id,value),()=>({page,pageData:this.#page(page.id),formats:this.#formats,sheets:this.#pageSheets(page.id),sheet:this.#formats.sheet(this.#shape(page.id,id),this.#page(page.id).shapes)}));
 }
 /** Sheets for reading, which last until the next edit. */
 #pageSheets(id:number):VsdPageSheets {let sheets=this.#sheets.get(id);if(!sheets)this.#sheets.set(id,sheets=new VsdPageSheets(this.#drawing,this.#page(id),this.#formats));return sheets;}
 #page(id:number) {const page=this.#drawing.pages.find(p=>p.id===id);if(!page)throw new VsdError('stale-page');return page;}
 #shape(pageId:number,id:number) {const shape=this.#page(pageId).shapes.find(s=>s.id===id);if(!shape)throw new VsdError('stale-shape');return shape;}
 #editTransform(pageId:number,shapeId:number,value:VsdTransform):void {
  this.#edit(()=>replaceVsdShapeTransform(this.getBytes(),pageId,shapeId,value),'invalid-transform');
 }
 #edit(prepare:()=>Uint8Array,invalidReason:string,anyVersion=false):void {
  try {if(this.version!==11&&!anyVersion)throw new VsdError(`version-${this.version}`);const revision=this.revision,{result:candidate,routes}=withVsdRouting(this.#routing,isMarkedNewVsdDrawing(this),()=>withVsdFormulaSettings(this.#formulaSettings,prepare));if(this.revision!==revision)throw new VsdError('reentrant-edit');this.#commit(candidate);for(const [key,route] of routes)if(route)this.#simpleRoutes.set(key,route);else this.#simpleRoutes.delete(key);}
  catch(error){
   if(error instanceof UnsupportedOle2EditError)throw error;
   throw new UnsupportedOle2EditError(error instanceof VsdError?error.reason:error instanceof TypeError?invalidReason:'edit-failed');
  }
 }
 #commit(candidate:Uint8Array):void {
  const drawing=readVsdDrawing(candidate,this.version!==11);
  this.commitBytes(candidate);this.#sheets.clear();this.#masterViews.clear();this.#drawing=drawing;this.#formats=new VsdFormats(drawing);this.#syncHandles();
 }
}
