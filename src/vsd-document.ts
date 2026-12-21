/** Binary Visio v11 model: stored values, with formats resolved through masters and styles. */
import { Ole2DocumentBase, UnsupportedOle2EditError, type Ole2DocumentCapabilities } from './ole2-document-base.js';
import { readVsdDrawing, validateVsdInput, VsdError, type VsdDrawingData, type VsdShapeKind, type VsdEndpoints, type VsdTransform, type VsdGeometry, type VsdGeometrySection } from './vsd-reader.js';
import { replaceVsdShapeText, replaceVsdShapeTransform } from './vsd-writer.js';
import { editVsdEndpoints, editVsdGeometryRow } from './vsd-shape-edit.js';
import { readVsdNames, VsdFormats, type VsdCharacterFormat, type VsdFillFormat, type VsdLayer, type VsdLineFormat, type VsdParagraphFormat, type VsdPicture, type VsdTextBlockFormat, type VsdTextRun } from './vsd-format.js';
import { editVsdCharacters, editVsdFill, editVsdLayer, editVsdLine, editVsdParagraphs, editVsdTextBlock, type VsdCharacterChanges, type VsdFillChanges, type VsdLayerChanges, type VsdLineChanges, type VsdParagraphChanges, type VsdTextBlockChanges, type VsdTextRange } from './vsd-format-edit.js';
import type { VsdSheet } from './vsd-sheet.js';

/** Replaces a document's bytes through a function of the current ones, or refuses atomically. */
type VsdEdit = (prepare: (bytes: Uint8Array) => Uint8Array, invalidReason: string) => void;
/** Stored cell numbers of each editable geometry row value. */
const GEOMETRY_CELLS: Readonly<Record<string, readonly string[]>> = Object.freeze({
 moveTo: ['x','y'], lineTo: ['x','y'], arcTo: ['x','y','bow'], ellipse: ['centerX','centerY','leftX','leftY','topX','topY'],
 infiniteLine: ['x','y','secondX','secondY'], ellipticalArcTo: ['x','y','controlX','controlY','axisAngle','axisRatio'], splineStart: ['x','y','secondKnot','firstKnot','lastKnot'], splineKnot: ['x','y','knot'],
 polylineTo: ['x','y'], nurbsTo: ['x','y','knot','weight','firstKnot','firstWeight'],
});

/** Reads of one shape in the current drawing, shared by the format getters. */
interface VsdShapeSource { readonly formats: VsdFormats; readonly sheet: VsdSheet }

export class VsdShape {
 #source:()=>VsdShapeSource; #read: () => VsdDrawingData['pages'][number]['shapes'][number]; #editText:(text:string)=>void; #editTransform:(value:VsdTransform)=>void; #pageId:number; #edit:VsdEdit;
 constructor(readonly id: number, pageId: number, edit: VsdEdit, read: () => VsdDrawingData['pages'][number]['shapes'][number], editText: (text:string)=>void, editTransform: (value:VsdTransform)=>void, source: ()=>VsdShapeSource) { this.#read=read;this.#source=source;this.#editText=editText;this.#editTransform=editTransform;this.#pageId=pageId;this.#edit=edit;Object.freeze(this); }
 get kind(): VsdShapeKind { return this.#read().kind; }
 get coordinateSpace(): 'shape-local' { return this.#read().coordinateSpace; }
 get transformCoordinateSpace(): 'parent-local' {return 'parent-local';}
 get parentId():number|undefined{return this.#read().parentId;}
 get masterPageId():number|undefined{return this.#read().masterPageId;}
 get masterShapeId():number|undefined{return this.#read().masterShapeId;}
 get unsupportedGeometry():boolean{return this.#read().unsupportedGeometry;}
 get text(): string | undefined { return this.#read().text; }
 set text(value: string) { this.#editText(value); }
 get transform(): Readonly<VsdTransform> | undefined { const value=this.#read().transform; return value && Object.freeze({...value}); }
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
 get picture(): VsdPicture | undefined { const {formats,sheet}=this.#source(); return formats.picture(sheet); }
 /** Give the shape its own values; those left out stay as they are. */
 setLine(changes: VsdLineChanges): void { this.#edit(bytes => editVsdLine(bytes, this.#pageId, this.id, changes), 'invalid-format-value'); }
 setFill(changes: VsdFillChanges): void { this.#edit(bytes => editVsdFill(bytes, this.#pageId, this.id, changes), 'invalid-format-value'); }
 setTextBlock(changes: VsdTextBlockChanges): void { this.#edit(bytes => editVsdTextBlock(bytes, this.#pageId, this.id, changes), 'invalid-format-value'); }
 /** Format the characters of a range of `effectiveText`, or all of them. */
 setCharacterFormat(changes: VsdCharacterChanges, range?: VsdTextRange): void { this.#edit(bytes => editVsdCharacters(bytes, this.#pageId, this.id, changes, range), 'invalid-format-value'); }
 /** Format every paragraph that a range touches, or all of them. */
 setParagraphFormat(changes: VsdParagraphChanges, range?: VsdTextRange): void { this.#edit(bytes => editVsdParagraphs(bytes, this.#pageId, this.id, changes, range), 'invalid-format-value'); }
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
 /** Validated drawing order of this owner's explicit children; undefined when unresolved. */
 get childShapeIds():readonly number[]|undefined {const ids=this.#read().childShapeIds;return ids&&Object.freeze([...ids]);}
 get shapeOrderIssue():string|undefined{return this.#read().shapeOrderIssue;}
 /** Explicit stored sections, including visibility flags; no rendered path evaluation. */
 get geometrySections(): readonly VsdGeometrySection[] { return Object.freeze(this.#read().geometrySections.map(section=>Object.freeze({...section,rows:Object.freeze(section.rows.map(row=>Object.freeze({...row})))}))); }
 get geometry(): readonly VsdGeometry[] { return Object.freeze(this.#read().geometry.map(row=>Object.freeze({...row}))); }
}
export class VsdPage {
 readonly shapes: readonly VsdShape[]; #read:()=>VsdDrawingData['pages'][number]; #formats:()=>VsdFormats; #edit:VsdEdit;
 constructor(readonly id: number, shapes: VsdShape[], read: ()=>VsdDrawingData['pages'][number], formats: ()=>VsdFormats, edit: VsdEdit) {this.#read=read;this.#formats=formats;this.#edit=edit;this.shapes=Object.freeze(shapes); Object.freeze(this); }
 /** Validated top-level drawing order. The existing shapes array remains flat. */
 get topLevelShapeIds():readonly number[]|undefined {const ids=this.#read().topLevelShapeIds;return ids&&Object.freeze([...ids]);}
 get shapeOrderIssue():string|undefined{return this.#read().shapeOrderIssue;}
 get name(): string | undefined { return this.#formats().pageName(this.id); }
 get layers(): readonly VsdLayer[] { return this.#formats().layers(this.#read().sheetRecord); }
 setLayer(index: number, changes: VsdLayerChanges): void { this.#edit(bytes => editVsdLayer(bytes, this.id, index, changes), 'invalid-format-value'); }
 get background(): boolean { return this.#read().background; }
 get width(): number | undefined { return this.#read().width; }
 get height(): number | undefined { return this.#read().height; }
 /** Stored internal inches multiply by scale for rendered page coordinates. */
 get scale(): number | undefined {return this.#read().scale;}
}
const CAPABILITIES: Ole2DocumentCapabilities = Object.freeze({read:Object.freeze(['v11-pages','validated-page-and-group-order','explicit-shape-transform','utf16-shape-text','move-to-line-to','stored-geometry-sections-and-arc-to','stored-ellipse-rows','stored-curve-rows','effective-line-fill-text-formats','page-names-and-layers','embedded-pictures']),write:Object.freeze(['shape-text','literal-shape-transform','dependent-shape-transform','line-endpoints','geometry-row-values','line-fill-text-formats','layer-switches']),limitations:Object.freeze(['Version 11 only; formulas are evaluated only when an edit changes a cell that they read.','Drawing order may be unresolved; flat shape arrays retain physical order and group coordinates stay local.','Text edits need stored text, keep the final line feed and the number of fields, and support at most 8 MiB decoded blocks.','No added or deleted shapes, geometry rows, styles, fonts or pictures.','Shapes with a glued connector cannot be moved or resized.','Shared/overlapping VSD blocks cannot be edited; native evidence covers only declared fixture edits, not full Visio fidelity.'])});
export class VsdDocument extends Ole2DocumentBase {
 #drawing: VsdDrawingData; #formats: VsdFormats; #pages: readonly VsdPage[];
 get kind(): 'vsd' {return 'vsd';}
 get version(): 11 {return 11;}
 get pages(): readonly VsdPage[] {return this.#pages;}
 /** Masters by id, which is what `shape.masterPageId` refers to. */
 get masters(): readonly {readonly id:number;readonly name:string|undefined}[] {const names=readVsdNames(this.#drawing,0x1d);return Object.freeze(this.#drawing.masters.map(({id})=>Object.freeze({id,name:names.get(id)})));}
 get capabilities(): Ole2DocumentCapabilities {return CAPABILITIES;}
 constructor(input: Uint8Array) {
  super(validateVsdInput(input)); this.#drawing=readVsdDrawing(this.getBytes());this.#formats=new VsdFormats(this.#drawing);
  const edit:VsdEdit=(prepare,reason)=>this.#edit(()=>prepare(this.getBytes()),reason);
  this.#pages=Object.freeze(this.#drawing.pages.map(page=>new VsdPage(page.id,page.shapes.map(shape=>new VsdShape(shape.id,page.id,edit,()=>this.#shape(page.id,shape.id),text=>this.#edit(()=>replaceVsdShapeText(this.getBytes(),page.id,shape.id,text),'invalid-text'),value=>this.#editTransform(page.id,shape.id,value),()=>({formats:this.#formats,sheet:this.#formats.sheet(this.#shape(page.id,shape.id),this.#page(page.id).shapes)}))),()=>this.#page(page.id),()=>this.#formats,edit)));
 }
 #page(id:number) {const page=this.#drawing.pages.find(p=>p.id===id);if(!page)throw new VsdError('stale-page');return page;}
 #shape(pageId:number,id:number) {const shape=this.#page(pageId).shapes.find(s=>s.id===id);if(!shape)throw new VsdError('stale-shape');return shape;}
 #editTransform(pageId:number,shapeId:number,value:VsdTransform):void {
  this.#edit(()=>replaceVsdShapeTransform(this.getBytes(),pageId,shapeId,value),'invalid-transform');
 }
 #edit(prepare:()=>Uint8Array,invalidReason:string):void {
  try {const revision=this.revision,candidate=prepare();if(this.revision!==revision)throw new VsdError('reentrant-edit');this.#commit(candidate);}
  catch(error){
   if(error instanceof UnsupportedOle2EditError)throw error;
   throw new UnsupportedOle2EditError(error instanceof VsdError?error.reason:error instanceof TypeError?invalidReason:'edit-failed');
  }
 }
 #commit(candidate:Uint8Array):void {
  const drawing=readVsdDrawing(candidate);
  if(drawing.pages.length!==this.#pages.length || this.#pages.some((p,i)=>{
   const next=drawing.pages[i]!;return next.id!==p.id || next.shapes.length!==p.shapes.length || p.shapes.some((s,j)=>next.shapes[j]!.id!==s.id || next.shapes[j]!.kind!==s.kind);
  }))throw new VsdError('changed-model-structure');
  this.commitBytes(candidate);this.#drawing=drawing;this.#formats=new VsdFormats(drawing);
 }
}
