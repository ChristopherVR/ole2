/** Binary VSD v11 layout facts: Apache POI HDGF and LibreOffice libvisio.
 * https://github.com/apache/poi/tree/trunk/poi-scratchpad/src/main/java/org/apache/poi/hdgf
 * https://github.com/LibreOffice/libvisio/blob/master/src/lib/VSDParser.cpp
 * These are binary implementation references, not the XML MS-VSDX spec.
 * This reader exposes explicit stored values, without master/style evaluation. */
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { readOlePropertySetStream } from './ole-document-properties.js';
import { decodeVsdBlock } from './vsd-compression.js';
import { convertVsdLegacyStream } from './vsd-legacy.js';
import { readVsdCurveRow, VSD_CURVE_ROWS, type VsdCurvePoint, type VsdNurbsPoint } from './vsd-geometry.js';

export class VsdError extends Error {
 constructor(readonly reason: string) { super(`Unsupported or invalid VSD: ${reason}`); this.name = 'VsdError'; }
}
/** The content of a compressed block, which can be damaged or larger than allowed. */
export function decompressVsdBlock(input: Uint8Array, limit: number): Uint8Array {
 try { return decodeVsdBlock(input, limit); } catch { throw new VsdError('compressed-block'); }
}
export interface VsdTransform { pinX: number; pinY: number; width: number; height: number; localPinX: number; localPinY: number; angle: number; flipX: boolean; flipY: boolean }
/** Ends of a one-dimensional shape such as a line or connector, in parent coordinates. */
export interface VsdEndpoints { beginX: number; beginY: number; endX: number; endY: number }
export interface VsdGeometry { readonly kind: 'moveTo' | 'lineTo'; readonly id: number; readonly x: number; readonly y: number }
export interface VsdEllipseGeometry { readonly kind: 'ellipse'; readonly id: number; readonly centerX: number; readonly centerY: number; readonly leftX: number; readonly leftY: number; readonly topX: number; readonly topY: number }
/** Curve rows keep their ShapeSheet operands; nothing is flattened. */
export type VsdCurveGeometry =
 | { readonly kind: 'infiniteLine'; readonly id: number; readonly x: number; readonly y: number; readonly secondX: number; readonly secondY: number }
 | { readonly kind: 'ellipticalArcTo'; readonly id: number; readonly x: number; readonly y: number; readonly controlX: number; readonly controlY: number; readonly axisAngle: number; readonly axisRatio: number }
 | { readonly kind: 'splineStart'; readonly id: number; readonly x: number; readonly y: number; readonly secondKnot: number; readonly firstKnot: number; readonly lastKnot: number; readonly degree: number }
 | { readonly kind: 'splineKnot'; readonly id: number; readonly x: number; readonly y: number; readonly knot: number }
 | { readonly kind: 'polylineTo'; readonly id: number; readonly x: number; readonly y: number; readonly relativeX: boolean; readonly relativeY: boolean; readonly points: readonly VsdCurvePoint[] }
 | { readonly kind: 'nurbsTo'; readonly id: number; readonly x: number; readonly y: number; readonly knot: number; readonly weight: number; readonly firstKnot: number; readonly firstWeight: number; readonly lastKnot: number; readonly degree: number; readonly relativeX: boolean; readonly relativeY: boolean; readonly points: readonly VsdNurbsPoint[] };
export type VsdGeometryRow = VsdGeometry | VsdEllipseGeometry | VsdCurveGeometry | { readonly kind: 'arcTo'; readonly id: number; readonly x: number; readonly y: number; readonly bow: number };
/** Geometry-header record IDs and rows in physical order; no list-order, master, formula or path evaluation. */
export interface VsdGeometrySection { readonly id: number; readonly noFill: boolean; readonly noLine: boolean; readonly noShow: boolean; readonly unsupported: boolean; readonly rows: readonly VsdGeometryRow[] }
interface GeometrySectionData { id: number; noFill: boolean; noLine: boolean; noShow: boolean; unsupported: boolean; rows: VsdGeometryRow[] }
export interface VsdRecordLocation { block: VsdBlock; offset: number; length: number }
export type VsdShapeKind = 'shape' | 'group' | 'foreign' | 'guide';
const SHAPE_KINDS: Readonly<Record<number, VsdShapeKind>> = { 0x47: 'group', 0x48: 'shape', 0x4d: 'guide', 0x4e: 'foreign' };
export interface VsdShapeData { childShapeIds?: readonly number[]; shapeOrderIssue?: string; id: number; kind: VsdShapeKind; headerRecord?: VsdRecordLocation; coordinateSpace: 'shape-local'; parentId?: number; masterPageId?: number; masterShapeId?: number; unsupportedGeometry: boolean; unsafeTransform: boolean; text?: string; transform?: VsdTransform; endpoints?: VsdEndpoints; geometry: VsdGeometry[]; geometrySections: VsdGeometrySection[]; textRecord?: VsdRecordLocation; transformRecord?: VsdRecordLocation; unsafeText: boolean }
export interface VsdPageData { topLevelShapeIds?: readonly number[]; shapeOrderIssue?: string; id: number; background: boolean; width?: number; height?: number; scale?: number; shapes: VsdShapeData[]; sheetRecord?: VsdRecordLocation }
/** A master drawing; `issue` reports content that could not be decoded. */
export interface VsdMasterData extends VsdPageData { issue?: string }
export interface VsdBlock { offset: number; length: number; format: number; type: number; bytes: Uint8Array; parent?: VsdBlock; pointerOffset: number; /** Position in the pointer table that names this block. */ index: number }
/** Version of the binary format: 2 to 5 are those of Visio 2 to 5, 6 of Visio 2000 and 2002, and 11 of 2003 to 2010. */
export type VsdVersion = 2 | 3 | 4 | 5 | 6 | 11;
export interface VsdDrawingData { stream: Uint8Array; streamPath: string[]; version: VsdVersion; pages: VsdPageData[]; masters: VsdMasterData[]; blocks: VsdBlock[]; writable: boolean }
const ROOT_BLOCK = 0x14;
/** Kinds of blocks that hold pointers even when their format does not say so: embedded objects, lists
 * of shape records, lists of used strings, and two whose content is not known. */
const TABLE_KINDS: ReadonlySet<number> = new Set([0x0d, 0x2c, 0x3d, 0x40, 0xcb, ...Array.from({ length: 0x76 - 0x64 + 1 }, (_, i) => 0x64 + i)]);
/** Whether the size of a block fits the pointers that it says to have. */
function holdsPointers(bytes: Uint8Array, shift: number): boolean {
 if (bytes.length < shift + 20) return false;
 const table = view(bytes).getUint32(shift, true) + shift - 4;
 if (table < shift + 8 || table > bytes.length - 12) return false;
 return view(bytes).getUint32(table + 4, true) <= (bytes.length - table - 12) / 18;
}
/** Whether a block of version 6 or 11 is a table of pointers to other blocks. */
export const isVsdTable = (type: number, format: number): boolean => format >>> 4 === 5 || type === ROOT_BLOCK || (format >>> 4 === 0 && TABLE_KINDS.has(type));
export const VSD_MAX_BYTES = 64 * 1024 * 1024;
const MAX_BYTES = VSD_MAX_BYTES;
export function validateVsdInput(input: Uint8Array): Uint8Array {
 if (!(input instanceof Uint8Array) || input.byteLength > MAX_BYTES) throw new VsdError('input-budget'); return input;
}
function view(bytes: Uint8Array): DataView { return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength); }
function bounded(bytes: Uint8Array, offset: number, length: number): void {
 if (!Number.isSafeInteger(offset) || offset < 0 || length < 0 || offset > bytes.length || length > bytes.length - offset) throw new VsdError('record-bounds');
}
/** Texts of old versions without a character set of their own use the code page of the system. */
function summaryCodePage(input: Uint8Array): number | undefined {
 return readOlePropertySetStream(input, 'summary')?.propertySets[0]?.codePage;
}
function numeric(bytes: Uint8Array, offset: number): number {
 bounded(bytes, offset, 8); const value = view(bytes).getFloat64(offset, true);
 if (!Number.isFinite(value)) throw new VsdError('non-finite-geometry'); return value;
}
const isLegacyVersion = (version: number): version is Exclude<VsdVersion, 11> => version >= 2 && version <= 6;
/** Whether bytes start as the drawing stream does. */
const isDrawing = (stream: Uint8Array): boolean => new TextDecoder().decode(stream.subarray(0, 20)) === 'Visio (TM) Drawing\r\n';
/** Whether a file is the drawing stream itself: up to version 2 nothing stands around it. */
export const isVsdBareStream = (file: Uint8Array): boolean => isDrawing(file) && file.length > 27 && view(file).getUint16(26, true) <= 2;
/** Versions 2 to 6 are read only, so whatever edits a drawing leaves them out. */
export function readVsdDrawing(input: Uint8Array, legacy = false): VsdDrawingData {
 validateVsdInput(input);
 const bare = isVsdBareStream(input);
 if (!bare) for (const name of ['EncryptedPackage', 'EncryptionInfo']) if (readCompoundFileStream(input, [name])) throw new VsdError('encrypted-container');
 const streamPath = ['VisioDocument'], candidateStream = bare ? input : readCompoundFileStream(input, streamPath);
 if (!candidateStream || candidateStream.length < 54 || candidateStream.length > MAX_BYTES) throw new VsdError('missing-or-oversized-visio-stream');
 let stream = candidateStream;
 if (!isDrawing(stream)) throw new VsdError('signature');
 let header = view(stream); const version = header.getUint16(26, true);
 if (version !== 11 && !(legacy && isLegacyVersion(version))) throw new VsdError(`version-${version}`);
 if (version !== 11) { if (header.getUint32(28, true) > stream.length) throw new VsdError('document-size'); stream = convertVsdLegacyStream(stream, version, bare ? undefined : summaryCodePage(input)); header = view(stream); }
 const size = header.getUint32(28, true);
 if (size < 54 || size > stream.length) throw new VsdError('document-size');
 const data: VsdDrawingData = { stream, streamPath, version, pages: [], masters: [], blocks: [], writable: version === 11 };
 interface ShapeOrder { owner?: VsdShapeData; elements:number[]; ids:Map<number,number>; issue?:string; level:number }
 const shapeOrders=new Map<VsdPageData,Map<VsdShapeData|undefined,ShapeOrder>>(),sheetIds=new Map<VsdPageData,number|undefined>();
 let orderElements=0;
 const active = new Set<number>(), seen = new Set<number>(); let decodedBudget = MAX_BYTES, records = 0;
 function visit(ownerBytes: Uint8Array, pointerOffset: number, parent?: VsdBlock, page?: VsdPageData, shape?: VsdShapeData, depth = 0, id = 0): void {
  if (depth > 64 || ++records > 100000) throw new VsdError('traversal-limit');
  bounded(ownerBytes, pointerOffset, 18); const pv = view(ownerBytes);
  const type = pv.getUint32(pointerOffset, true); if (!type) return;
  if(shape && [0x46,0x4a].includes(type)) throw new VsdError('unsupported-sheet-owner');
  const offset = pv.getUint32(pointerOffset + 8, true), length = pv.getUint32(pointerOffset + 12, true), format = pv.getUint16(pointerOffset + 16, true);
  // Reserved empty pointers occur in real drawings (e.g. type 0xff/format 0x60).
  if (offset === 0 && length === 0) return;
  if (offset < 54 || offset > size || length > size - offset) throw new VsdError('pointer-bounds');
  // Visio stores a zero-length block (an empty name list) at the current write position.
  if (!length) return;
  if (active.has(offset)) throw new VsdError('pointer-cycle');
  if (seen.has(offset)) { data.writable = false; return; } seen.add(offset); active.add(offset);
  const compressed = (format & 2) !== 0, shift = compressed ? 4 : 0;
  const bytes = compressed ? decompressVsdBlock(stream.subarray(offset, offset + length), decodedBudget) : stream.slice(offset, offset + length);
  decodedBudget -= bytes.length; if (decodedBudget < 0) throw new VsdError('decoded-budget');
  const block: VsdBlock = { offset, length, format, type, bytes, parent, pointerOffset, index: id }; data.blocks.push(block);
  if (type === 0x15) { page = { id, background: !(format & 1), shapes: [] }; data.pages.push(page); shape = undefined; }
  if (type === 0x1e) { page = { id, background: false, shapes: [] }; data.masters.push(page); shape = undefined; }
  // A chunk stream carries its own shape headers; only other layouts name the shape here.
  if (page && SHAPE_KINDS[type] && ![8, 12, 13].includes(format >>> 4)) {
   shape = { id, kind: SHAPE_KINDS[type]!, coordinateSpace:'shape-local', unsupportedGeometry: false, unsafeTransform: false, geometry: [], geometrySections: [], unsafeText: false }; page.shapes.push(shape);
   if (bytes.length - shift >= 54) { const sv=view(bytes);shape.parentId=sv.getUint32(shift+10,true);shape.masterPageId=sv.getUint32(shift+18,true);shape.masterShapeId=sv.getUint32(shift+26,true); }
  }
  const mode = format >>> 4;
  if (isVsdTable(type, format)) {
   // Edits would not reach what such a block points to.
   if (format >>> 4 === 0 && type !== ROOT_BLOCK && !holdsPointers(bytes, shift)) { data.writable = false; active.delete(offset); return; }
   bounded(bytes, shift, 4); const table = view(bytes).getUint32(shift, true) + shift - 4;
   bounded(bytes, table, 12); const count = view(bytes).getInt32(table + 4, true), order = view(bytes).getUint32(table, true);
   if (count < 0 || count > 100000 || count > Math.floor((bytes.length - table - 12) / 18)) throw new VsdError('pointer-count');
   const orderLength = order <= 1 ? 0 : order;
   bounded(bytes, table + 12 + count * 18, orderLength * 4);
   const indexes = Array.from({ length: count }, (_, i) => i);
   if (orderLength) {
    const ranks = new Map<number, number>();
    for (let i = 0; i < orderLength; i++) { const idx = view(bytes).getUint32(table + 12 + count * 18 + i * 4, true); if (idx >= count || ranks.has(idx)) throw new VsdError('pointer-order'); ranks.set(idx, i); }
    indexes.sort((a,b) => (ranks.get(a) ?? count + a) - (ranks.get(b) ?? count + b));
   }
   for (const idx of indexes) visit(bytes, table + 12 + idx * 18, block, page, shape, depth + 1, idx);
  } else if (page && [8, 12, 13].includes(mode)) {
   const owner: VsdMasterData = page, pageShape = shape;
   if (data.pages.includes(page)) readChunks(block, page, pageShape, id);
   // Masters were opaque to earlier versions, so an unusual one must not fail the drawing.
   else try { readChunks(block, page, pageShape, id); } catch (error) { if (!(error instanceof VsdError)) throw error; owner.issue ??= error.reason; }
  }
  active.delete(offset);
 }
 function readChunks(block: VsdBlock, page: VsdPageData, shape: VsdShapeData | undefined, pointerId: number): void {
  const { bytes, offset } = block;
  {
   const stack: { level: number; shape: VsdShapeData }[] = [],orderStack:ShapeOrder[]=[];
   // Compressed chunk streams begin directly with their first chunk header;
   // only compressed blob/pointer-table streams have the four-byte prefix.
   let cursor = 0;
   // Point lists follow the rows that use them, so curve rows are completed at the end.
   const curves: { owner: VsdShapeData; section: GeometrySectionData; at: number; type: number; id: number; data: Uint8Array }[] = [], curveData = new Map<VsdShapeData, Map<number, Uint8Array>>();
   let section: { owner: VsdShapeData; level: number; data: GeometrySectionData } | undefined;
   while (cursor < bytes.length) {
    while (cursor < bytes.length && bytes[cursor] === 0) cursor++;
    if (cursor === bytes.length) break;
    if (++records > 100000) throw new VsdError('record-count');
    bounded(bytes, cursor, 19); const cv = view(bytes), chunk = cv.getUint32(cursor, true), chunkId = cv.getUint32(cursor + 4, true), list = cv.getUint32(cursor + 8, true), length = cv.getUint32(cursor + 12, true), level = cv.getUint16(cursor + 16, true), marker = bytes[cursor + 18]!;
    let trailer = list || [0x71,0x70,0x6b,0x6a,0x69,0x66,0x65,0x2c].includes(chunk) ? 8 : 0;
    if (list || (level === 2 && marker === 0x55) || (level === 2 && marker === 0x54 && chunk === 0xaa) || (level === 3 && marker !== 0x50 && marker !== 0x54)) trailer += 4;
    if ([0x64,0x65,0x66,0x69,0x6a,0x6b,0x6f,0x71,0x92,0xa9,0xb4,0xb6,0xb9,0xc7].includes(chunk) && trailer !== 12 && trailer !== 4) trailer += 4;
    if ([0x1f,0xc9,0x2d,0xd1].includes(chunk)) trailer = 0;
    const start = cursor + 19;
    if(length + trailer > bytes.length - start) throw new VsdError(`chunk-bounds-${offset}-${cursor}-${chunk}-${length}-${trailer}-${bytes.length}`);
    while (stack.length && level <= stack[stack.length - 1]!.level) stack.pop();
    let current = stack[stack.length - 1]?.shape ?? shape;
    if(current && [0x46,0x4a].includes(chunk)) throw new VsdError('unsupported-sheet-owner');
    while(orderStack.length&&level<=orderStack[orderStack.length-1]!.level)orderStack.pop();
    if(page&&chunk===0x46){
     page.sheetRecord={block,offset:start,length};
     if(sheetIds.has(page))page.shapeOrderIssue='ambiguous-page-owner';
     sheetIds.set(page,length>=54&&level===1&&[10,18,26].every(o=>cv.getUint32(start+o,true)===0xffffffff)?chunkId:undefined);
    }
    if(page&&chunk===0x65){
     const orders=shapeOrders.get(page)??new Map<VsdShapeData|undefined,ShapeOrder>();shapeOrders.set(page,orders);
     const order:ShapeOrder={owner:current,elements:[],ids:new Map(),level};
     if(orders.has(current))order.issue='duplicate-shape-order';orders.set(current,order);orderStack.push(order);
     // ShapeList child data may span its eight-byte trailer, but the final
     // v11 four-byte separator is not child-order storage.
     const end=start+length+trailer-4;
     if(end-start<8)order.issue='shape-order-bounds';
     else{const subHeader=cv.getUint32(start,true),childrenBytes=cv.getUint32(start+4,true),children=start+8+subHeader;
      if(children>end||childrenBytes>end-children||childrenBytes%4)order.issue='shape-order-bounds';
      else{const count=childrenBytes/4;orderElements+=count;if(orderElements>100000)throw new VsdError('shape-order-budget');
       const seen=new Set<number>();for(let i=0;i<count;i++){const id=cv.getUint32(children+i*4,true);if(seen.has(id))order.issue='duplicate-order-element';seen.add(id);order.elements.push(id);}
      }
     }
    }
    if(page&&chunk===0x83){const order=orderStack[orderStack.length-1];
     if(!order)page.shapeOrderIssue='orphan-shape-id';
     else if(level!==order.level+1)order.issue='shape-id-owner-level';
     else if(length<4)order.issue='shape-id-bounds';
     else if(order.ids.has(chunkId))order.issue='duplicate-shape-id-map';
     else order.ids.set(chunkId,cv.getUint32(start,true));
    }
    if (page && SHAPE_KINDS[chunk]) {
     // A master's shape block leaves the chunk id unset; its pointer index is the shape id.
     current = { id: chunkId === 0xffffffff ? pointerId : chunkId, kind: SHAPE_KINDS[chunk]!, headerRecord: { block, offset: start, length }, coordinateSpace:'shape-local', unsupportedGeometry: false, unsafeTransform: false, geometry: [], geometrySections: [], unsafeText: false };
     if(length<54) throw new VsdError('shape-header');
     current.parentId=cv.getUint32(start+10,true);current.masterPageId=cv.getUint32(start+18,true);current.masterShapeId=cv.getUint32(start+26,true);
     page.shapes.push(current); stack.push({ level, shape: current });
    }
    // A shape's own 0x92 record holds its shadow cells, not the page size.
    if (chunk === 0x92 && page && !current) {
     if(length<54) throw new VsdError('page-properties');
     page.width=numeric(bytes,start+1);page.height=numeric(bytes,start+10);
     const pageScale=numeric(bytes,start+37),drawingScale=numeric(bytes,start+46);
     if(page.width<0 || page.height<0 || pageScale<=0 || drawingScale<=0) throw new VsdError('invalid-page-scale');
     page.scale=pageScale/drawingScale;if(!Number.isFinite(page.scale))throw new VsdError('invalid-page-scale');
    }
    if(section && (section.owner!==current || level<section.level || chunk===0x6c))section=undefined;
    if(current && chunk===0x89){
     if(length<1)throw new VsdError('geometry-section-record');
     const flags=bytes[start]!,data:GeometrySectionData={id:chunkId,noFill:!!(flags&1),noLine:!!(flags&2),noShow:!!(flags&4),unsupported:!!(flags&~7),rows:[]};
     current.geometrySections.push(data);section={owner:current,level,data};
     // Preserve the conservative legacy completeness signal for flagged sections.
     if(flags!==0)current.unsupportedGeometry=true;
    }
    if (current && chunk === 0x0e) {
     if (length < 8 || (length - 8) % 2 || current.textRecord) throw new VsdError('text-record');
     current.text = new TextDecoder('utf-16le', { fatal: true, ignoreBOM: true }).decode(bytes.subarray(start + 8, start + length));
     current.textRecord = { block, offset: start, length };
    }
    if (current && chunk === 0x9b) {
     if (length < 65 || current.transformRecord) throw new VsdError('transform-record');
     const values = Array.from({length: 7}, (_, i) => numeric(bytes, start + 1 + i * 9));
     current.transform = {pinX: values[0]!,pinY:values[1]!,width:values[2]!,height:values[3]!,localPinX:values[4]!,localPinY:values[5]!,angle:values[6]!,flipX:!!bytes[start+63],flipY:!!bytes[start+64]};
     current.transformRecord = { block, offset: start, length };
    }
    if (current && [0x8a,0x8b,0x8c].includes(chunk)) {
     if(length<(chunk===0x8c?27:18))throw new VsdError('geometry-record');
     const x=numeric(bytes,start+1),y=numeric(bytes,start+10);
     if(chunk===0x8c){const bow=numeric(bytes,start+19);if(section)section.data.rows.push({kind:'arcTo',id:chunkId,x,y,bow});}
     else{const row:VsdGeometry={kind:chunk===0x8a?'moveTo':'lineTo',id:chunkId,x,y};current.geometry.push(row);if(section)section.data.rows.push(row);}
    }
    if(current && chunk===0x8f){
     // libvisio VSDParser::readEllipse: six tagged stored doubles, not radii.
     if(length<54)throw new VsdError('geometry-record');
     const centerX=numeric(bytes,start+1),centerY=numeric(bytes,start+10),leftX=numeric(bytes,start+19),leftY=numeric(bytes,start+28),topX=numeric(bytes,start+37),topY=numeric(bytes,start+46);
     if(section)section.data.rows.push({kind:'ellipse',id:chunkId,centerX,centerY,leftX,leftY,topX,topY});
    }
    if (current && [0xa1,0x6f].includes(chunk)) current.unsafeText = true;
    if (current && [0x8c,0x8d,0x8f,0x90,0xa5,0xa6,0xc1,0xc3].includes(chunk)) {
     current.unsupportedGeometry=true;
     if (section && VSD_CURVE_ROWS.has(chunk)) curves.push({ owner: current, section: section.data, at: section.data.rows.length + curves.filter(c => c.section === section!.data).length, type: chunk, id: chunkId, data: bytes.subarray(start, start + length) });
     else if(section && chunk!==0x8c && chunk!==0x8f)section.data.unsupported=true;
    }
    if (current && chunk===0x9d) {
     if (length < 36) throw new VsdError('endpoint-record');
     current.endpoints={beginX:numeric(bytes,start+1),beginY:numeric(bytes,start+10),endX:numeric(bytes,start+19),endY:numeric(bytes,start+28)};
    }
    if (current && chunk === 0xd1) { const lists = curveData.get(current) ?? new Map<number, Uint8Array>(); curveData.set(current, lists); lists.set(chunkId, bytes.subarray(start, start + length)); }
    if (current && (chunk===0x9d || chunk===0xa4)) current.unsafeTransform=true;
    cursor = start + length + trailer;
   }
   for (const curve of curves) {
    const row = readVsdCurveRow(curve.type, curve.id, curve.data, curveData.get(curve.owner) ?? new Map());
    if (row) curve.section.rows.splice(curve.at, 0, row); else curve.section.unsupported = true;
   }
  }
 }
 if (header.getUint32(36, true) !== 0x14) throw new VsdError('trailer-type');
 visit(stream, 36);
 const ranges = [...data.blocks].sort((a,b)=>a.offset-b.offset);
 for (let i=1;i<ranges.length;i++) if (ranges[i]!.offset < ranges[i-1]!.offset+ranges[i-1]!.length) data.writable=false;
 if (!data.pages.length) throw new VsdError('no-decoded-pages');
 const pageIds = new Set<number>();
 for (const page of data.pages) { if(pageIds.has(page.id)) throw new VsdError('duplicate-page-id'); pageIds.add(page.id); const ids = new Set<number>(); for (const shape of page.shapes) { if (ids.has(shape.id)) throw new VsdError('duplicate-shape-id'); ids.add(shape.id); } }
 for(const page of data.pages){
  const shapes=new Map(page.shapes.map(s=>[s.id,s])),orders=shapeOrders.get(page),sheet=sheetIds.get(page);
  if(sheet!==undefined&&shapes.has(sheet))page.shapeOrderIssue='ambiguous-page-owner';
  const rootParent=(s:VsdShapeData)=>s.parentId===0xffffffff||sheet!==undefined&&s.parentId===sheet;
  const rootIds=new Set<number>(),childrenByParent=new Map<number,Set<number>>(),emptyIds=new Set<number>();
  for(const shape of page.shapes){if(rootParent(shape))rootIds.add(shape.id);if(shape.parentId!==undefined){const children=childrenByParent.get(shape.parentId)??new Set<number>();children.add(shape.id);childrenByParent.set(shape.parentId,children);}}
  const resolve=(owner:VsdShapeData|undefined):number[]|undefined=>{
   const order=orders?.get(owner);let issue=order?.issue;
   // Visio stores no shape list on a page without shapes.
   if(!order&&!owner&&!page.shapes.length)return [];
   if(!order)issue='missing-shape-order';
   if(owner&&owner.kind!=='group'&&order?.elements.length)issue='unsupported-child-owner';
   const result:number[]=[],seen=new Set<number>();
   if(order&&!issue){for(const element of order.elements){const id=order.ids.get(element),shape=id===undefined?undefined:shapes.get(id);
    if(!shape){issue='unresolved-shape-id';break;}
    if(seen.has(id!)){issue='duplicate-shape-reference';break;}seen.add(id!);
    if(owner?shape.parentId!==owner.id:!rootParent(shape)){issue='contradictory-shape-owner';break;}result.push(id!);
   }
   if(!issue){const expected=owner?childrenByParent.get(owner.id)??emptyIds:rootIds;if(expected.size!==result.length||[...expected].some(id=>!seen.has(id)))issue='incomplete-shape-order';}
   }
   if(issue){if(owner)owner.shapeOrderIssue=issue;else page.shapeOrderIssue??=issue;return undefined;}
   return result;
  };
  const root=resolve(undefined);for(const shape of page.shapes)if(shape.kind==='group'||orders?.has(shape))shape.childShapeIds=resolve(shape);
  let issue=page.shapeOrderIssue;const queue=(root??[]).map(id=>({id,depth:0})),visited=new Set<number>();
  if(root&&!issue){for(let i=0;i<queue.length;i++){const item=queue[i]!;
   if(item.depth>64){issue='shape-order-depth';break;}
   if(visited.has(item.id)){issue='cyclic-shape-order';break;}visited.add(item.id);
   const shape=shapes.get(item.id)!;if(shape.shapeOrderIssue){issue='unresolved-child-order';break;}
   for(const id of shape.childShapeIds??[])queue.push({id,depth:item.depth+1});
  }
  if(!issue&&visited.size!==page.shapes.length)issue='unreachable-shape-order';
  }
  if(issue){page.shapeOrderIssue=issue;for(const shape of page.shapes)if(shape.childShapeIds){shape.childShapeIds=undefined;shape.shapeOrderIssue??='unresolved-page-order';}}
  else page.topLevelShapeIds=root;
 }
 return data;
}
