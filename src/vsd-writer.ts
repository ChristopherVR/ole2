import { avoidedVsdPlace } from './vsd-connections.js';
import { VsdSheet } from './vsd-sheet.js';
import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { encodeVsdBlock } from './vsd-compression.js';
import { encodeVsdBlockToSize, VsdCompressionFitError, VSD_COMPRESSION_FIT_MAX_BYTES } from './vsd-compression-fit.js';
import { readVsdDrawing, VsdError, type VsdDrawingData, type VsdRecordLocation, type VsdShapeData, type VsdTransform } from './vsd-reader.js';
import { rewriteVsdBlocks } from './vsd-rebuild.js';
import { hasVsdComments } from './vsd-comments.js';
import { editVsdTransform, VsdPageSheets } from './vsd-shape-edit.js';
import { editVsdText } from './vsd-text.js';

/** Store a changed leaf at its original offset and size. This stays the first choice for a
 * same-length edit; `rewriteVsdBlocks` handles every change that does not fit. */
function replaceRecord(input: Uint8Array, drawing: VsdDrawingData, record: VsdRecordLocation, replacement: Uint8Array): Uint8Array {
 if (!drawing.writable) throw new VsdError('shared-or-overlapping-allocation');
 if((record.block.format&2)&&(record.block.bytes.length>VSD_COMPRESSION_FIT_MAX_BYTES||record.block.length>VSD_COMPRESSION_FIT_MAX_BYTES))throw new VsdError('compression-input-budget');
 const block = record.block, decoded = block.bytes.slice(); decoded.set(replacement, record.offset);
 let stored = block.format & 2 ? encodeVsdBlock(decoded) : decoded;
 if(stored.length!==block.length){
  // Only parsed chunk streams admit bounded exact-length token variation. Pointer
  // tables/blob prefixes and their undocumented metadata remain untouched.
  if(!(block.format&2)||![8,12,13].includes(block.format>>>4))throw new VsdError('unsafe-block-relocation');
  try{const fit=encodeVsdBlockToSize(decoded,block.length);if(!fit)throw new VsdError('unsafe-block-relocation');stored=fit.bytes;}
  catch(error){if(error instanceof VsdCompressionFitError)throw new VsdError(`compression-${error.reason}`);throw error;}
 }
 const stream = drawing.stream.slice(); stream.set(stored,block.offset);
 const result = resizeCompoundFileStream(input, drawing.streamPath, stream, { reuseReleased: true });
 if (!result.ok) throw new VsdError(`compound-resize-${result.reason}`);
 // Validate the entire reachable graph before the model commits candidate bytes.
 readVsdDrawing(result.bytes); return result.bytes;
}
export function replaceVsdShapeText(input: Uint8Array, pageId: number, shapeId: number, text: string): Uint8Array {
 if (typeof text !== 'string') throw new TypeError('VSD text must be a string');
 const drawing = readVsdDrawing(input), shape = drawing.pages.find(p => p.id === pageId)?.shapes.find(s => s.id === shapeId);
 if (!shape?.headerRecord) throw new VsdError('missing-shape');
 if (text === shape.text) return new Uint8Array(input);
 const candidate = replaceTextInPlace(input, drawing, shape, text) ?? rewriteVsdBlocks(input, drawing, new Map([[shape.headerRecord.block, editVsdText(shape, text)]]));
 if(readVsdDrawing(candidate).pages.find(p=>p.id===pageId)?.shapes.find(s=>s.id===shapeId)?.text!==text) throw new VsdError('text-edit-verification');
 return candidate;
}
/** The original exact-length write; undefined when the text or its encoding needs another size. */
function replaceTextInPlace(input: Uint8Array, drawing: VsdDrawingData, shape: VsdShapeData, text: string): Uint8Array | undefined {
 if (shape.text === undefined) return undefined;
 const before = shape.text, record = shape.textRecord!;
 if (shape.unsafeText || /[\u0000\ufffc\ufffd]/u.test(before) || /[\u0000\ufffc\ufffd]/u.test(text)) return undefined;
 if (text.length !== before.length) return undefined;
 for(let i=0;i<text.length;i++) if ((text.charCodeAt(i)<32 || before.charCodeAt(i)<32) && text[i]!==before[i]) return undefined;
 // Fatal decode also rejects unmatched surrogate input before any allocation.
 const replacement = record.block.bytes.slice(record.offset, record.offset + record.length);
 const view = new DataView(replacement.buffer);
 for (let i = 0; i < text.length; i++) view.setUint16(8 + i * 2, text.charCodeAt(i), true);
 new TextDecoder('utf-16le', {fatal:true}).decode(replacement.subarray(8));
 try { return replaceRecord(input, drawing, record, replacement); }
 catch (error) { if (error instanceof VsdError && ['unsafe-block-relocation','compression-work-limit','compression-input-budget'].includes(error.reason)) return undefined; throw error; }
}
export function replaceVsdShapeTransform(input: Uint8Array, pageId: number, shapeId: number, transform: VsdTransform, isNew = false): Uint8Array {
 const drawing = readVsdDrawing(input), shape = drawing.pages.find(p => p.id === pageId)?.shapes.find(s => s.id === shapeId);
 if (!shape?.transformRecord) throw new VsdError('missing-explicit-transform');
 const source=shape.transformRecord.block.bytes;
 // Length units are 0x20 to 0x4f; the angle uses 0x50 or 0x51. Values are always inches or radians.
 for(let i=0;i<7;i++) { const unit=source[shape.transformRecord.offset+i*9]!; if(i===6?unit!==0x50&&unit!==0x51&&unit!==0x20:unit<0x20||unit>0x4f) throw new VsdError('unsupported-transform-units'); }
 // Read each caller property once: an accessor may change between reads.
 const values = [transform.pinX,transform.pinY,transform.width,transform.height,transform.localPinX,transform.localPinY,transform.angle];
 const flipX=transform.flipX,flipY=transform.flipY;
 if (!values.every(Number.isFinite) || values[2]! < 0 || values[3]! < 0 || typeof flipX !== 'boolean' || typeof flipY !== 'boolean') throw new VsdError('invalid-transform');
 const next: VsdTransform = {pinX:values[0]!,pinY:values[1]!,width:values[2]!,height:values[3]!,localPinX:values[4]!,localPinY:values[5]!,angle:values[6]!,flipX,flipY};
 // Connectors have to follow the shape that they are glued to and avoid others, and comments follow the one that they are about.
 const sheets = new VsdPageSheets(drawing, drawing.pages.find(p => p.id === pageId)!);
 const glued = new VsdSheet(shape).hasGluedConnector() || !!avoidedVsdPlace(sheets, shapeId) || hasVsdComments(sheets, shapeId);
 const candidate = (glued ? undefined : replaceTransformInPlace(input, drawing, shape, next)) ?? editVsdTransform(input, pageId, shapeId, next, isNew);
 const actual=readVsdDrawing(candidate).pages.find(p=>p.id===pageId)?.shapes.find(s=>s.id===shapeId)?.transform;
 const changed=(Object.keys(next) as (keyof VsdTransform)[]).filter(key=>next[key]!==shape.transform![key]);
 if(!actual || changed.some(key=>actual[key]!==next[key])) throw new VsdError('transform-edit-verification');
 return candidate;
}
/** The original exact-size write for a top-level record that holds nothing but constants. */
function replaceTransformInPlace(input: Uint8Array, drawing: VsdDrawingData, shape: VsdShapeData, transform: VsdTransform): Uint8Array | undefined {
 const record = shape.transformRecord!;
 if (record.length !== 65 || shape.kind!=='shape' || shape.parentId!==0xffffffff || shape.masterPageId!==0xffffffff || shape.masterShapeId!==0xffffffff || shape.unsafeTransform) return undefined;
 const replacement = record.block.bytes.slice(record.offset, record.offset + 65), view = new DataView(replacement.buffer);
 [transform.pinX,transform.pinY,transform.width,transform.height,transform.localPinX,transform.localPinY,transform.angle].forEach((value,i)=>view.setFloat64(1+i*9, value, true));
 replacement[63] = +transform.flipX; replacement[64] = +transform.flipY;
 if (replacement.every((value,i)=>value===record.block.bytes[record.offset+i])) return new Uint8Array(input);
 try { return replaceRecord(input, drawing, record, replacement); }
 catch (error) { if (error instanceof VsdError && ['unsafe-block-relocation','compression-work-limit','compression-input-budget'].includes(error.reason)) return undefined; throw error; }
}
