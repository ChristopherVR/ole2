import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { encodeVsdBlock } from './vsd-compression.js';
import { encodeVsdBlockToSize, VsdCompressionFitError, VSD_COMPRESSION_FIT_MAX_BYTES } from './vsd-compression-fit.js';
import { readVsdDrawing, VsdError, type VsdBlock, type VsdDrawingData, type VsdRecordLocation, type VsdShapeData, type VsdTransform } from './vsd-reader.js';
import { spliceVsdBytes, type VsdSplice } from './vsd-chunks.js';
import { rebuildVsdStream } from './vsd-rebuild.js';
import { editVsdText } from './vsd-text.js';

/** Store a changed leaf at its original offset and size. This stays the first choice for a
 * same-length edit; `rewriteBlock` handles every change that does not fit. */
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
 const result = resizeCompoundFileStream(input, drawing.streamPath, stream);
 if (!result.ok) throw new VsdError(`compound-resize-${result.reason}`);
 // Validate the entire reachable graph before the model commits candidate bytes.
 readVsdDrawing(result.bytes); return result.bytes;
}
/** Apply splices to one decoded block, move everything behind it and fix the pointers. */
export function rewriteVsdBlock(input: Uint8Array, drawing: VsdDrawingData, block: VsdBlock, splices: readonly VsdSplice[]): Uint8Array {
 if (!drawing.writable) throw new VsdError('shared-or-overlapping-allocation');
 if (block.bytes.length>VSD_COMPRESSION_FIT_MAX_BYTES||block.length>VSD_COMPRESSION_FIT_MAX_BYTES) throw new VsdError('compression-input-budget');
 if (![8,12,13].includes(block.format>>>4)) throw new VsdError('unsupported-block-format');
 const stream = rebuildVsdStream(drawing, new Map([[block, spliceVsdBytes(block.bytes, splices)]]));
 const result = resizeCompoundFileStream(input, drawing.streamPath, stream);
 if (!result.ok) throw new VsdError(`compound-resize-${result.reason}`);
 const next = readVsdDrawing(result.bytes);
 if (next.blocks.length !== drawing.blocks.length || next.blocks.some((b,i)=>b.type!==drawing.blocks[i]!.type)) throw new VsdError('rebuild-verification');
 return result.bytes;
}
export function replaceVsdShapeText(input: Uint8Array, pageId: number, shapeId: number, text: string): Uint8Array {
 if (typeof text !== 'string') throw new TypeError('VSD text must be a string');
 const drawing = readVsdDrawing(input), shape = drawing.pages.find(p => p.id === pageId)?.shapes.find(s => s.id === shapeId);
 if (!shape?.textRecord || shape.text === undefined) throw new VsdError('missing-explicit-shape-text');
 if (text === shape.text) return input.slice();
 const candidate = replaceTextInPlace(input, drawing, shape, text) ?? rewriteVsdBlock(input, drawing, shape.textRecord.block, editVsdText(shape, text));
 if(readVsdDrawing(candidate).pages.find(p=>p.id===pageId)?.shapes.find(s=>s.id===shapeId)?.text!==text) throw new VsdError('text-edit-verification');
 return candidate;
}
/** The original exact-length write; undefined when the text or its encoding needs another size. */
function replaceTextInPlace(input: Uint8Array, drawing: VsdDrawingData, shape: VsdShapeData, text: string): Uint8Array | undefined {
 const before = shape.text!, record = shape.textRecord!;
 if (shape.unsafeText || /[\u0000\ufffc\ufffd]/u.test(before) || /[\u0000\ufffc\ufffd]/u.test(text)) return undefined;
 if (text.length !== before.length) return undefined;
 for(let i=0;i<text.length;i++) if ((text.charCodeAt(i)<32 || before.charCodeAt(i)<32) && text[i]!==before[i]) return undefined;
 // Fatal decode also rejects unmatched surrogate input before any allocation.
 const replacement = record.block.bytes.slice(record.offset, record.offset + record.length);
 const view = new DataView(replacement.buffer);
 for (let i = 0; i < text.length; i++) view.setUint16(8 + i * 2, text.charCodeAt(i), true);
 new TextDecoder('utf-16le', {fatal:true}).decode(replacement.subarray(8));
 try { return replaceRecord(input, drawing, record, replacement); }
 catch (error) { if (error instanceof VsdError && ['unsafe-block-relocation','compression-work-limit'].includes(error.reason)) return undefined; throw error; }
}
export function replaceVsdShapeTransform(input: Uint8Array, pageId: number, shapeId: number, transform: VsdTransform): Uint8Array {
 const drawing = readVsdDrawing(input), shape = drawing.pages.find(p => p.id === pageId)?.shapes.find(s => s.id === shapeId);
 if (!shape?.transformRecord || shape.transformRecord.length !== 65) throw new VsdError('missing-or-formula-transform');
 if(shape.kind!=='shape' || shape.parentId!==0xffffffff || shape.masterPageId!==0xffffffff || shape.masterShapeId!==0xffffffff || shape.unsafeTransform) throw new VsdError('dependent-transform');
 const source=shape.transformRecord.block.bytes;
 for(let i=0;i<7;i++) if(source[shape.transformRecord.offset+i*9] !== (i===6?80:64)) throw new VsdError('unsupported-transform-units');
 const values = [transform.pinX,transform.pinY,transform.width,transform.height,transform.localPinX,transform.localPinY,transform.angle];
 const flipX=transform.flipX,flipY=transform.flipY;
 if (!values.every(Number.isFinite) || values[2]! < 0 || values[3]! < 0 || typeof flipX !== 'boolean' || typeof flipY !== 'boolean') throw new VsdError('invalid-transform');
 const replacement = shape.transformRecord.block.bytes.slice(shape.transformRecord.offset, shape.transformRecord.offset + 65), view = new DataView(replacement.buffer);
 for (let i=0;i<7;i++) view.setFloat64(1+i*9, values[i]!, true);
 replacement[63] = +flipX; replacement[64] = +flipY;
 if (replacement.every((value,i)=>value===shape.transformRecord!.block.bytes[shape.transformRecord!.offset+i])) return input.slice();
 const candidate=replaceRecord(input, drawing, shape.transformRecord, replacement);
 const actual=readVsdDrawing(candidate).pages.find(p=>p.id===pageId)?.shapes.find(s=>s.id===shapeId)?.transform;
 if(!actual || [actual.pinX,actual.pinY,actual.width,actual.height,actual.localPinX,actual.localPinY,actual.angle].some((n,i)=>n!==values[i]) || actual.flipX!==flipX || actual.flipY!==flipY) throw new VsdError('transform-edit-verification');
 return candidate;
}
