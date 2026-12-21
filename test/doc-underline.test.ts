import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { expectRefused, expectWritten } from './doc-edit-assert.js';
import { DocDocument } from '../src/doc-document.js';
import { unwrapDocBytes } from '../src/ole-document-doc-cfb.js';
import { readDocFib, patchDocFib } from '../src/ole-document-doc-fib.js';
import { buildClxBytes } from '../src/ole-document-doc-pieces.js';
import { parseBteTable } from '../src/ole-document-doc-fkp.js';
import { writeDocCharacterRunUnderline, readDocCharacterRuns } from '../src/ole-document-doc-runs.js';
function prepared(variant = 'valid') {
 const input = new Uint8Array(readFileSync(new URL('./fixtures/doc/rich-runs.doc', import.meta.url)));
 const cfb = unwrapDocBytes(input)!, word = cfb.wordDocBytes.slice(), fib = readDocFib(word);
 const bte = parseBteTable(cfb.tableBytes, fib.plcfbteChpx), page = bte.pns[0]! * 512;
 const count = word[page + 511]!, rgb = page + (count + 1) * 4;
 const slots = Array.from({length: count}, (_, i) => rgb + i);
 const slot = slots.find(s => {const b = page + word[s]! * 2; return word.subarray(b+1,b+1+word[b]!).some((v,i,a)=>v===0x35 && a[i+1]===8);})!;
 const blob = page + word[slot]! * 2, length = word[blob]!;
 word.copyWithin(blob+4,blob+7,blob+1+length); word[blob]=length-3; word.set([0x3e,0x2a,1],blob+1);
 if(variant==='section-alias') new DataView(word.buffer).setUint16(blob-2,16,true);
 if(variant==='duplicate') word.set([0x3e,0x2a,1],blob+4);
 if(variant==='invalid') word[blob+3]=4;
 if(variant==='opaque') word[blob+4]=0x99;
 if(variant==='shared') word[slots.find(s=>word[s]!==word[slot])!]=word[slot]!;
 const table=cfb.tableBytes.slice();
 if(variant==='section-alias') new DataView(table.buffer).setInt32(fib.sed.fc+10,blob-2,true);
 if(variant==='reserved') new DataView(table.buffer).setUint32(fib.plcfbteChpx.fc+(bte.fcs.length)*4, bte.pns[0]! | 0x80000000,true);
 if(variant==='alias') new DataView(table.buffer).setUint32(fib.plcfbtePapx.fc+8,page/512 | 0x80000000,true);
 return cfb.rewrap(word,table);
}
describe('existing exclusive DOC underline',()=>{
 it('edits and restores the owned native single-underline fixture through the primary API',()=>{
  const input=new Uint8Array(readFileSync(new URL('./fixtures/doc/underline-runs.doc',import.meta.url))), doc=new DocDocument(input), paragraph=doc.paragraphs[1]!;
  expect(paragraph.runs[0]!.text).toBe('Bold text');expect(paragraph.runs[0]!.directUnderline).toBe('single');
  for(const value of ['double','none','single'] as const){paragraph.runs[0]!.directUnderline=value;expect(new DocDocument(doc.serialize()).paragraphs[1]!.runs[0]!.directUnderline).toBe(value);expect(doc.serialize().filter((v,i)=>v!==input[i]).length).toBe(value==='single'?0:1);}
  expect(doc.serialize()).toEqual(input);
 });
 it('changes one byte, refreshes raw operand and restores every source byte',()=>{
  const input=prepared(), doc=new DocDocument(input), p=doc.paragraphs[1]!, run=p.runs[0]!;
  expect(run.directUnderline).toBe('single'); run.directUnderline='double';
  expect(run.directUnderline).toBe('double'); expect(run.sprms.find(p=>p.opcode===0x2a3e)!.operand).toEqual([3]);
  expect(doc.serialize().filter((v,i)=>v!==input[i]).length).toBe(1);
  expect(()=>{run.directUnderline='none';}).toThrow('stale-run');
  p.runs[0]!.directUnderline='none'; expect(p.runs[0]!.directUnderline).toBe('none');
  p.runs[0]!.directUnderline='single'; expect(doc.serialize()).toEqual(input);
 });
 it('keeps noops clean and rejects primitive-invalid or coercive inputs atomically',()=>{
  const input=prepared(),doc=new DocDocument(input),run=doc.paragraphs[1]!.runs[0]!;
  run.directUnderline='single';expect(doc.dirty).toBe(false);
  for(const value of [undefined,null,1,'wavy',new String('single'),{toString(){run.directBold=false;return 'double';}}]){
   expect(()=>{run.directUnderline=value as never;}).toThrow('invalid-formatting');expect(doc.serialize()).toEqual(input);expect(doc.dirty).toBe(false);
  }
 });
 it('writes a new exception for shared and invalid operands and refuses opaque or broken ones',()=>{
  for(const variant of ['opaque','duplicate'])expectRefused(prepared(variant),doc=>{doc.paragraphs[1]!.runs[0]!.directUnderline='double';});
  for(const variant of ['invalid','shared']){expectWritten(prepared(variant),1,doc=>{doc.paragraphs[1]!.runs[0]!.directUnderline='double';},doc=>doc.paragraphs[1]!.runs[0]!.directUnderline,'double');}
 });
 it('ignores reserved CHPX PN bits without rewriting them and detects reserved-bit PAPX alias',()=>{
  const input=prepared('reserved'),doc=new DocDocument(input);expect(doc.paragraphs[1]!.runs[0]!.directUnderline).toBe('single');doc.paragraphs[1]!.runs[0]!.directUnderline='double';expect(doc.serialize().filter((v,i)=>v!==input[i]).length).toBe(1);
  const alias=prepared('alias'),target=new DocDocument(alias).paragraphs[1]!.runs[0]!;expect(()=>writeDocCharacterRunUnderline(alias,target.cpStart,target.cpEnd,'double')).toThrow('aliased-formatting');
 });
 it('writes missing operands and refuses partial physical run views in place',()=>{
  const original=new Uint8Array(readFileSync(new URL('./fixtures/doc/rich-runs.doc',import.meta.url))); const doc=new DocDocument(original);
  expect(doc.paragraphs[1]!.runs[0]!.directUnderline).toBeUndefined();expectWritten(original,1,d=>{d.paragraphs[1]!.runs[0]!.directUnderline='single';},d=>d.paragraphs[1]!.runs[0]!.directUnderline,'single');
  const input=prepared(),run=new DocDocument(input).paragraphs[1]!.runs[0]!;expect(()=>writeDocCharacterRunUnderline(input,run.cpStart+1,run.cpEnd,'double')).toThrow('unsupported-formatting');
 });
 it('leaves a run that a section exception shares untouched and writes a new one',()=>{const input=prepared('section-alias'),old=unwrapDocBytes(input)!.wordDocBytes;expectWritten(input,1,doc=>{doc.paragraphs[1]!.runs[0]!.directUnderline='double';expect(Buffer.compare(unwrapDocBytes(doc.serialize())!.wordDocBytes.subarray(1024,old.length),old.subarray(1024))).toBe(0);},doc=>doc.paragraphs[1]!.runs[0]!.directUnderline,'double');});
 it('bounds aggregate CHPX operands before allocating unbounded stale rows',()=>{
  const cfb=unwrapDocBytes(prepared())!, fib=readDocFib(cfb.wordDocBytes), pages=3200, base=Math.ceil(cfb.wordDocBytes.length/512)*512;
  const word=new Uint8Array(base+pages*512);word.set(cfb.wordDocBytes);const table=new Uint8Array(cfb.tableBytes.length+pages*8+4);table.set(cfb.tableBytes);
  const wv=new DataView(word.buffer),tv=new DataView(table.buffer),fc=cfb.tableBytes.length;
  for(let i=0;i<=pages;i++)tv.setInt32(fc+i*4,2048+i*2,true);
  for(let i=0;i<pages;i++){const page=base+i*512;tv.setUint32(fc+(pages+1)*4+i*4,page/512,true);wv.setInt32(page,2048+i*2,true);wv.setInt32(page+4,2050+i*2,true);word[page+8]=5;word[page+10]=255;word[page+511]=1;for(let j=0;j<85;j++)word.set([0x35,8,0],page+11+j*3);}
  const descriptor=fib.fibRgFcLcbOffset+12*8;wv.setUint32(descriptor,fc,true);wv.setUint32(descriptor+4,pages*8+4,true);
  const input=cfb.rewrap(word,table), doc=new DocDocument(input);expect(()=>doc.paragraphs[1]!.runs).toThrow('unsupported-formatting');expect(()=>writeDocCharacterRunUnderline(input,23,32,'double')).toThrow('Formatting SPRM limit');expect(doc.dirty).toBe(false);expect(Buffer.compare(Buffer.from(doc.serialize()),Buffer.from(input))).toBe(0);
 });
 it('shares frozen formatting snapshots across sixty thousand piece aliases and refuses their writes',()=>{
  const cfb=unwrapDocBytes(prepared())!, fib=readDocFib(cfb.wordDocBytes), n=60000, base=Math.ceil(cfb.wordDocBytes.length/512)*512, page=base+512;
  const word=new Uint8Array(base+1024);word.set(cfb.wordDocBytes);word[base]=66;const wv=new DataView(word.buffer);
  wv.setInt32(page,base,true);wv.setInt32(page+4,base+1,true);word[page+8]=5;word[page+10]=255;word[page+511]=1;
  for(let j=0;j<85;j++)word.set(j===0?[0x3e,0x2a,1]:[0x36,8,0],page+11+j*3);
  const clx=buildClxBytes(Array.from({length:n},(_,i)=>({cpStart:i,cpEnd:i+1,fc:base,compressed:true,flagsWord:0,prm:0})));
  const bteFc=cfb.tableBytes.length, clxFc=bteFc+12, table=new Uint8Array(clxFc+clx.length);table.set(cfb.tableBytes);table.set(clx,clxFc);const tv=new DataView(table.buffer);tv.setInt32(bteFc,base,true);tv.setInt32(bteFc+4,base+1,true);tv.setUint32(bteFc+8,page/512,true);
  patchDocFib(word,fib,{ccpText:n,cbMac:word.length,clx:{fc:clxFc,lcb:clx.length},plcfbteChpx:{fc:bteFc,lcb:12},plcfbtePapx:fib.plcfbtePapx});
  const input=cfb.rewrap(word,table), runs=readDocCharacterRuns(input);expect(runs).toHaveLength(n);expect(new Set(runs.map(r=>r.sprms)).size).toBe(1);expect(runs[0]!.sprms).toHaveLength(85);expect(Object.isFrozen(runs[0]!.sprms)).toBe(true);expect(Object.isFrozen(runs[0]!.sprms[0]!.operand)).toBe(true);expect(()=>{(runs[0]!.sprms[0]!.operand as number[])[0]=3;}).toThrow();expect(runs[n-1]!.directUnderline).toBe('single');expect(()=>writeDocCharacterRunUnderline(input,0,1,'double')).toThrow('shared-formatting');
 });
 it('validates low-level inputs before inspection',()=>{for(const value of ['wavy',0,null])expect(()=>writeDocCharacterRunUnderline(new Uint8Array(),0,1,value as never)).toThrow('invalid-formatting');});
});
