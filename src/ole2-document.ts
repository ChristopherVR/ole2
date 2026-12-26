/** Unified, checked format dispatch. Erased generics never substitute validation. */
import { Ole2DocumentError, Ole2PasswordError } from './ole2-document-base.js';
import { openOfficeDocument } from './office-encryption.js';
import { isBareOldWorkbook } from './legacy-excel-old-records.js';
import { isVsdBareStream } from './vsd-reader.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { repairIrregularCompoundFile, type CompoundFileStreamResizeOptions } from './ole2-stream-resize.js';
import { CfbDocument } from './cfb-document.js';
import { DocDocument } from './doc-document.js';
import { XlsDocument } from './xls-document.js';
import type { XlsReadOptions } from './legacy-excel-workbook-types.js';
import { PptDocument, type PptDocumentOptions } from './ppt-document.js';
import { VsdDocument } from './vsd-document.js';
import { PubDocument } from './pub-document.js';

export type Ole2Input = Uint8Array | ArrayBuffer;
export type Ole2Document = CfbDocument | DocDocument | XlsDocument | PptDocument | VsdDocument | PubDocument;
export interface Ole2DocumentsByKind {cfb:CfbDocument;doc:DocDocument;xls:XlsDocument;ppt:PptDocument;vsd:VsdDocument;pub:PubDocument}
export type Ole2Format = keyof Ole2DocumentsByKind;
/** `password` opens a protected DOC, XLS or PPT file. It is ignored for an unprotected one. */
export interface Ole2PasswordOptions {readonly password?:string}
/** `repair` rebuilds an irregular container before the file is opened, so that every edit works on
 * it; `document.repaired` then tells what was wrong. Regular files are opened as they are. */
export interface Ole2OpenOptions extends Ole2PasswordOptions, Pick<CompoundFileStreamResizeOptions,'repair'> {}
export interface Ole2ParseOptions<K extends Ole2Format> extends Ole2OpenOptions {readonly expect:K}
export interface Ole2ModelDiagnostic {readonly code:'ambiguous-format'|'unsupported-model';readonly message:string;
 /** Set when the file is protected and no password was given. */
 readonly passwordRequired?:true}

export { CfbStorage, CfbStream, type CfbEntry } from './cfb-storage.js';
export { CfbDocument } from './cfb-document.js';

function bytesOf(input:Ole2Input):Uint8Array {
 if(ArrayBuffer.isView(input))return new Uint8Array(new Uint8Array(input.buffer,input.byteOffset,input.byteLength));
 try {return new Uint8Array(ArrayBuffer.prototype.slice.call(input,0));}
 catch {throw new TypeError('OLE2 input must be an ArrayBuffer or Uint8Array');}
}
/** `Contents` is a common name, so the signature and the text stream decide. */
function isPublication(bytes:Uint8Array):boolean {
 const contents=readCompoundFileStream(bytes,['Contents']);
 return contents!==undefined&&contents.length>4&&contents[0]===0xe8&&contents[1]===0xac&&contents[3]===0&&(contents[2]===0x2c||contents[2]===0x22)
  &&readCompoundFileStream(bytes,['Quill','QuillSub','CONTENTS'])!==undefined;
}
function detect(bytes:Uint8Array):{format?:'doc'|'xls'|'ppt'|'vsd'|'pub';ambiguous:boolean} {
 const root=(name:string)=>readCompoundFileStream(bytes,[name])!==undefined;
 const formats:Array<'doc'|'xls'|'ppt'|'vsd'|'pub'>=[];
 if(root('WordDocument'))formats.push('doc');
 const workbook=root('Workbook'),book=root('Book');
 if(workbook||book)formats.push('xls');
 if(root('PowerPoint Document'))formats.push('ppt');
 if(root('VisioDocument'))formats.push('vsd');
 if(isPublication(bytes))formats.push('pub');
 return {format:formats.length===1?formats[0]:undefined,ambiguous:formats.length>1||(workbook&&book)};
}
/** Default parsing preserves the original CFB inspection surface. Unsupported
 * Office decoding falls back to CfbDocument with an explicit diagnostic.
 * Checked parsing requires a runtime expectation. `expect:'cfb'` explicitly
 * selects container inspection for any valid compound file, as stored: a
 * password is not used. A wrong password always throws Ole2PasswordError. A file of
 * Excel 2 to 4 or Visio 2 has no container, so it is a workbook or drawing, or an error. */
export function parseOle2(input:Ole2Input,options?:Ole2OpenOptions):Ole2Document;
export function parseOle2<K extends Ole2Format>(input:Ole2Input,options:Ole2ParseOptions<K>):Ole2DocumentsByKind[K];
export function parseOle2(input:Ole2Input,options?:Ole2OpenOptions&{readonly expect?:Ole2Format}):Ole2Document {
 const bytes=bytesOf(input);
 if(options?.expect!=='cfb'&&isBareOldWorkbook(bytes))return openOldWorkbook(bytes,options);
 if(options?.expect!=='cfb'&&isVsdBareStream(bytes))return openBareDrawing(bytes,options?.expect);
 if(!options?.repair)return openDocument(bytes,options);
 // The reader reports what is wrong with a file that is no compound file at all.
 const container=new CfbDocument(bytes);
 const repaired=repairIrregularCompoundFile(bytes,options.repair);
 if(!repaired)return openDocument(bytes,options,container);
 const document=openDocument(repaired.bytes,options);
 document.keepRepairReport({warnings:repaired.warnings,dropped:repaired.dropped});
 return document;
}
function openDocument(bytes:Uint8Array,options?:Ole2PasswordOptions&{readonly expect?:Ole2Format},container=new CfbDocument(bytes)):Ole2Document {
 const checked=options?.expect!==undefined;
 const detected=detect(bytes);
 if(options?.expect==='cfb')return new CfbDocument(bytes,detected.format,detected.ambiguous?[{code:'ambiguous-format',message:'Multiple root format identities; container inspection only.'}]:[]);
 if(detected.ambiguous) {
  if(checked)throw new Ole2DocumentError('ambiguous-format','Multiple root format identities; no format model can be selected.');
  return new CfbDocument(bytes,undefined,[{code:'ambiguous-format',message:'Multiple root format identities; container inspection only.'}]);
 }
 if(checked&&options.expect!==detected.format)throw new Ole2DocumentError('format-mismatch',`Expected ${options.expect}; detected ${detected.format??'cfb'}.`);
 if(!detected.format)return container;
 try {
  const opened=openOfficeDocument(bytes,options?.password);
  const document=createModel(detected.format,opened.bytes);
  if(opened.protection)document.keepProtection(opened.protection);
  return document;
 } catch(error) {
  const passwordRequired=error instanceof Ole2PasswordError&&error.code==='password-required';
  if(error instanceof Ole2PasswordError&&(checked||options?.password!==undefined))throw error;
  if(checked)throw new Ole2DocumentError('unsupported-model',`Cannot decode ${detected.format} model: ${error instanceof Error?error.message:String(error)}`);
  return new CfbDocument(bytes,detected.format,[{code:'unsupported-model',message:error instanceof Error?error.message:String(error),...(passwordRequired?{passwordRequired}:{})}]);
 }
}
/** Files of Excel 2 to 4 have no container that could be inspected instead of a workbook that is not readable. */
function openOldWorkbook(bytes:Uint8Array,options?:Ole2PasswordOptions&{readonly expect?:Ole2Format}):XlsDocument {
 if(options?.expect!==undefined&&options.expect!=='xls')throw new Ole2DocumentError('format-mismatch',`Expected ${options.expect}; detected xls.`);
 try {
  const opened=openOfficeDocument(bytes,options?.password);
  const document=new XlsDocument(opened.bytes);
  if(opened.protection)document.keepProtection(opened.protection);
  return document;
 } catch(error) {
  if(error instanceof Ole2PasswordError)throw error;
  throw new Ole2DocumentError('unsupported-model',`Cannot decode xls model: ${error instanceof Error?error.message:String(error)}`);
 }
}
/** The same holds for drawings of Visio 2. */
function openBareDrawing(bytes:Uint8Array,expect?:Ole2Format):VsdDocument {
 if(expect!==undefined&&expect!=='vsd')throw new Ole2DocumentError('format-mismatch',`Expected ${expect}; detected vsd.`);
 try {return new VsdDocument(bytes);}
 catch(error) {throw new Ole2DocumentError('unsupported-model',`Cannot decode vsd model: ${error instanceof Error?error.message:String(error)}`);}
}
function createModel(format:'doc'|'xls'|'ppt'|'vsd'|'pub',bytes:Uint8Array):DocDocument|XlsDocument|PptDocument|VsdDocument|PubDocument {
 switch(format) {
  case'doc':return new DocDocument(bytes);
  case'xls':return new XlsDocument(bytes);
  case'ppt':return new PptDocument(bytes);
  case'vsd':return new VsdDocument(bytes);
  case'pub':return new PubDocument(bytes);
 }
}
const opening=({password,repair}:Ole2OpenOptions)=>({password,repair});
export function parseDoc(input:Ole2Input,options:Ole2OpenOptions={}):DocDocument {return parseOle2(input,{...opening(options),expect:'doc'});}
export function parseXls(input:Ole2Input,options:Ole2OpenOptions&XlsReadOptions={}):XlsDocument {
  const document=parseOle2(input,{...opening(options),expect:'xls'});
  if(options.externalPaths)document.readAgain(options);
  return document;
}
export function parsePpt(input:Ole2Input,options:PptDocumentOptions&Ole2OpenOptions={}):PptDocument {
 const document=parseOle2(input,{...opening(options),expect:'ppt'});
 if(options.ooxmlMirror!==undefined)document.ooxmlMirror=options.ooxmlMirror;
 return document;
}
export function parseVsd(input:Ole2Input,options:Pick<Ole2OpenOptions,'repair'>={}):VsdDocument {return parseOle2(input,{repair:options.repair,expect:'vsd'});}
export function parsePub(input:Ole2Input,options:Pick<Ole2OpenOptions,'repair'>={}):PubDocument {return parseOle2(input,{repair:options.repair,expect:'pub'});}
