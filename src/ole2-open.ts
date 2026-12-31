/** Opens a file with the models that a caller names. Whoever passes one model bundles only that one. */
import {withoutOldCopy} from './legacy-excel-both-versions.js';
import { Ole2DocumentError, Ole2PasswordError } from './ole2-document-base.js';
import { openOfficeDocument } from './office-encryption.js';
import { isBareOldWorkbook } from './legacy-excel-old-records.js';
import { isVsdBareStream } from './vsd-reader.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { repairIrregularCompoundFile } from './ole2-stream-resize.js';
import { withRootName } from './doc-root-name.js';
import { CfbDocument } from './cfb-document.js';
import type { Ole2Document, Ole2DocumentsByKind, Ole2Format, Ole2Input, Ole2OpenOptions, Ole2PasswordOptions } from './ole2-document.js';
import type { VsdDocument } from './vsd-document.js';
import type { XlsDocument } from './xls-document.js';

type Office = Exclude<Ole2Format,'cfb'>;
/** Creates the document of a format from its decrypted bytes. */
export type Ole2Models = {readonly [K in Office]:(bytes:Uint8Array)=>Ole2DocumentsByKind[K]};
type Expected = Ole2PasswordOptions&{readonly expect?:Ole2Format};

function modelOf<K extends Office>(models:Partial<Ole2Models>,format:K):Ole2Models[K] {
 const model=models[format];
 if(!model)throw new Ole2DocumentError('unsupported-model',`No model for ${format} files.`);
 return model as Ole2Models[K];
}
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
function detect(bytes:Uint8Array):{format?:'doc'|'xls'|'ppt'|'vsd'|'pub';ambiguous:boolean;both?:boolean} {
 const root=(name:string)=>readCompoundFileStream(bytes,[name])!==undefined;
 const formats:Array<'doc'|'xls'|'ppt'|'vsd'|'pub'>=[];
 if(root('WordDocument'))formats.push('doc');
 const workbook=root('Workbook'),book=root('Book');
 if(workbook||book)formats.push('xls');
 if(root('PowerPoint Document'))formats.push('ppt');
 if(root('VisioDocument'))formats.push('vsd');
 if(isPublication(bytes))formats.push('pub');
 const both=formats.length===1&&workbook&&book;
 return {format:formats.length===1&&!both?formats[0]:undefined,ambiguous:formats.length>1||both,both};
}
/** Whether a file is a Word document. A container that cannot be read is reported later, as it was given. */
function isDocument(bytes:Uint8Array):boolean {
 try {return detect(bytes).format==='doc';}
 catch {return false;}
}
/** Without `expect` every model has to be there; with it, that one is enough. */
export function openOle2<K extends Office>(input:Ole2Input,options:Ole2OpenOptions&{readonly expect:K},models:Pick<Ole2Models,K>):Ole2DocumentsByKind[K];
export function openOle2(input:Ole2Input,options:Ole2OpenOptions&{readonly expect?:Ole2Format}|undefined,models:Ole2Models):Ole2Document;
export function openOle2(input:Ole2Input,options:Ole2OpenOptions&{readonly expect?:Ole2Format}|undefined,models:Partial<Ole2Models>):Ole2Document {
 const bytes=bytesOf(input);
 if(options?.expect!=='cfb'&&isBareOldWorkbook(bytes))return openOldWorkbook(bytes,options,models);
 if(options?.expect!=='cfb'&&isVsdBareStream(bytes))return openBareDrawing(bytes,options?.expect,models);
 const named=withRootName(bytes);
 if(named!==bytes&&(options?.expect??'doc')==='doc'&&isDocument(named)) {
  const document=openOle2(named,options,models as Ole2Models);
  document.keepUntouched(bytes);
  return document;
 }
 if(!options?.repair)return openDocument(bytes,options,models);
 // The reader reports what is wrong with a file that is no compound file at all.
 const container=new CfbDocument(bytes);
 const repaired=repairIrregularCompoundFile(bytes,options.repair);
 if(!repaired)return openDocument(bytes,options,models,container);
 const document=openDocument(repaired.bytes,options,models);
 document.keepRepairReport({warnings:repaired.warnings,dropped:repaired.dropped});
 return document;
}
function openDocument(bytes:Uint8Array,options:Expected|undefined,models:Partial<Ole2Models>,container=new CfbDocument(bytes)):Ole2Document {
 const checked=options?.expect!==undefined;
 const detected=detect(bytes);
 if(options?.expect!=='cfb'&&!detected.format&&detected.both) {
  const current=withoutOldCopy(bytes);
  if(current) {
   const document=openDocument(current,options,models);
   document.keepUntouched(bytes);
   return document;
  }
 }
 if(options?.expect==='cfb')return new CfbDocument(bytes,detected.format,detected.ambiguous?[{code:'ambiguous-format',message:'Multiple root format identities; container inspection only.'}]:[]);
 if(detected.ambiguous) {
  if(checked)throw new Ole2DocumentError('ambiguous-format','Multiple root format identities; no format model can be selected.');
  return new CfbDocument(bytes,undefined,[{code:'ambiguous-format',message:'Multiple root format identities; container inspection only.'}]);
 }
 if(checked&&options.expect!==detected.format)throw new Ole2DocumentError('format-mismatch',`Expected ${options.expect}; detected ${detected.format??'cfb'}.`);
 if(!detected.format)return container;
 try {
  const opened=openOfficeDocument(bytes,options?.password);
  const document=modelOf(models,detected.format)(opened.bytes);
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
function openOldWorkbook(bytes:Uint8Array,options:Expected|undefined,models:Partial<Ole2Models>):XlsDocument {
 if(options?.expect!==undefined&&options.expect!=='xls')throw new Ole2DocumentError('format-mismatch',`Expected ${options.expect}; detected xls.`);
 try {
  const opened=openOfficeDocument(bytes,options?.password);
  const document=modelOf(models,'xls')(opened.bytes);
  if(opened.protection)document.keepProtection(opened.protection);
  return document;
 } catch(error) {
  if(error instanceof Ole2PasswordError)throw error;
  throw new Ole2DocumentError('unsupported-model',`Cannot decode xls model: ${error instanceof Error?error.message:String(error)}`);
 }
}
/** The same holds for drawings of Visio 2. */
function openBareDrawing(bytes:Uint8Array,expect:Ole2Format|undefined,models:Partial<Ole2Models>):VsdDocument {
 if(expect!==undefined&&expect!=='vsd')throw new Ole2DocumentError('format-mismatch',`Expected ${expect}; detected vsd.`);
 try {return modelOf(models,'vsd')(bytes);}
 catch(error) {throw new Ole2DocumentError('unsupported-model',`Cannot decode vsd model: ${error instanceof Error?error.message:String(error)}`);}
}
