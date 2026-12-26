/** Unified, checked format dispatch. Erased generics never substitute validation. */
import type { CompoundFileStreamResizeOptions } from './ole2-stream-resize.js';
import { openOle2, type Ole2Models } from './ole2-open.js';
import type { CfbDocument } from './cfb-document.js';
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

// Each function below names only the model it needs, so that applications bundle only that one.
const DOC:Pick<Ole2Models,'doc'>={doc:(bytes)=>new DocDocument(bytes)};
const XLS:Pick<Ole2Models,'xls'>={xls:(bytes)=>new XlsDocument(bytes)};
const PPT:Pick<Ole2Models,'ppt'>={ppt:(bytes)=>new PptDocument(bytes)};
const VSD:Pick<Ole2Models,'vsd'>={vsd:(bytes)=>new VsdDocument(bytes)};
const PUB:Pick<Ole2Models,'pub'>={pub:(bytes)=>new PubDocument(bytes)};
/** Default parsing preserves the original CFB inspection surface. Unsupported
 * Office decoding falls back to CfbDocument with an explicit diagnostic.
 * Checked parsing requires a runtime expectation. `expect:'cfb'` explicitly
 * selects container inspection for any valid compound file, as stored: a
 * password is not used. A wrong password always throws Ole2PasswordError. A file of
 * Excel 2 to 4 or Visio 2 has no container, so it is a workbook or drawing, or an error. */
export function parseOle2(input:Ole2Input,options?:Ole2OpenOptions):Ole2Document;
export function parseOle2<K extends Ole2Format>(input:Ole2Input,options:Ole2ParseOptions<K>):Ole2DocumentsByKind[K];
export function parseOle2(input:Ole2Input,options?:Ole2OpenOptions&{readonly expect?:Ole2Format}):Ole2Document {return openOle2(input,options,{...DOC,...XLS,...PPT,...VSD,...PUB});}
const opening=({password,repair}:Ole2OpenOptions)=>({password,repair});
export function parseDoc(input:Ole2Input,options:Ole2OpenOptions={}):DocDocument {return openOle2(input,{...opening(options),expect:'doc'},DOC);}
export function parseXls(input:Ole2Input,options:Ole2OpenOptions&XlsReadOptions={}):XlsDocument {
  const document=openOle2(input,{...opening(options),expect:'xls'},XLS);
  if(options.externalPaths)document.readAgain(options);
  return document;
}
export function parsePpt(input:Ole2Input,options:PptDocumentOptions&Ole2OpenOptions={}):PptDocument {
 const document=openOle2(input,{...opening(options),expect:'ppt'},PPT);
 if(options.ooxmlMirror!==undefined)document.ooxmlMirror=options.ooxmlMirror;
 if(options.fallbackPicture)document.fallbackPicture=options.fallbackPicture;
 return document;
}
export function parseVsd(input:Ole2Input,options:Pick<Ole2OpenOptions,'repair'>={}):VsdDocument {return openOle2(input,{repair:options.repair,expect:'vsd'},VSD);}
export function parsePub(input:Ole2Input,options:Pick<Ole2OpenOptions,'repair'>={}):PubDocument {return openOle2(input,{repair:options.repair,expect:'pub'},PUB);}
