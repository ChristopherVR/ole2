/** Shared ownership and transactional serialization for editable legacy models. */
import { parseOle2 as parseContainer } from './ole2-parser-read.js';
import { editOleDocumentProperties, OleDocumentProperties, type OleDocumentPropertyEdit } from './ole-document-properties.js';
import type { OlePropertyEditOptions } from './ole-property-types.js';
import type { CompoundFileRepairReport } from './ole2-tree-write.js';
import { protectOfficeDocument, type OfficeEncryption, type OfficeEncryptionScheme, type OfficeProtection } from './office-encryption.js';
import { UnsupportedOle2EditError } from './ole2-document-error.js';
import { isBareOldWorkbook } from './legacy-excel-old-records.js';
import { clearUnusedSectors } from './cfb-in-place.js';
import type { Ole2DirectoryEntry, Ole2File, Ole2ParseWarning } from './ole2-parser-types.js';

const copyOf = (bytes: Uint8Array | undefined) => bytes === undefined ? undefined : new Uint8Array(bytes);
const detachEntry = (entry: Ole2DirectoryEntry): Ole2DirectoryEntry => ({
 ...entry,
 clsid: new Uint8Array(entry.clsid),
 path: entry.path && [...entry.path],
 created: entry.created && new Date(entry.created),
 modified: entry.modified && new Date(entry.modified),
});

/** Files of Excel 2 to 4 and of Visio 2 are a stream without a compound file around it. */
const NO_CONTAINER: Ole2File = {
 entries: [], warnings: [],
 getStream: () => undefined, getStreamByPath: () => undefined, getStreamById: () => undefined, findEntry: () => undefined,
};

export type Ole2DocumentKind = 'cfb' | 'doc' | 'xls' | 'ppt' | 'vsd' | 'pub';
export interface Ole2DocumentCapabilities {
 readonly read: readonly string[];
 readonly write: readonly string[];
 readonly limitations: readonly string[];
}
export * from './ole2-document-error.js';
/** How to save: `password` sets a new one, and null saves without protection.
 * Omitted, a protected document keeps its password and scheme. `scheme` replaces
 * the encryption scheme and needs a password, given here or used to open the file.
 * `clearUnused` overwrites with zeros the parts of the container that no stream uses, where
 * content that was deleted or replaced can still stand; bytes inside a stream stay. */
export interface Ole2SerializeOptions { readonly password?: string | null; readonly scheme?: OfficeEncryptionScheme; readonly clearUnused?: boolean }

/** Models own their bytes. Inspection arrays and returned streams are detached
 * snapshots; supported model setters are the only document mutation path. */
export abstract class Ole2DocumentBase implements Ole2File {
 abstract readonly kind: Ole2DocumentKind;
 abstract readonly capabilities: Ole2DocumentCapabilities;
 #bytes: Uint8Array;
 #container: Ole2File;
 #dirty = false;
 #revision = 0;
 #documentProperties: OleDocumentProperties | undefined;
 #protection: OfficeProtection | undefined;
 #repaired: CompoundFileRepairReport | undefined;
 #untouched: Uint8Array | undefined;
 readonly #isBare: (bytes: Uint8Array) => boolean;
 /** `bare` accepts files without a container: with `true` a workbook stream of Excel 2 to 4. */
 constructor(input: Uint8Array, bare: boolean | ((bytes: Uint8Array) => boolean) = false) {
  this.#bytes = new Uint8Array(input);
  this.#isBare = typeof bare === 'function' ? bare : bare ? isBareOldWorkbook : () => false;
  this.#container = this.#contain(this.#bytes);
 }
 #contain(bytes: Uint8Array): Ole2File { return this.#isBare(bytes) ? NO_CONTAINER : parseContainer(bytes.buffer as ArrayBuffer); }
 /** Whether the file is a bare stream, of Excel 2 to 4 or Visio 2. */
 protected get hasNoContainer(): boolean { return this.#container === NO_CONTAINER; }
 get dirty(): boolean { return this.#dirty; }
 get revision(): number { return this.#revision; }
 get entries(): Ole2DirectoryEntry[] {
  return this.#container.entries.map(detachEntry);
 }
 get warnings(): Ole2ParseWarning[] { return this.#container.warnings.map(warning => ({...warning})); }
 readonly #getStream = (name: string): Uint8Array | undefined => copyOf(this.#container.getStream(name));
 readonly #getStreamByPath = (path: string | readonly string[]): Uint8Array | undefined => copyOf(this.#container.getStreamByPath(path));
 readonly #getStreamById = (id: number): Uint8Array | undefined => copyOf(this.#container.getStreamById(id));
 readonly #findEntry = (path: string | readonly string[]): Ole2DirectoryEntry | undefined => {
  const entry = this.#container.findEntry(path);
  return entry && detachEntry(entry);
 };
 /** Retain the original detachable callback API while observing current state. */
 get getStream(): Ole2File['getStream'] { return this.#getStream; }
 get getStreamByPath(): Ole2File['getStreamByPath'] { return this.#getStreamByPath; }
 get getStreamById(): Ole2File['getStreamById'] { return this.#getStreamById; }
 get findEntry(): Ole2File['findEntry'] { return this.#findEntry; }
 /** Built-in and custom document properties ([MS-OLEPS]), shared by every format. */
 get documentProperties(): OleDocumentProperties {
  return this.#documentProperties ??= new OleDocumentProperties(() => this.#bytes, (edits, options) => {
   if(this.hasNoContainer) throw new UnsupportedOle2EditError(this.kind === 'vsd' ? 'version-2' : 'excel-4-and-earlier-need-an-upgrade');
   const result = editOleDocumentProperties(this.#bytes, edits, options);
   if(!result.ok) throw new UnsupportedOle2EditError(result.reason);
   if(result.bytes === this.#bytes) return;
   this.commitBytes(result.bytes);
   this.propertiesCommitted(edits, options);
  });
 }
 /** Called after a property edit is committed. A model that builds later edits from
  * an earlier copy of the file must carry the change over to that copy. */
 protected propertiesCommitted(_edits: readonly OleDocumentPropertyEdit[], _options?: OlePropertyEditOptions): void {}
 /** Isolated working input: codecs cannot accidentally mutate current state. */
 protected getBytes(): Uint8Array { return new Uint8Array(this.#bytes); }
 /** Validate a candidate before changing any owned state. No-op stays clean. */
 protected commitBytes(candidate: Uint8Array): void {
  const next = new Uint8Array(candidate);
  const container = this.hasNoContainer ? this.#contain(next) : parseContainer(next.buffer as ArrayBuffer);
  if(next.length === this.#bytes.length && next.every((value,index) => value === this.#bytes[index])) return;
  this.#bytes = next; this.#container = container; this.#dirty = true; this.#revision++;
 }
 /** How the opened file was protected; undefined for an unprotected one. The model
  * and every stream read from it are decrypted. */
 get encryption(): OfficeEncryption | undefined { return this.#protection?.encryption; }
 /** @internal Set once by the parser, so that saving protects the document again. */
 keepProtection(protection: OfficeProtection): void { this.#protection ??= protection; }
 /** Set when the `repair` option rebuilt the container on opening: its irregularities and the
  * streams that were left out. `serialize()` then returns the rebuilt file even without an edit. */
 get repaired(): CompoundFileRepairReport | undefined { return this.#repaired; }
 /** @internal Set once by the parser. */
 keepRepairReport(report: CompoundFileRepairReport): void { this.#repaired ??= Object.freeze(report); }
 /** @internal The file as it was given, which an unchanged document returns, when the model works on a part of it. */
 keepUntouched(original: Uint8Array): void { this.#untouched ??= original; }
 /** Serialization retains opaque bytes and returns an independent copy. It
 * does not reset dirty state or imply unsupported content can be reconstructed.
 * A document opened with a password is protected again with the same password and
 * scheme and a new salt; an XOR-obfuscated workbook that has drawings changes to
 * RC4 CryptoAPI, as in Excel. Unchanged, it is returned as it was opened. Pass
 * `{ password: null }` to save it unprotected. */
 serialize(options: Ole2SerializeOptions = {}): Uint8Array {
  const protection = this.#protection, { password, scheme } = options;
  // Protecting a document rebuilds its container, which leaves out what is not in use.
  if(options.clearUnused && !this.hasNoContainer && (password === null || (password === undefined && (!protection || (scheme === undefined && !this.#dirty)))))
   return clearUnusedSectors(this.serialize({ ...options, clearUnused: false }));
  if(password === null || (password === undefined && !protection)) {
   if(scheme !== undefined) throw new UnsupportedOle2EditError('encryption-scheme-needs-a-password');
   return new Uint8Array(this.#dirty ? this.#bytes : this.#untouched ?? this.#bytes);
  }
  if(this.kind === 'cfb' || this.kind === 'vsd' || this.kind === 'pub') throw new UnsupportedOle2EditError('password-protection-not-supported');
  if(password === undefined && scheme === undefined && !this.#dirty) return new Uint8Array(protection!.original);
  const same = scheme === undefined || scheme === protection?.parameters.scheme;
  return protectOfficeDocument(this.#bytes, password ?? protection!.password, same ? protection?.parameters : { scheme }, scheme === undefined);
 }
}
