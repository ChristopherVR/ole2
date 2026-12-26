/**
 * The storages next to the workbook stream: files of embedded objects, the data
 * of ActiveX controls and the macro project. Changes are collected during an
 * edit and written together with the workbook.
 *
 * @module legacy-excel-storages
 */
import { refuse } from './legacy-excel-stream-model.js';
import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from './ole2-tree-write.js';

const CONTROLS = 'Ctls';
const fold = (name: string): string => name.toLowerCase();

/** Name of the storage of an embedded object. */
export const objectStorageName = (location: number): string =>
	`MBD${location.toString(16).toUpperCase().padStart(8, '0')}`;

export class XlsStorages {
	readonly #input: Uint8Array;
	#nodes: CompoundFileNode[] | undefined;
	#changed = false;
	constructor(input: Uint8Array) {
		this.#input = input;
	}
	#list(): CompoundFileNode[] {
		if (!this.#nodes) {
			const { nodes, warnings } = listCompoundFile(this.#input);
			if (warnings.length) refuse('container-not-writable');
			this.#nodes = nodes;
		}
		return this.#nodes;
	}
	#within(name: string): CompoundFileNode[] {
		return this.#list().filter(({ path }) => fold(path[0]!) === fold(name));
	}
	has(name: string): boolean {
		return this.#within(name).length > 0;
	}
	/** A storage as a compound file of its own. */
	read(name: string): Uint8Array | undefined {
		const found = this.#within(name);
		const top = found.find(({ path }) => path.length === 1);
		if (!found.length || top?.data) return undefined;
		return buildCompoundFile(
			found.flatMap((node) => (node.path.length > 1 ? [{ ...node, path: node.path.slice(1) }] : [])),
			{ rootClsid: top?.clsid, rootStateBits: top?.stateBits },
		);
	}
	remove(name: string): void {
		const gone = new Set(this.#within(name));
		if (!gone.size) return;
		this.#nodes = this.#list().filter((node) => !gone.has(node));
		this.#changed = true;
	}
	/** Create or replace a storage from a compound file. */
	write(name: string, file: Uint8Array): void {
		const { nodes, options, warnings } = listCompoundFile(file);
		if (warnings.length) refuse('embedded-file-is-damaged');
		this.remove(name);
		this.#list().push(
			{ path: [name], clsid: options.rootClsid, stateBits: options.rootStateBits },
			...nodes.map((node) => ({ ...node, path: [name, ...node.path] })),
		);
		this.#changed = true;
	}
	/** Change a stream of the file itself, if it is there. */
	changeStream(name: string, change: (data: Uint8Array) => Uint8Array): void {
		const node = this.#list().find(({ path, data }) => path.length === 1 && fold(path[0]!) === fold(name) && data);
		if (!node) return;
		node.data = change(node.data!);
		this.#changed = true;
	}
	/** Number for the storage of a new object. */
	newObject(): number {
		return this.newNumber(objectStorageName);
	}
	/** The first number for which `nameOf` gives a storage that does not exist. */
	newNumber(nameOf: (number: number) => string): number {
		const used = new Set(this.#list().map(({ path }) => fold(path[0]!)));
		for (let number = 0x00010001; ; number++) if (!used.has(fold(nameOf(number)))) return number;
	}
	#controls(): CompoundFileNode | undefined {
		return this.#list().find(({ path, data }) => path.length === 1 && fold(path[0]!) === fold(CONTROLS) && data);
	}
	/** The stream with the data of the ActiveX controls. */
	controls(): Uint8Array | undefined {
		return this.#controls()?.data;
	}
	/** Replace that stream; nothing removes it. */
	setControls(data: Uint8Array | undefined): void {
		const node = this.#controls();
		if (!data) this.#nodes = this.#list().filter((item) => item !== node);
		else if (node) node.data = data;
		else this.#list().push({ path: [CONTROLS], data });
		this.#changed = true;
	}
	/** Copy the data of an ActiveX control in the controls stream; returns where the copy is. */
	copyControl(at: number, size: number): number {
		const node = this.#controls();
		if (!node?.data || at + size > node.data.length) return refuse('control-data-is-missing');
		const { length } = node.data;
		const data = new Uint8Array(length + size);
		data.set(node.data);
		data.set(node.data.subarray(at, at + size), length);
		node.data = data;
		this.#changed = true;
		return length;
	}
	/** Put the changed storages into the edited workbook file. */
	apply(bytes: Uint8Array): Uint8Array {
		if (!this.#changed) return bytes;
		const { nodes, options, warnings } = listCompoundFile(bytes);
		if (warnings.length) refuse('container-not-writable');
		const workbook = (path: readonly string[]): boolean => path.length === 1 && fold(path[0]!) === 'workbook';
		const own = nodes.find(({ path }) => workbook(path)) ?? refuse('container-not-writable');
		return buildCompoundFile(this.#list().map((node) => (workbook(node.path) ? { ...node, data: own.data } : node)), options);
	}
}
