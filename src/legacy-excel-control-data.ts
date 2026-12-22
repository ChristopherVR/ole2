/**
 * The `Ctls` stream: the data of every ActiveX control of the workbook, one after
 * the other, at the positions the `OBJ` records give (MS-XLS 2.1.7.2).
 *
 * @module legacy-excel-control-data
 */
import { pictureSource } from './legacy-excel-object-record.js';
import { ByteWriter, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';

/**
 * Write the controls stream again with the parts the objects of the workbook
 * use, `changed` ones with new data. Parts nothing refers to are left out.
 */
export function writeControls(editor: XlsWorkbookEditor, changed: ReadonlyMap<object, Uint8Array> = new Map()): void {
	const old = editor.storages.controls() ?? new Uint8Array();
	// Data that is missing already is no reason to keep an object that is removed.
	let complete = true;
	const parts: { record: XlsRec; source: { location: number; size: number }; part: Uint8Array }[] = [];
	let total = 0;
	const out = new ByteWriter();
	const limit = old.length * 4 + 0x1000000;
	for (const { records } of editor.stream.substreams)
		for (const record of records) {
			const source = record.op === 0x005d ? pictureSource(record.data) : undefined;
			if (source?.location === undefined || source.size === undefined) continue;
			const view = viewOf(record.data);
			const at = view.getUint32(source.location, true);
			const size = view.getUint32(source.size, true);
			const part = changed.get(record) ?? (at + size <= old.length ? old.subarray(at, at + size) : undefined);
			if (!part) {
				if (changed.size) refuse('control-data-is-missing');
				complete = false;
				break;
			}
			parts.push({ record, source: { location: source.location, size: source.size }, part });
			total += part.length;
			if (total > limit) refuse('control-data-is-missing');
		}
	if (!complete) return;
	for (const { record, source, part } of parts) {
		const data = new Uint8Array(record.data);
		viewOf(data).setUint32(source.location, out.length, true);
		viewOf(data).setUint32(source.size, part.length, true);
		record.data = data;
		out.bytes(part);
	}
	editor.storages.setControls(out.length ? out.done() : undefined);
}
