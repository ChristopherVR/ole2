/** Splits an enhanced metafile into its records and checks that header and sizes agree. */
export interface EmfRecord { readonly type: number; readonly view: DataView }

export function emfRecords(emf: Uint8Array): EmfRecord[] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength), records: EmfRecord[] = [];
	for (let at = 0; at < emf.length;) {
		const size = view.getUint32(at + 4, true);
		if (size < 8 || size % 4 || at + size > emf.length) throw new Error(`Record ${records.length} has the size ${size}`);
		records.push({ type: view.getUint32(at, true), view: new DataView(emf.buffer, emf.byteOffset + at, size) });
		at += size;
	}
	const header = records[0]!.view;
	if (header.getUint32(40, true) !== 0x464d4520 || header.getUint32(48, true) !== emf.length || header.getUint32(52, true) !== records.length || records.at(-1)!.type !== 14) throw new Error('The header does not describe the file');
	return records;
}

/** How often each kind of record occurs. */
export function emfCounts(emf: Uint8Array): Record<string, number> {
	const counts: Record<string, number> = {};
	for (const { type } of emfRecords(emf)) counts[type] = (counts[type] ?? 0) + 1;
	return counts;
}

/** The texts, in the order in which they are drawn. */
export function emfTexts(emf: Uint8Array): string[] {
	return emfRecords(emf).filter(({ type }) => type === 84).map(({ view }) =>
		String.fromCharCode(...Array.from({ length: view.getUint32(44, true) }, (_, i) => view.getUint16(view.getUint32(48, true) + i * 2, true)))).filter(Boolean);
}
