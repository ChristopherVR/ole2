/**
 * Workspaces of Excel 2, 3 and 4 (`.XLW`), which list the files that were open. They hold no
 * cells: Excel opens the files they name.
 *
 * @module legacy-excel-old-workspace
 */
import { decodeBookPath } from './legacy-excel-external-books.js';
import { biff5TextDecoder } from './legacy-excel-biff5-records.js';
import { OLD_KIND, oldBiffHeader, type OldVersion } from './legacy-excel-old-records.js';

export interface XlsWorkspaceFile {
	/** Relative to the folder of the workspace, unless it starts at a drive or a server. */
	path: string;
	kind: 'worksheet' | 'macro' | 'chart';
}

export interface XlsWorkspace {
	biffVersion: OldVersion;
	/** In the order of the workspace. */
	files: XlsWorkspaceFile[];
}

const KINDS: Readonly<Record<number, XlsWorkspaceFile['kind']>> = {
	[OLD_KIND.sheet]: 'worksheet',
	[OLD_KIND.macro]: 'macro',
	[OLD_KIND.chart]: 'chart',
};
const LINK = 0x0017;
const WINDOW = 0x0038;
const CODE_PAGE = 0x0042;
/** The header of a sheet: an Excel 4 workbook that holds its sheets. */
const SHEETHDR = 0x008f;

/**
 * The files that a workspace of Excel 2, 3 or 4 lists, or undefined for anything else, such as
 * an Excel 4 workbook with sheets, damaged bytes, and workspaces of later versions.
 */
export function readXlsWorkspace(input: ArrayBuffer | Uint8Array): XlsWorkspace | undefined {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const header = oldBiffHeader(bytes);
	if (header?.kind !== OLD_KIND.workspace) return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const paths: Uint8Array[] = [];
	const kinds = new Map<number, number>();
	let decoder = biff5TextDecoder(0);
	for (let at = 4 + view.getUint16(2, true); at + 4 <= bytes.length; ) {
		const [op, length] = [view.getUint16(at, true), view.getUint16(at + 2, true)];
		const data = bytes.subarray(at + 4, at + 4 + length);
		if (data.length < length || op === SHEETHDR) return undefined;
		if (op === 0x000a) {
			const files = paths.map((raw, index): XlsWorkspaceFile => {
				const text = decoder.decode(raw);
				return { path: decodeBookPath(text) ?? text, kind: KINDS[kinds.get(index) ?? OLD_KIND.sheet] ?? 'worksheet' };
			});
			return { biffVersion: header.version, files };
		}
		if (op === LINK && length > 1) paths.push(data.subarray(1, 1 + data[0]!));
		else if (op === WINDOW && length >= 4) kinds.set(view.getUint16(at + 4, true), view.getUint16(at + 6, true));
		else if (op === CODE_PAGE && length >= 2) decoder = biff5TextDecoder(view.getUint16(at + 4, true));
		at += 4 + length;
	}
	return undefined;
}
