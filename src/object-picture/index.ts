/**
 * Pictures that stand for embedded and linked files in a document: the cells or
 * the chart of a workbook, the picture an Office file carries of itself, or an
 * icon with a caption where the contents cannot be drawn.
 *
 * @module object-picture
 */

import { drawWorkbookChart, shownChart, drawGraphChart } from '../chart-picture/index.js';
import { readCompoundFileStream } from '../ole2-stream-edit.js';
import { listCompoundFile } from '../ole2-tree-write.js';
import { XlsDocument } from '../xls-document.js';
import { drawCells } from './cells.js';
import { drawIcon, type ObjectIcon, type PictureSize } from './icon.js';
import { storedThumbnail } from './thumbnail.js';

export type { ObjectIcon, PictureSize } from './icon.js';

export interface ObjectPictureSource {
	/** The embedded file. */
	data?: Uint8Array | undefined;
	/** The linked file, which is not opened. */
	path?: string | undefined;
	/** Name of a file that is embedded as a package. */
	fileName?: string | undefined;
	/** Class name of the application, for files that are not Office documents. */
	progId?: string | undefined;
	/** The workbook is shown as a chart. */
	chart?: boolean | undefined;
	/** Draw an icon, whatever the file holds. */
	icon?: boolean | undefined;
	/** Text below an icon; the name of the file or of its type when left out. */
	caption?: string | undefined;
}

const EXTENSIONS: readonly [ObjectIcon, RegExp][] = [
	['workbook', /\.(xl\w*|csv|ods)$/i],
	['document', /\.(do[ct]\w*|rtf|txt|pdf|odt|htm\w?|xml|md)$/i],
	['presentation', /\.(pp[ts]\w*|pot\w*|odp)$/i],
	['drawing', /\.(vsd\w*|pub|png|jpe?g|gif|bmp|emf|wmf|svg|tiff?)$/i],
];
const kindOfName = (name: string): ObjectIcon => EXTENSIONS.find(([, pattern]) => pattern.test(name))?.[0] ?? 'file';
const baseName = (path: string): string => path.split(/[\\/]/).filter(Boolean).at(-1) ?? path;
const TYPES: readonly { kind: ObjectIcon; name: string; stream?: string; part?: string }[] = [
	{ kind: 'workbook', name: 'Microsoft Excel 97-2003 Worksheet', stream: 'WORKBOOK' },
	{ kind: 'workbook', name: 'Microsoft Excel 5.0/95 Workbook', stream: 'BOOK' },
	{ kind: 'document', name: 'Microsoft Word 97-2003 Document', stream: 'WORDDOCUMENT' },
	{ kind: 'presentation', name: 'Microsoft PowerPoint 97-2003 Presentation', stream: 'POWERPOINT DOCUMENT' },
	{ kind: 'drawing', name: 'Microsoft Visio Drawing', stream: 'VISIODOCUMENT' },
	{ kind: 'workbook', name: 'Microsoft Excel Worksheet', part: 'xl/workbook' },
	{ kind: 'document', name: 'Microsoft Word Document', part: 'word/document' },
	{ kind: 'presentation', name: 'Microsoft PowerPoint Presentation', part: 'ppt/presentation' },
];

function hasText(bytes: Uint8Array, value: string): boolean {
	const codes = Array.from(value, (letter) => letter.charCodeAt(0));
	for (let at = bytes.indexOf(codes[0]!); at >= 0; at = bytes.indexOf(codes[0]!, at + 1)) if (codes.every((code, i) => bytes[at + i] === code)) return true;
	return false;
}
function typeOf(data: Uint8Array): (typeof TYPES)[number] | undefined {
	if (data[0] === 0x50 && data[1] === 0x4b) return TYPES.find(({ part }) => part && hasText(data, part));
	if (data[0] !== 0xd0 || data[1] !== 0xcf) return undefined;
	const names = new Set(listCompoundFile(data).nodes.flatMap(({ path }) => (path.length === 1 ? [path[0]!.toUpperCase()] : [])));
	return TYPES.find(({ stream }) => stream && names.has(stream));
}
/** First bytes of a Microsoft Graph chart stream: the version its `BOF` states differs from Excel's. */
const isGraph = (data: Uint8Array): boolean => {
	const stream = readCompoundFileStream(data, ['Workbook']);
	return stream !== undefined && stream.length > 6 && stream[4] === 0x80 && stream[5] === 0x06;
};

function drawContents(data: Uint8Array, kind: ObjectIcon, chart: boolean, shape: PictureSize | undefined): Uint8Array | undefined {
	const size = shape ?? { width: 360, height: 216 };
	if (kind !== 'workbook') return storedThumbnail(data);
	if (data[0] !== 0xd0) return storedThumbnail(data);
	if (isGraph(data)) return drawGraphChart(readCompoundFileStream(data, ['Workbook'])!, size);
	const workbook = new XlsDocument(data);
	const active = workbook.sheets[workbook.workbook.activeSheet] ?? workbook.sheets[0];
	if (chart || active?.kind === 'chart') {
		const shown = shownChart(workbook);
		return shown && drawWorkbookChart(workbook, size, shown.chart);
	}
	return active && drawCells(workbook, active, shape);
}

/**
 * Picture of an embedded or linked file, as an enhanced metafile (EMF) or in
 * the format of the picture the file itself carries. `shape` is the size at
 * which it is shown, if that is known: a chart is laid out for it, an icon gets
 * its proportions.
 */
export function drawObjectPicture(source: ObjectPictureSource, shape?: PictureSize): Uint8Array {
	const { data, path, fileName, progId, chart = false, icon = false, caption } = source;
	const name = path ?? fileName;
	if (name !== undefined || !data) return drawIcon(kindOfName(name ?? ''), caption ?? baseName(name ?? ''), path !== undefined, shape);
	let kind: ObjectIcon = 'file';
	let label = progId ?? 'Embedded file';
	try {
		const type = typeOf(data);
		if (type) ({ kind, name: label } = type);
		if (chart || (type?.stream === 'WORKBOOK' && isGraph(data))) [kind, label] = [chart ? 'chart' : 'workbook', chart ? 'Microsoft Excel Chart' : 'Microsoft Graph Chart'];
		const drawn = icon ? undefined : drawContents(data, chart ? 'workbook' : kind, chart, shape);
		if (drawn) return drawn;
	} catch {
		// A file this package cannot read, such as an encrypted one, is still embedded.
	}
	return drawIcon(kind, caption ?? label, false, shape);
}
