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
	/**
	 * Resolution of the screen, from 48 to 960; 96 when left out. Excel lays out charts that Excel 2007 or later
	 * never saved in its pixels. As `screenDpi` of a workbook.
	 */
	dpi?: number | undefined;
}

const EXTENSIONS: readonly [ObjectIcon, RegExp][] = [
	['workbook', /\.(xl[abmst]\w?|xlsb|xlw|csv|tsv|ods|fods|numbers|slk|dif|wk[1-4s])$/i],
	['document', /\.(do[ct][xm]?|rtf|odt|ott|fodt|wp[ds]|pages|wri)$/i],
	['presentation', /\.(pp[tsa][xm]?|pot[xm]?|odp|fodp|key)$/i],
	['drawing', /\.(vs[dst][xm]?|vdx|pub|odg|svgz?|emf|wmf|dwg|dxf|ai|eps|cdr)$/i],
	['pdf', /\.(pdf|xps|oxps)$/i],
	['text', /\.(txt|text|log|md|markdown|ini|cfg|conf|tex|srt)$/i],
	['image', /\.(png|jpe?g|jfif|gif|bmp|dib|tiff?|webp|hei[cf]|avif|ico|psd|tga|pcx|raw)$/i],
	['archive', /\.(zip|rar|7z|tar|gz|tgz|bz2|xz|zst|cab|iso|jar)$/i],
	['audio', /\.(mp3|wav|wma|m4a|aac|flac|og[ga]|opus|midi?|aiff?)$/i],
	['video', /\.(mp4|m4v|avi|mov|wmv|mkv|webm|mpe?g|flv|3gp)$/i],
	['web', /\.(html?|xhtml|mht(ml)?|url|webloc)$/i],
	['mail', /\.(eml|msg|oft|mbox|ics|vcf)$/i],
	['code', /\.(xml|json|ya?ml|js|mjs|cjs|jsx|tsx?|css|py|java|c|cc|cpp|h|hpp|cs|vb|vbs|bas|go|rs|rb|php|sh|ps1|sql|r|swift|kt|lua|pl)$/i],
	['database', /\.(mdb|accdb|db|sqlite3?|dbf|odb)$/i],
	['program', /\.(exe|com|msi|bat|cmd|dll|scr|app|apk)$/i],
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

function drawContents(data: Uint8Array, kind: ObjectIcon, chart: boolean, shape: PictureSize | undefined, dpi: number): Uint8Array | undefined {
	const size = shape ?? { width: 360, height: 216 };
	if (kind !== 'workbook') return storedThumbnail(data);
	if (data[0] !== 0xd0) return storedThumbnail(data);
	if (isGraph(data)) return drawGraphChart(readCompoundFileStream(data, ['Workbook'])!, size);
	const workbook = new XlsDocument(data);
	workbook.screenDpi = dpi;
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
	const { data, path, fileName, progId, chart = false, icon = false, caption, dpi = 96 } = source;
	if (!(dpi >= 48 && dpi <= 960)) throw new RangeError('dpi');
	const name = path ?? fileName;
	if (name !== undefined || !data) return drawIcon(kindOfName(name ?? ''), caption ?? baseName(name ?? ''), path !== undefined, shape);
	let kind: ObjectIcon = 'file';
	let label = progId ?? 'Embedded file';
	try {
		const type = typeOf(data);
		if (type) ({ kind, name: label } = type);
		if (chart || (type?.stream === 'WORKBOOK' && isGraph(data))) [kind, label] = [chart ? 'chart' : 'workbook', chart ? 'Microsoft Excel Chart' : 'Microsoft Graph Chart'];
		const drawn = icon ? undefined : drawContents(data, chart ? 'workbook' : kind, chart, shape, dpi);
		if (drawn) return drawn;
	} catch {
		// A file this package cannot read, such as an encrypted one, is still embedded.
	}
	return drawIcon(kind, caption ?? label, false, shape);
}
