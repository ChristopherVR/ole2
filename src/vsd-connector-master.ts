/** The master behind routed connectors, for drawings in which nobody has drawn one yet.
 *
 * Visio finds it by its id, and its own copy says how a connector places its ends, its text and the
 * handle that moves the text. The cells and formulas here are what Visio 16 stores for them. */
import { vsdChunkData } from './vsd-cells.js';
import { readVsdChunks } from './vsd-chunks.js';
import { setVsdFormula, type VsdFormulaResult } from './vsd-cell-edit.js';
import { encodeVsdNameEntries, VsdEdit } from './vsd-edit.js';
import { vsdIcon } from './vsd-icon.js';
import { addVsdLayer, setVsdShapeLayers } from './vsd-layers.js';
import { addVsdMaster, VSD_BUILT_IN_MASTER_SETTINGS, editVsdMaster, setVsdMasterText } from './vsd-masters.js';
import { f64, joinBytes, u32, vsdChunk, vsdFormula, vsdFormulaCode as code, vsdList } from './vsd-records.js';
import { newVsdRecord } from './vsd-shape-edit.js';
import { insertVsdParts, VsdPageChunks, withVsdShapeList } from './vsd-structure.js';
import { addVsdStyle, readVsdStyles } from './vsd-styles.js';
import { VsdFormats } from './vsd-format.js';
import { readVsdDrawing, VsdError, type VsdDrawingData } from './vsd-reader.js';

/** {F7290A45-E3AD-11D2-AE4F-006008C9F5A9}, which every dynamic connector master has. */
const CONNECTOR_ID = Uint8Array.from([
	0x45, 0x0a, 0x29, 0xf7, 0xad, 0xe3, 0xd2, 0x11, 0xae, 0x4f, 0, 0x60, 0x08, 0xc9, 0xf5, 0xa9,
]);
/** Number by which Visio 16 finds the master that its connector tool made, and uses it again. */
const CONNECTOR_SERIAL = 0x2a9108;
export const VSD_CONNECTOR_NAME = 'Dynamic connector';
const STYLE_NAME = 'Connector';
const HANDLE = 'TextPosition';
const PROMPT = 'Connects two shapes and finds its own way between them.';
const NORMAL_STYLE = 3;
const NONE = 0xffffffff;
const INCH = 0x40;
const POINT = 0x32;
const POINT_SIZE = 0x30;
const CHARACTER_FLAG = 79;
/** Place of white in the colour table, counted from 1. */
const WHITE = 2;
const WHITE_ICON = 15;

/** Cells of the locks that keep a theme from changing a shape; none of them is on. */
const THEME_LOCKS = [20, 21, 22, 23, 24];
const LAYER_NAME = 'Connector';

const inches = (...values: readonly number[]): Uint8Array =>
	joinBytes(values.flatMap((value) => [Uint8Array.of(INCH), f64(value)]));
const theme = (name: string): Uint8Array => joinBytes([code.text(name), Uint8Array.of(0x7a, 0xdb, 0, 0, 0x40)]);
const zeros = (length: number): Uint8Array => new Uint8Array(length);
const tail = (...mask: readonly number[]): Uint8Array => Uint8Array.of(1, ...mask);
const turn = joinBytes([Uint8Array.of(0x50), f64(0)]);

/** Every value is a constant at first; the formulas follow once their cells exist. */
function shapeParts(handle: number): Uint8Array[] {
	const locks = zeros(20);
	locks[1] = 1;
	locks[14] = 1;
	const settings = zeros(40);
	settings.set([8, 2, 2, 0, 0, 0, 2]);
	settings.set([0xfc, 0xff, 0xff, 0xff, 2, 0, 9, 4, 0xfc, 0xff, 0xff, 0xff], 12);
	settings.set(f64(1), 24);
	const layout = zeros(31);
	layout[14] = 1;
	const records: [number, Uint8Array][] = [
		[0x9b, joinBytes([inches(1.5, 1.5, 1, -1, 0.5, -0.5), turn, zeros(3), tail(0xff, 3)])],
		[0x9d, joinBytes([inches(1, 2, 2, 1), tail(15)])],
		[0x9c, joinBytes([inches(0, -1, 5 / 9, 11 / 45, 5 / 18, 11 / 90), turn, zeros(3), tail(0x7f, 0)])],
		[0xa0, joinBytes([locks, tail(0x2f, 0x4d, 0x0c), ...THEME_LOCKS.map((cell) => vsdFormula(cell, code.whole(0)))])],
		[0xa4, joinBytes([settings, tail(0x08, 0x23, 0x04, 0)])],
		[0xbf, joinBytes([layout, tail(0, 0, 0x20, 0, 0, 0)])],
		[0x84, zeros(17)],
	];
	const point = (type: number, id: number, x: number, y: number): Uint8Array =>
		newVsdRecord(type, id, joinBytes([inches(x, y), tail(3)]));
	// The handle's record has the marker of a list item.
	const control = newVsdRecord(
		0xaa,
		1,
		joinBytes([
			inches(0, -1, 0, -1),
			Uint8Array.of(5, 0, 0, 0),
			u32(0xfffffffd),
			tail(0xff, 0),
			vsdFormula(8, code.text('Reposition Text')),
		]),
	);
	control[18] = 0x50;
	const list = joinBytes([
		vsdList(0x70, 2, 2, [], 2),
		vsdChunk(0xc9, 0, 3, encodeVsdNameEntries([{ name: handle, universal: handle, owner: 1, flag: 0x11 }])),
		control,
	]);
	return [
		vsdList(0x68, 0, 2, records.map((_, i) => i)),
		...records.map(([type, data], i) => newVsdRecord(type, i, data)),
		vsdList(0x6c, 1, 2, [0, 1, 2, 3], 4, 0x51),
		newVsdRecord(0x89, 0, Uint8Array.of(1, 1, 0x2f)),
		point(0x8a, 1, 0, 0),
		point(0x8b, 2, 0, -1),
		point(0x8b, 3, 1, -1),
		list,
	];
}

const FORMULAS: readonly (readonly [cell: string, formula: string, result?: VsdFormulaResult])[] = [
	['Width', 'GUARD(EndX-BeginX)'],
	['Height', 'GUARD(EndY-BeginY)'],
	['PinX', 'GUARD((BeginX+EndX)/2)'],
	['PinY', 'GUARD((BeginY+EndY)/2)'],
	['LocPinX', 'GUARD(Width*0.5)'],
	['LocPinY', 'GUARD(Height*0.5)'],
	['Angle', 'GUARD(0 deg)'],
	['FlipX', 'GUARD(FALSE)'],
	['FlipY', 'GUARD(FALSE)'],
	['TxtWidth', 'MAX(TEXTWIDTH(TheText),5*Char.Size)', 5 / 9],
	['TxtHeight', 'TEXTHEIGHT(TheText,TxtWidth)', 11 / 45],
	['TxtLocPinX', 'TxtWidth*0.5'],
	['TxtLocPinY', 'TxtHeight*0.5'],
	['Controls.TextPosition.XDyn', 'Controls.TextPosition'],
	['Controls.TextPosition.YDyn', 'Controls.TextPosition.Y'],
	['Controls.TextPosition.XCon', 'IF(OR(STRSAME(SHAPETEXT(TheText),""),HideText),5,0)'],
	['TxtPinX', 'SETATREF(Controls.TextPosition)', 0],
	['TxtPinY', 'SETATREF(Controls.TextPosition.Y)', -1],
	// Page of Visio's help about connectors.
	['HelpTopic', '"Vis_SE.chm!#20000"'],
];

/** Values of the first style, on which all others rest, without its formulas. */
function defaultCharacters(drawing: VsdDrawingData): Uint8Array {
	const block = drawing.blocks.find((item) => item.type === 0x1a);
	const chunk = block && readVsdChunks(block.bytes).find((item) => item.type === 0x94);
	const data = chunk && vsdChunkData(block.bytes, chunk);
	if (!data || data.length < CHARACTER_FLAG + 9) throw new VsdError('unsupported-style-layout');
	return new Uint8Array(data.subarray(0, CHARACTER_FLAG + 9));
}

function connectorStyle(input: Uint8Array): { bytes: Uint8Array; id: number } {
	const drawing = readVsdDrawing(input);
	const styles = readVsdStyles(drawing, new VsdFormats(drawing));
	const known = styles.find(({ name }) => name?.toLowerCase() === STYLE_NAME.toLowerCase());
	if (known) return { bytes: input, id: known.id };
	const base = styles.some(({ id }) => id === NORMAL_STYLE) ? NORMAL_STYLE : 0;
	// Small text with narrow margins on the page's background colour.
	const margin = joinBytes([Uint8Array.of(POINT), f64(4 / 72)]);
	const block = joinBytes([
		margin,
		margin,
		margin,
		margin,
		Uint8Array.of(1, WHITE, 0xff, 0xff, 0xff, 0, 0x3f),
		f64(0.5),
		Uint8Array.of(0x20),
		f64(NONE),
		zeros(27),
		tail(0, 0, 0, 0),
		vsdFormula(5, theme('BackgroundColor'), code.whole(1), code.add, code.call(0xe3)),
	]);
	// The ends of the line follow the theme.
	const line = joinBytes([
		Uint8Array.of(POINT_SIZE),
		f64(0.75 / 72),
		zeros(5),
		Uint8Array.of(1),
		inches(0),
		Uint8Array.of(2, 0, 0, 0, 2, 0, 1),
		zeros(4),
		vsdFormula(5, theme('ConnectorBegin')),
		vsdFormula(6, theme('ConnectorEnd')),
		vsdFormula(8, theme('ConnectorBeginSize')),
		vsdFormula(4, theme('ConnectorEndSize')),
	]);
	const characters = defaultCharacters(drawing);
	characters[17] = POINT_SIZE;
	characters.set(f64(8 / 72), 18);
	characters.set(tail(0x80, 0, 0, 0, 0, 0, 0, 0), CHARACTER_FLAG);
	return addVsdStyle(
		input,
		STYLE_NAME,
		{ line: base, fill: base, text: base },
		{ records: [[0x87, block], [0x85, line]], characters },
	);
}

/** Two boxes with a line between them that bends twice. */
function icon(): Uint8Array {
	const boxes = [[2, 19], [21, 4]] as const;
	return vsdIcon((x, y) => {
		for (const [left, top] of boxes) {
			const [dx, dy] = [x - left, y - top];
			if (dx < 0 || dy < 0 || dx > 8 || dy > 8) continue;
			return dx % 8 && dy % 8 ? WHITE_ICON : 0;
		}
		const line = (y === 23 && x > 10 && x <= 16) || (y === 8 && x >= 16 && x < 21) || (x === 16 && y > 8 && y < 23);
		return line ? 0 : undefined;
	});
}

/** Add the master `Dynamic connector` to a drawing without one. */
export function addVsdConnectorMaster(input: Uint8Array): { bytes: Uint8Array; id: number } {
	const style = connectorStyle(input);
	const { bytes, id } = addVsdMaster(style.bytes, VSD_CONNECTOR_NAME, { width: 3, height: 3 }, CONNECTOR_ID, VSD_BUILT_IN_MASTER_SETTINGS, icon(), CONNECTOR_SERIAL);
	const next = editVsdMaster(bytes, id, (current, pageId) => {
		const edit = new VsdEdit(withVsdShapeList(current, pageId));
		const chunks = new VsdPageChunks(edit.page(pageId));
		const handle = edit.addString(HANDLE);
		edit.markUsed(pageId, 0, handle);
		const shape = insertVsdParts(edit, chunks, shapeParts(handle), [1], 4, style.id);
		const placed = setVsdShapeLayers(addVsdLayer(shape.bytes, pageId, LAYER_NAME).bytes, pageId, shape.id, [0]);
		return FORMULAS.reduce(
			(output, [cell, formula, result]) =>
				setVsdFormula(output, pageId, shape.id, cell, formula, result),
			placed,
		);
	});
	return { bytes: setVsdMasterText(next, id, 'prompt', PROMPT), id };
}
