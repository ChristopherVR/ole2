/**
 * Settings of a 3-D view that Excel 2007 and later keep in a `CrtMlFrt` record
 * after the view: whether the height follows the plot area, and whether lying
 * bars are seen in perspective. Those programs ignore the flags of the old
 * record that stand for the same.
 *
 * @module legacy-excel-chart-view-extension
 */
import { CH, node, type ChartNode } from './legacy-excel-chart-records.js';
import { ByteWriter, viewOf } from './legacy-excel-stream-model.js';

/** Tags of [MS-XLS] 2.5.332: the 3-D view, `XmlTkHeightPercent` and `XmlTkRAngAxOffFrt`. */
const TAG = { view: 0x37, height: 0x65, rightAnglesOff: 0x50 };
/** Bytes of the tokens by their type: a flag, a number and an integer. */
const SIZES: Readonly<Record<number, number>> = { 2: 2, 3: 12, 4: 4, 7: 2 };

export interface ViewExtension {
	/** Height in percent of the width when Excel chose it by itself. */
	automaticHeight?: number;
	rightAnglesOff?: boolean;
}

export const isViewExtension = ({ rec: { op, data } }: ChartNode): boolean =>
	op === CH.extension && data.length > 20 && viewOf(data).getUint16(18, true) === TAG.view;

export function readViewExtension(list: readonly ChartNode[] | undefined): ViewExtension {
	const out: ViewExtension = {};
	const data = list?.find(isViewExtension)?.rec.data;
	if (!data) return out;
	const view = viewOf(data);
	for (let at = 20; at + 6 <= data.length; ) {
		const [type, tag] = [data[at]!, view.getUint16(at + 2, true)];
		const size = SIZES[type];
		if (size === undefined || at + 4 + size > data.length) break;
		if (type === 2 && tag === TAG.rightAnglesOff) out.rightAnglesOff = data[at + 4] === 1;
		if (type === 3 && tag === TAG.height) out.automaticHeight = view.getFloat64(at + 8, true);
		at += 4 + size;
	}
	return out;
}

/** Replace the record in the formats of a chart group; without settings it goes. */
export function putViewExtension(list: ChartNode[], { automaticHeight, rightAnglesOff }: ViewExtension): void {
	for (let at = list.length - 1; at >= 0; at--) if (isViewExtension(list[at]!)) list.splice(at, 1);
	const tokens = new ByteWriter().u8(0).u8(0).u16(TAG.view);
	if (rightAnglesOff !== undefined) tokens.u8(2).u8(0).u16(TAG.rightAnglesOff).u8(rightAnglesOff ? 1 : 0).u8(0);
	if (automaticHeight !== undefined) tokens.u8(3).u8(0).u16(TAG.height).u32(0).f64(automaticHeight);
	const chain = tokens.done();
	if (chain.length === 4) return;
	const record = node(CH.extension, new ByteWriter().u16(CH.extension).bytes(new Uint8Array(10)).u32(chain.length).bytes(chain).u32(0));
	const last = list.at(-1);
	list.splice(last?.rec.op === CH.endBlock ? list.length - 1 : list.length, 0, record);
}
