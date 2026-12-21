/**
 * Date, slide number and footer settings of a slide ([MS-PPT] 2.4.15).
 *
 * @module ppt/edit/header-footer
 */

import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { newShapeId } from './drawing-ids.js';
import { LIST_MASTERS, listEntries } from './outline.js';
import { atom, childOf, cloneNode, container, patched, viewOf, walk, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { removeMirror } from './shape-props.js';
import { deleteShape } from './shape-structure.js';
import { fspOf, FSP, patriarchOf, setShapeFlags, shapeIdOf, shapesOf, type FoundShape } from './shape-tree.js';
import { masterIdOf } from './slide-structure.js';
import { locateText } from './text-access.js';
import { refuse } from './text-body.js';

const FLAG = { date: 1, today: 2, fixed: 4, slideNumber: 8, header: 16, footer: 32 } as const;
const USER_DATE = 0;
const FOOTER = 2;
/**
 * Newer versions keep these items as text boxes on the slide, marked with the
 * placeholder they stand for ([MS-PPT] 2.11.16).
 */
const RT_HF_PLACEHOLDER = 0x0420;
const TEXT_BOX = 202;
const ITEMS = {
	date: { placeholder: 7, field: 0x0ff8, flags: FLAG.date | FLAG.today | FLAG.fixed },
	slideNumber: { placeholder: 8, field: RT.SlideNumberMCAtom, flags: FLAG.slideNumber },
	footer: { placeholder: 9, field: 0x0ffa, flags: FLAG.footer },
} as const;
type Item = keyof typeof ITEMS;

export interface PptHeaderFooter {
	readonly slideNumber: boolean;
	/** Footer text; undefined when the footer is off. */
	readonly footer?: string;
	/** A fixed text, or the current date in one of PowerPoint's formats (0 to 13). */
	readonly date?: { readonly text: string } | { readonly format: number };
}
export interface PptHeaderFooterChange {
	readonly slideNumber?: boolean;
	/** `null` turns the footer off. */
	readonly footer?: string | null;
	readonly date?: PptHeaderFooter['date'] | null;
}

const find = (sheet: PptNode): PptNode | undefined => childOf(sheet, RT.HeadersFooters);
const labelOf = (node: PptNode | undefined, instance: number): string | undefined => {
	const data = node && childOf(node, RT.CString, instance)?.data;
	if (!data) return undefined;
	const view = viewOf(data);
	return Array.from({ length: data.length >> 1 }, (_, i) => String.fromCharCode(view.getUint16(i * 2, true))).join('');
};
const itemShape = (sheet: PptNode, item: Item): FoundShape | undefined =>
	[...shapesOf(sheet)].find(({ shape }) => {
		const client = childOf(shape, OA.ClientData);
		return client && childOf(client, RT_HF_PLACEHOLDER)?.data?.[0] === ITEMS[item].placeholder;
	});
export function readHeaderFooter(session: EditSession, sheetId: number): PptHeaderFooter {
	const sheet = session.read(sheetId);
	const own = readSettings(sheet);
	const bodyOf = (item: Item) => {
		const found = itemShape(sheet, item);
		return found && locateText(session, { slideId: 0, persistId: sheetId, shapeId: shapeIdOf(found.shape) }, false).body;
	};
	const footer = bodyOf('footer');
	const date = bodyOf('date');
	const format = date?.fields().find((field) => field.kind === 'date')?.format;
	return Object.freeze({
		...own,
		...(bodyOf('slideNumber') ? { slideNumber: true } : {}),
		...(footer ? { footer: footer.text } : {}),
		...(date ? { date: Object.freeze(format === undefined ? { text: date.text } : { format }) } : {}),
	});
}
function readSettings(sheet: PptNode): PptHeaderFooter {
	const node = find(sheet);
	const data = node && childOf(node, RT.HeadersFootersAtom)?.data;
	const flags = data && data.length >= 4 ? viewOf(data).getUint16(2, true) : 0;
	const format = data && data.length >= 4 ? viewOf(data).getInt16(0, true) : 0;
	const date = !(flags & FLAG.date)
		? undefined
		: flags & FLAG.fixed
			? { text: labelOf(node, USER_DATE) ?? '' }
			: { format };
	return Object.freeze({
		slideNumber: (flags & FLAG.slideNumber) !== 0,
		...(flags & FLAG.footer ? { footer: labelOf(node, FOOTER) ?? '' } : {}),
		...(date ? { date: Object.freeze(date) } : {}),
	});
}
function checkChange(change: PptHeaderFooterChange): PptHeaderFooterChange {
	const { slideNumber, footer, date } = change;
	const text = (value: unknown, what: string): void => {
		if (typeof value !== 'string' || value.length > 255 || /[\0-\x1f]/.test(value))
			refuse(`${what} must be a string of at most 255 characters without control characters`);
	};
	if (slideNumber !== undefined && typeof slideNumber !== 'boolean') refuse('Slide number must be true or false');
	if (footer !== undefined && footer !== null) text(footer, 'Footer');
	if (date !== undefined && date !== null) {
		if ('text' in date) text(date.text, 'Date');
		else if (!Number.isInteger(date.format) || date.format < 0 || date.format > 13) refuse('Date format must be 0 to 13');
	}
	return { slideNumber, footer, date } as PptHeaderFooterChange;
}
export function writeHeaderFooter(session: EditSession, sheetId: number, requested: PptHeaderFooterChange): void {
	const change = checkChange(requested);
	const sheet = session.edit(sheetId, 'Slide');
	const settings: Partial<Record<Item, PptHeaderFooterChange>> = {};
	for (const item of Object.keys(ITEMS) as Item[]) {
		const value = change[item];
		if (value === undefined) continue;
		const found = itemShape(sheet, item);
		if (value === null || value === false) {
			if (found) deleteShape(session, sheetId, shapeIdOf(found.shape));
			settings[item] = { [item]: value };
			continue;
		}
		const master = masterOf(session, sheet);
		// The master draws an item whose placeholder holds the matching field.
		if (!found && master && [...walk(master)].some(({ node }) => node.type === ITEMS[item].field)) {
			settings[item] = { [item]: value };
			continue;
		}
		const shapeId = found ? shapeIdOf(found.shape) : addItem(session, sheetId, master, item);
		if (found) session.releaseMirrors(found, 'Shape has an OOXML metroBlob mirror');
		const { body } = locateText(session, { slideId: 0, persistId: sheetId, shapeId }, true);
		const text = typeof value === 'string' ? value : typeof value === 'object' && 'text' in value ? value.text : '';
		body.replace(0, body.text.length, text, { removeAnchors: true });
		if (item === 'slideNumber') body.insertField(0, { kind: 'slideNumber' });
		if (typeof value === 'object' && 'format' in value) body.insertField(0, { kind: 'date', format: value.format });
		body.commit();
	}
	if (Object.keys(settings).length) writeSettings(sheet, Object.assign({}, ...Object.values(settings)) as PptHeaderFooterChange);
}
function masterOf(session: EditSession, sheet: PptNode): PptNode | undefined {
	const id = masterIdOf(sheet);
	const entry = listEntries(session.document, LIST_MASTERS).find((item) => item.id === id);
	return entry && session.read(entry.persistId);
}
/** Copy the master's placeholder onto the slide the way PowerPoint stores it. */
function addItem(session: EditSession, sheetId: number, master: PptNode | undefined, item: Item): number {
	const sheet = session.edit(sheetId);
	const source = master && [...shapesOf(master)].find(({ shape }) => {
		const client = childOf(shape, OA.ClientData);
		return client && childOf(client, RT.OEPlaceholderAtom)?.data?.[4] === ITEMS[item].placeholder;
	});
	if (!source || source.groups.length || !childOf(source.shape, OA.ClientTextbox)) refuse(`The slide's master has no ${item === 'slideNumber' ? 'slide number' : item} placeholder`);
	const shape = cloneNode(source.shape);
	const id = newShapeId(session.editDocument(), sheet);
	const fsp = fspOf(shape);
	fsp.instance = TEXT_BOX;
	patched(fsp, (view) => view.setUint32(0, id, true));
	setShapeFlags(shape, FSP.hasAnchor | FSP.hasType);
	removeMirror(shape);
	const client = shape.children!.findIndex((node) => node.type === OA.ClientData);
	shape.children![client] = container(OA.ClientData, [atom(RT_HF_PLACEHOLDER, Uint8Array.of(ITEMS[item].placeholder))]);
	const header = childOf(childOf(shape, OA.ClientTextbox)!, RT.TextHeaderAtom);
	if (header) header.data = Uint8Array.of(4, 0, 0, 0);
	patriarchOf(sheet).children!.push(shape);
	return id;
}

function writeSettings(sheet: PptNode, { slideNumber, footer, date }: PptHeaderFooterChange): void {
	const node = find(sheet);
	const old = node && childOf(node, RT.HeadersFootersAtom)?.data;
	let flags = old && old.length >= 4 ? viewOf(old).getUint16(2, true) : 0;
	let format = old && old.length >= 4 ? viewOf(old).getInt16(0, true) : 0;
	if (!node && !slideNumber && !footer && !date) return;
	const labels = new Map([USER_DATE, 1, FOOTER].map((instance) => [instance, labelOf(node, instance)]));
	const set = (bits: number, on: boolean): void => {
		flags = on ? flags | bits : flags & ~bits;
	};
	if (slideNumber !== undefined) set(FLAG.slideNumber, slideNumber);
	if (footer !== undefined) {
		set(FLAG.footer, footer !== null);
		labels.set(FOOTER, footer ?? undefined);
	}
	if (date !== undefined) {
		set(ITEMS.date.flags, false);
		if (date !== null) set(FLAG.date | ('text' in date ? FLAG.fixed : FLAG.today), true);
		labels.set(USER_DATE, date !== null && 'text' in date ? date.text : undefined);
		if (date !== null && 'format' in date) format = date.format;
	}
	const next = container(RT.HeadersFooters, [
		atom(RT.HeadersFootersAtom, new ByteWriter().i16(format).u16(flags).toBytes()),
		...[...labels].flatMap(([instance, value]) =>
			value === undefined ? [] : [atom(RT.CString, new ByteWriter().utf16(value).toBytes(), instance)],
		),
	]);
	const records = sheet.children!;
	if (node) records[records.indexOf(node)] = next;
	else {
		const before = [RT.SlideAtom, 0x03f9] as number[];
		let at = 0;
		while (at < records.length && before.includes(records[at]!.type)) at++;
		records.splice(at, 0, next);
	}
}
