/**
 * Bars for web navigation: a set names the pages and addresses, and every bar of
 * it on a page is a group with one button for each. The buttons are drawn as
 * Publisher draws them, so it shows and changes them like its own.
 *
 * @module pub/navigation-bars
 */

import { setProps } from '../ppt/edit/shape-props.js';
import { objectType, PO, type PubObject } from './contents.js';
import { readDesignObject, setDesignObject, setDesignPart } from './design-objects.js';
import { entryOf, group, nextHandle, putObjects, setFields } from './edit-shapes.js';
import { childrenOf, fieldOf, FT, longField, numberOf, structField, textField, textOf, trueField, withField, type PubField } from './fields.js';
import type { PubFillChange, PubPage, PubRect, PubShape } from './model.js';
import { BAR_DESIGNS, BUTTON, type BarColor, type BarRow } from './navigation-designs.js';
import { refusePub } from './refusal.js';
import { DOC, type PubSession } from './session.js';
import { BAR_LINK, BAR_SET, SHAPE } from './shape-fields.js';
import { setShapeLink } from './shape-link.js';
import { setTertiary } from './shape-look.js';

const WIZARD = 24;
/** Field of the wizard object of a bar: the set it belongs to. */
const WIZARD_SET = 9;
const OPTION = { base: 0, shown: 66, style: 67, design: 68 } as const;
/** Tags of the button parts: a mark, a line, the button, the area to click, the text. The button of the shown page has its own. */
const TAG = { ground: 1, shown: 1680, link: 1683, text: 1684, bar: 1685, selected: 1686, selectedText: 1689 } as const;
/** Every button counts on by this number, and every design by 16. */
const BUTTON_STEP = 480;
const DESIGN_STEP = 16;
const MAX_LINKS = 100;
const ALIGNMENTS = ['left', 'center', 'right'] as const;
const STYLES = ['small', 'large', 'text'] as const;
const FIRST_SET = 100;
const IN_ROW = 4;
const NAMES = { count: 1, list: 2, shape: 1, name: 2 } as const;

export interface PubNavigationLink {
	readonly text: string;
	/** An address, or the page that the button leads to. */
	readonly url?: string;
	readonly pageId?: number;
}
/** What all bars of one name share. */
export interface PubNavigationSet {
	/** Name of the set. */
	readonly name: string;
	readonly links: readonly PubNavigationLink[];
	/** Number of the design in Publisher, 1 to 26. */
	readonly design?: number;
	/** Small or large buttons, or only their texts. */
	readonly buttons?: (typeof STYLES)[number];
	/** Buttons beside each other instead of below. */
	readonly horizontal?: boolean;
	/** Buttons in a row of a horizontal bar, 4 if left out. */
	readonly buttonsInRow?: number;
	/** Place of the buttons in a row that is not full. */
	readonly alignment?: (typeof ALIGNMENTS)[number];
}
/** The place of a bar. To show a bar that the publication already has on another page, give its name without links. */
export interface PubNavigationBarOptions extends Omit<PubNavigationSet, 'links'> {
	readonly links?: readonly PubNavigationLink[];
	readonly x: number;
	readonly y: number;
	/** Width of the bar; 126 points for each button in a row if left out. */
	readonly width?: number;
}

interface Ink {
	readonly rgb: string;
	readonly scheme?: number;
	/** The change of a scheme colour, as the drawing format has it. */
	readonly mixed?: number;
}
function inkOf(session: PubSession, color: BarColor): Ink {
	if (typeof color === 'string') return { rgb: color };
	const [scheme, part] = typeof color === 'number' ? [color, 0] : color;
	const rgb = session.scheme[scheme] ?? '000000';
	if (!part) return { rgb, scheme };
	const share = Math.abs(part) / 255;
	const mixed = [0, 2, 4].map((at) => {
		const value = parseInt(rgb.slice(at, at + 2), 16) * share + (part > 0 ? 255 * (1 - share) : 0);
		return Math.round(value).toString(16).padStart(2, '0');
	});
	return { rgb: mixed.join('').toUpperCase(), scheme, mixed: (0x10000000 | (Math.abs(part) << 16) | ((part > 0 ? 2 : 1) << 8) | 0xf4) >>> 0 };
}
const colorOf = ({ rgb, scheme, mixed }: Ink): { readonly rgb: string } | { readonly scheme: number } => (scheme === undefined || mixed ? { rgb } : { scheme });
/** Let a colour that is made from one of the scheme follow it. */
const following = ({ scheme, mixed }: Ink, color: number, change: number): [number, number][] => (mixed ? [[color, 0x08000000 | scheme!], [change, mixed]] : []);
const EXTRA = { fill: [0x19e, 0x1a0], back: [0x1a2, 0x1a4], line: [0x1d9, 0x1db], fillFlags: 0x1bf } as const;

function dress(session: PubSession, shape: PubShape, [, , form, , look]: BarRow): void {
	const extra: [number, number][] = [];
	if (form !== 'line') {
		const fill = look.fill === undefined ? undefined : inkOf(session, look.fill);
		let change: PubFillChange = { visible: false };
		if (fill) {
			extra.push(...following(fill, ...EXTRA.fill), ...(fill.mixed ? [[EXTRA.fillFlags, 0x200020] as [number, number]] : []));
			change = { visible: true, type: 'solid', color: colorOf(fill) };
		}
		if (fill && look.blend) {
			const back = inkOf(session, look.blend[0]);
			change = { visible: true, gradient: { shape: 'linear', stops: [{ position: 0, color: colorOf(fill) }, { position: 1, color: colorOf(back) }] } };
			extra.push(...following(back, ...EXTRA.back));
		}
		shape.setFill(change);
	}
	const line = look.line && inkOf(session, look.line[1]);
	shape.setLine(line ? { visible: true, widthPoints: look.line![0], color: colorOf(line) } : { visible: false });
	if (line) extra.push(...following(line, ...EXTRA.line));
	const art = session.shape(shape.id).shape;
	if (look.blend) setProps(art, new Map([[0x18b, look.blend[1] * 65536], [0x18c, look.blend[2]], [0x197, undefined]]));
	if (extra.length) setTertiary(art, new Map(extra));
	if (look.round) setProps(art, new Map([[0x147, look.round]]));
	if (look.turn) shape.rotationDegrees = look.turn;
	if (!look.text) return;
	const [fontName, fontSizePoints, bold, color, alignment, above] = look.text;
	const ink = inkOf(session, color);
	shape.setMargins({ left: 2.88, top: above, right: 2.88, bottom: above });
	shape.verticalAlignment = 'middle';
	shape.text!.format({ fontName, fontSizePoints, bold, color: colorOf(ink) });
	shape.text!.formatParagraphs({ alignment });
}

type Bar = Required<Pick<PubNavigationSet, 'name' | 'links' | 'design' | 'buttons' | 'horizontal'>> & PubNavigationSet;

/** Draw one button; its place is that of the click area. */
function drawButton(session: PubSession, page: PubPage, place: PubRect, number: number, { design, buttons }: Bar, link: PubNavigationLink): PubShape[] {
	const selected = link.pageId === page.id;
	const wide = place.width / BUTTON.width;
	const part = (shape: PubShape, tag: number, index = 0): PubShape => {
		setDesignPart(session, shape.id, { tag, instance: number * BUTTON_STEP + index });
		return shape;
	};
	const shapes = BAR_DESIGNS[buttons as 'small' | 'large'][design - 1]![selected ? 'selected' : 'shown'].map((row) => {
		const [kind, index, form, [x, y, width, height]] = row;
		const frame = { x: place.x + x * wide, y: place.y + y, width: width * wide, height };
		const shape =
			form === 'text' ? page.addTextBox(frame, link.text)
			: form === 'line' ? page.addLine({ x: frame.x, y: frame.y }, { x: frame.x + frame.width, y: frame.y + frame.height })
			: page.addShape(form, frame);
		dress(session, shape, row);
		if (form === 'text') return part(shape, selected ? TAG.selectedText : TAG.text);
		return part(shape, (selected ? TAG.selected : TAG.shown) + kind, (design - 1) * DESIGN_STEP + index);
	});
	if (selected) return shapes;
	const area = page.addShape('rectangle', place);
	area.setLine({ visible: false });
	const { shape } = session.shape(area.id);
	setTransparent(area);
	setShapeLink(session, shape, page.id, link.pageId === undefined ? { url: link.url! } : { pageId: link.pageId });
	return [...shapes, part(area, TAG.link)];
}
/** Not to be seen, but there to be clicked. */
const setTransparent = (shape: PubShape): void => shape.setFill({ visible: true, type: 'solid', color: { scheme: 1 }, opacity: 0 });
function drawGround(session: PubSession, page: PubPage, frame: PubRect): PubShape {
	const ground = page.addShape('rectangle', frame);
	ground.setLine({ visible: false });
	setDesignPart(session, ground.id, { tag: TAG.ground });
	return ground;
}
function drawBar(session: PubSession, page: PubPage, bar: Bar, set: number, { x, y, width }: { readonly x: number; readonly y: number; readonly width?: number }): number {
	const { links, horizontal, buttons, design, alignment = 'left' } = bar;
	const shapes: PubShape[] = [];
	if (buttons === 'text') {
		const frame = { x, y, width: width ?? BUTTON.width, height: BUTTON.text };
		const ground = drawGround(session, page, frame);
		ground.setFill({ color: { rgb: 'FFFFFF' } });
		const box = page.addTextBox(frame, links.map((link) => link.text).join(horizontal ? ' | ' : '\r'));
		let start = 0;
		for (const link of links) {
			box.text!.addLink({ start, end: start + link.text.length }, link.pageId === undefined ? { url: link.url! } : { pageId: link.pageId });
			start += link.text.length + (horizontal ? 3 : 1);
		}
		setDesignPart(session, box.id, { tag: TAG.text });
		shapes.push(ground, box);
	} else {
		const inRow = horizontal ? Math.min(links.length, bar.buttonsInRow ?? IN_ROW) : 1;
		const [wide, high] = [width === undefined ? BUTTON.width : width / inRow, BUTTON[buttons]];
		const places = links.map((_, i) => {
			const row = Math.floor(i / inRow);
			const empty = inRow - Math.min(inRow, links.length - row * inRow);
			return { x: x + ((i % inRow) + (empty * ALIGNMENTS.indexOf(alignment)) / 2) * wide, y: y + row * high, width: wide, height: high };
		});
		const ground = drawGround(session, page, places[0]!);
		ground.setFill({ visible: false });
		shapes.push(ground, ...links.flatMap((link, i) => drawButton(session, page, places[i]!, i + 1, bar, link)));
	}
	const handle = group(session, shapes.map((shape) => shape.id));
	setDesignPart(session, handle, { tag: TAG.bar });
	const style = STYLES.indexOf(buttons);
	setDesignObject(session, handle, {
		wizardId: WIZARD,
		options: [{ id: OPTION.base, value: 1 }, { id: OPTION.shown, value: 1 }, ...(style ? [{ id: OPTION.style, value: style }] : []), ...(design > 1 ? [{ id: OPTION.design, value: design - 1 }] : [])],
	});
	setFields(session, numberOf(session.fields(handle), SHAPE.wizard)!, (fields) => withField(fields, WIZARD_SET, longField(WIZARD_SET, set)));
	return handle;
}

const setObject = (session: PubSession): PubObject | undefined => [...session.contents.objects.values()].find((object) => objectType(object) === PO.navigationSet);
const isFalse = (field: PubField | undefined): boolean => field?.type === FT.none;
function readSet(session: PubSession, fields: readonly PubField[]): Bar {
	const name = textOf(fields, BAR_SET.name) ?? '';
	const links = childrenOf(fields, BAR_SET.links).map((link) => {
		const [text, page] = [textOf(link.fields, BAR_LINK.text) ?? '', numberOf(link.fields, BAR_LINK.page)];
		return page === undefined ? { text, url: textOf(link.fields, BAR_LINK.url) ?? '' } : { text, pageId: page };
	});
	const template = numberOf(fields, BAR_SET.template) ?? numberOf(childrenOf(fields, BAR_SET.bars)[0] && [childrenOf(fields, BAR_SET.bars)[0]!], 0);
	const options = template === undefined || !session.contents.objects.has(template) ? undefined : readDesignObject(session, template)?.options;
	const option = (id: number): number => options?.find((item) => item.id === id)?.value ?? 0;
	const buttonsInRow = numberOf(fields, BAR_SET.inRow);
	return {
		name,
		links,
		design: option(OPTION.design) + 1,
		buttons: STYLES[option(OPTION.style)] ?? 'small',
		horizontal: isFalse(fieldOf(fields, BAR_SET.vertical)),
		...(buttonsInRow === undefined ? {} : { buttonsInRow }),
		alignment: ALIGNMENTS[(numberOf(fields, BAR_SET.alignment) ?? 1) - 1] ?? 'left',
	};
}
/** The sets of bars, with what their buttons say and lead to. */
export const readNavigationSets = (session: PubSession): readonly Required<Omit<PubNavigationSet, 'buttonsInRow'>>[] =>
	Object.freeze((setObject(session)?.fields ?? []).map((set) => Object.freeze(readSet(session, set.fields ?? [])) as Required<Omit<PubNavigationSet, 'buttonsInRow'>>));

function check(session: PubSession, options: PubNavigationBarOptions): Bar {
	const { name, links, design = 1, buttons = 'small', horizontal = false, buttonsInRow, alignment = 'left' } = options;
	if (typeof name !== 'string' || !name || name.length > 100 || /\p{Cc}/u.test(name)) refusePub('A navigation bar needs a name of at most 100 characters');
	if (!Number.isInteger(design) || design < 1 || design > BAR_DESIGNS.small.length) refusePub(`Navigation bars have designs 1 to ${BAR_DESIGNS.small.length}`);
	if (!STYLES.includes(buttons)) refusePub(`Buttons are ${STYLES.join(', ')}`);
	if (!Array.isArray(links) || !links.length || links.length > MAX_LINKS) refusePub(`A new navigation bar needs 1 to ${MAX_LINKS} links`);
	for (const link of links) {
		if (typeof link?.text !== 'string' || !link.text || /\p{Cc}/u.test(link.text)) refusePub('Every link of a navigation bar needs a text of one line');
		if ((link.url === undefined) === (link.pageId === undefined)) refusePub('A link of a navigation bar leads to an address or to a page');
		if (link.pageId !== undefined) session.publicationPage(link.pageId);
	}
	if (buttonsInRow !== undefined && (!horizontal || !Number.isInteger(buttonsInRow) || buttonsInRow < 1 || buttonsInRow > MAX_LINKS)) refusePub('A horizontal bar has 1 to 100 buttons in a row');
	if (!ALIGNMENTS.includes(alignment) || (alignment !== 'left' && !horizontal)) refusePub('The buttons of a horizontal bar are at the left, center or right');
	return { name, links, design, buttons, horizontal, alignment, ...(buttonsInRow === undefined ? {} : { buttonsInRow }) };
}
const linkFields = ({ text, url, pageId }: PubNavigationLink, number: number): PubField =>
	structField(0, [
		...(pageId === undefined ? [] : [{ id: BAR_LINK.mark, type: FT.short, data: Uint8Array.of(0, 0x8f) }]),
		textField(BAR_LINK.url, `${url ?? ''}\0`),
		...(pageId === undefined ? [] : [longField(BAR_LINK.page, pageId, FT.link)]),
		textField(BAR_LINK.text, `${text}\0`),
		longField(BAR_LINK.number, number),
	]);

/** Publisher finds the first bar of a set, on its hidden page, by the name of the set. */
function addSet(session: PubSession, bar: Bar, id: number, template: number): PubField {
	const names = numberOf(session.document.fields, DOC.names);
	if (names === undefined) refusePub('The publication has no list of names for a navigation bar');
	setFields(session, names, (fields) => {
		const list = [...childrenOf(fields, NAMES.list), structField(0, [longField(NAMES.shape, template, FT.link), textField(NAMES.name, `${bar.name}\0`)])];
		return withField(withField(fields, NAMES.count, longField(NAMES.count, list.length)), NAMES.list, { id: NAMES.list, type: FT.structs, fields: list });
	});
	let sets = setObject(session)?.handle;
	if (sets === undefined) {
		const handle = (sets = nextHandle(session));
		putObjects(session, [{ handle, entry: entryOf(PO.navigationSet, session.document.handle, 258, 20), fields: [] }]);
		setFields(session, session.document.handle, (fields) => withField(fields, DOC.bars, longField(DOC.bars, handle, FT.own)));
	}
	const { links, buttonsInRow, alignment = 'left', horizontal } = bar;
	const set = structField(id, [
		textField(BAR_SET.name, `${bar.name}\0`),
		longField(BAR_SET.linkCount, links.length),
		{ id: BAR_SET.links, type: FT.structs, fields: links.map((link, i) => linkFields(link, i + 1)) },
		longField(BAR_SET.count, 1),
		structField(BAR_SET.bars, [longField(0, template, FT.link)]),
		// False: Publisher leaves the links as they are when pages come or go.
		trueField(BAR_SET.automatic, FT.none),
		...(buttonsInRow === undefined ? [] : [longField(BAR_SET.inRow, buttonsInRow)]),
		...(alignment === 'left' ? [] : [longField(BAR_SET.alignment, ALIGNMENTS.indexOf(alignment) + 1)]),
		longField(BAR_SET.nextLink, links.length + 1),
		...(horizontal ? [trueField(BAR_SET.vertical, FT.none)] : []),
		longField(BAR_SET.template, template, FT.link),
	]);
	setFields(session, sets, (all) => withField(all, id, set));
	return set;
}

/** `pageAt` gives the model of a page, also of the hidden one that keeps the first bar of a set. */
export function addNavigationBar(session: PubSession, page: number, options: PubNavigationBarOptions, pageAt: (id: number) => PubPage): number {
	if (!isWeb(session)) refusePub("Only a web publication has navigation bars; set publicationType to 'web' first");
	const { x, y, width } = options;
	if (width !== undefined && !(width > 0)) refusePub('A navigation bar needs a width');
	let set = setObject(session)?.fields?.find((item) => textOf(item.fields, BAR_SET.name) === options.name);
	if (set) {
		const own = ['links', 'design', 'buttons', 'horizontal', 'buttonsInRow', 'alignment'] as const;
		if (own.some((key) => options[key] !== undefined)) refusePub(`The publication already has a navigation bar named ${options.name}; leave its links and design out to show it again`);
	} else {
		const bar = check(session, options);
		if (!session.barPage) refusePub('The publication has no page for navigation bars');
		const next = Math.max(FIRST_SET - 1, ...(setObject(session)?.fields ?? []).map((field) => field.id)) + 1;
		set = addSet(session, bar, next, drawBar(session, pageAt(session.barPage.handle), bar, next, { x: 0, y: 0 }));
	}
	const { id } = set;
	const handle = drawBar(session, pageAt(page), readSet(session, set.fields!), id, { x, y, ...(width === undefined ? {} : { width }) });
	setFields(session, setObject(session)!.handle, (all) => {
		const { fields } = all.find((item) => item.id === id)!;
		const bars = childrenOf(fields, BAR_SET.bars);
		return withField(all, id, structField(id, withField(withField(fields!, BAR_SET.count, longField(BAR_SET.count, bars.length + 1)), BAR_SET.bars, structField(BAR_SET.bars, [...bars, longField(bars.length, handle, FT.link)]))));
	});
	return handle;
}

export const isWeb = (session: PubSession): boolean => fieldOf(session.document.fields, DOC.web)?.type === FT.true;
export function setWeb(session: PubSession, web: boolean): void {
	if (!web && setObject(session)?.fields?.length) refusePub('A publication for printing has no navigation bars, and this one has');
	setFields(session, session.document.handle, (fields) => withField(fields, DOC.web, web ? trueField(DOC.web) : undefined));
}
