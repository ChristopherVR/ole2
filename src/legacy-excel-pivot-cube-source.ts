/**
 * What a workbook says about an OLAP cube besides the members and results of a table: the records of
 * its connection, hierarchies, dimensions and measure groups (`SXADDLSXDH`, `SXADDLSXMGS` and
 * `DBQUERYEXT`, MS-XLS 2.1.7.20.3 and 2.1.7.20.5), and those of a table on it that shows nothing yet.
 *
 * @module legacy-excel-pivot-cube-source
 */
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type { XlsPivotCubeInfo, XlsPivotHierarchy, XlsPivotLevel, XlsPivotMeasureGroup, XlsPivotMember } from './legacy-excel-workbook-types.js';

const ADDL = 0x0864;
const [QUERY, STRING, TAG, QUERY_EX, TEXT, LINK, VIEW_EX, HIERARCHY, VIEW_EX9] = [0x00dc, 0x00cd, 0x0802, 0x0803, 0x0804, 0x080a, 0x080c, 0x080d, 0x0810];
/** Longest piece of a command or connection. */
const [PIECE, LINK_PIECE] = [127, 255];
/** Classes of `SXAddl`. */
const [VIEW, OF_HIERARCHY, CACHE, DIMENSIONS, GROUPS, GROUP] = [0x00, 0x02, 0x03, 0x10, 0x13, 0x14];
const END = 0xff;
/** Records of `SXADDLHIERARCHY`. */
const [SET_PARENT, ICONS, MEASURE_GROUP, FOLDER, INFO] = [0x1d, 0x20, 0x24, 0x25, 0x41];
const INDICATOR = { value: 0x27, goal: 0x28, status: 0x29, trend: 0x2a, weight: 0x2b, time: 0x2c } as const;
/** Bits of `SXTH`. */
export const HIERARCHY_BITS = { measure: 0x01, set: 0x20, attribute: 0x80, time: 0x100, inclusive: 0x200, key: 0x800, indicator: 0x1000 };
/** Where the user may drag a hierarchy. */
const [TO_AXES, TO_VALUES] = [0x17, 0x18];
const [BALANCED, HIDDEN] = [0x01, 0x10];
const ON_DATA = -2;
const MAX_HIERARCHIES = 4096;
/** Dimensions of all measure groups. */
const MAX_PAIRS = 65536;

/** A hierarchy, measure, set or key indicator as `cube.hierarchies` of a table lists it. */
export type XlsPivotHierarchyInput = Omit<XlsPivotHierarchy, 'axis' | 'page' | 'levels'> & {
	/** From the outside in. Only needed when the new table shows the hierarchy; an attribute has one of its own name. */
	levels?: readonly XlsPivotLevel[];
};

/**
 * An OLAP cube. This package never connects to it: the hierarchies are those that the provider lists,
 * and the members and results come with `cube`.
 */
export interface XlsPivotCubeSource {
	/** Name of the cube or perspective, such as `Sales`. */
	cube: string;
	/** OLE DB connection, such as `Provider=MSOLAP;Data Source=server;Initial Catalog=Shop`. */
	connection: string;
	/** All hierarchies, measures, named sets and key indicators, in the order of the field list. */
	hierarchies: readonly XlsPivotHierarchyInput[];
	/** Captions of the dimensions. Without them their names stand for them. */
	dimensions?: readonly XlsPivotMember[];
	/** Which measures go with which dimensions. Without them every group uses every dimension. */
	measureGroups?: readonly XlsPivotMeasureGroup[];
}

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

function text(value: unknown, optional = false): string {
	if (optional && (value === undefined || value === null)) return '';
	return typeof value === 'string' && (optional || value) && value.length <= 255 && !value.includes('\0') ? value : refuse('invalid-pivot-source');
}

const string = (out: ByteWriter, value: string): ByteWriter => {
	const wide = needsWide(value);
	return out.u16(value.length).u8(wide ? 1 : 0).chars(value, wide);
};
const start = (part: number, kind: number): ByteWriter => new ByteWriter().u16(ADDL).u16(0).u8(part).u8(kind);
const number = (part: number, kind: number, value = 0): XlsRec => rec(ADDL, start(part, kind).u32(value).u16(0).done());
const named = (part: number, kind: number, value: string): XlsRec => rec(ADDL, string(start(part, kind).u32(value.length).u16(0), value).done());

function pieces(value: unknown, size: number): string[] {
	if (typeof value !== 'string' || !value || value.length > 32000 || value.includes('\0')) return refuse('invalid-pivot-source');
	return value.match(new RegExp(`[^]{1,${size}}`, 'g'))!;
}

/** `[Place]` of `[Place].[Geo]`. */
export const dimensionOf = (name: string): string => /^\[(?:[^\]]|\]\])*\]/.exec(name)?.[0] ?? '';
const unquoted = (name: string): string => (/^\[.*\]$/.test(name) ? name.slice(1, -1).replaceAll(']]', ']') : name);

/** `DBQUERY` for a cube. */
export const cubeQuery = ({ cube }: XlsPivotCubeSource): XlsRec[] => {
	const names = pieces(cube, PIECE);
	return [
		rec(QUERY, [0x15, 0, names.length, 0, 0, 0].reduce((out, value) => out.u16(value), new ByteWriter()).done()),
		...names.map((name) => rec(STRING, string(new ByteWriter(), name).done())),
	];
};

/** A checked copy of what the caller says about a cube. */
function checked({ hierarchies, dimensions, measureGroups }: XlsPivotCubeSource): { hierarchies: XlsPivotHierarchyInput[]; dimensions: XlsPivotMember[]; groups: XlsPivotMeasureGroup[] } {
	if (!Array.isArray(hierarchies) || !hierarchies.length || hierarchies.length > MAX_HIERARCHIES) return refuse('invalid-pivot-source');
	const names = new Set<string>();
	const list = Array.from(hierarchies as readonly XlsPivotHierarchyInput[], (item) => {
		const name = text(item?.name).toLowerCase();
		text(item.caption);
		if (!['hierarchy', 'attribute', 'measure', 'set', 'kpi'].includes(item.kind)) refuse('invalid-pivot-source');
		// A key indicator can have the name of a measure.
		const key = `${item.kind === 'kpi' ? 'kpi' : ''};${name}`;
		if (names.has(key)) refuse('invalid-pivot-source');
		names.add(key);
		// A level less or more would give every member another place, so the caller has to say it.
		if ((item.kind === 'hierarchy' || item.kind === 'attribute') && item.all === undefined) refuse('pivot-cube-needs-member-for-all');
		for (const value of [item.all, item.default, item.dimension, item.folder, item.group, item.of]) text(value, true);
		return item;
	});
	const used = new Map<string, string>();
	for (const item of list) {
		if (item.kind !== 'hierarchy' && item.kind !== 'attribute') continue;
		const name = item.dimension ?? dimensionOf(item.name);
		if (name) used.set(name.toLowerCase(), name);
	}
	const own = Array.from(dimensions ?? [], ({ name, caption }) => ({ name: text(name), caption: text(caption) }));
	for (const { name } of own) used.delete(name.toLowerCase());
	own.push(...[...used.values()].map((name) => ({ name, caption: unquoted(name) })));
	const all = new Set(own.map(({ name }) => name.toLowerCase()));
	const groups = Array.from(measureGroups ?? [], ({ name, caption, dimensions: of }) => {
		if (!Array.isArray(of)) return refuse('invalid-pivot-source');
		const list = Array.from(of as readonly unknown[], (one) => text(one));
		if (list.some((one) => !all.has(one.toLowerCase()))) refuse('invalid-pivot-source');
		return { name: text(name), caption: text(caption), dimensions: list };
	});
	const known = new Set(groups.map(({ name }) => name.toLowerCase()));
	for (const { group } of list) {
		if (!group || known.has(group.toLowerCase())) continue;
		known.add(group.toLowerCase());
		groups.push({ name: group, caption: group, dimensions: own.map(({ name }) => name) });
	}
	if (groups.reduce((sum, group) => sum + group.dimensions.length, 0) > MAX_PAIRS) refuse('pivot-table-too-large');
	return { hierarchies: list, dimensions: own, groups };
}

/** `SXADDLCACHE` for a new cache: the parts before and after its fields, of which it has none. */
export function cubeCache(stream: number, source: XlsPivotCubeSource): XlsRec[] {
	const { hierarchies, dimensions, groups } = checked(source);
	const order = (a: { name: string }, b: { name: string }): number => (a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1);
	const all = [...dimensions, { name: '[Measures]', caption: 'Measures' }].sort(order);
	const last = new Map(hierarchies.flatMap((item, at) => (item.kind === 'hierarchy' || item.kind === 'attribute' ? [[(item.dimension ?? dimensionOf(item.name)).toLowerCase(), at] as const] : [])));
	const listed = all.filter(({ name }) => name === '[Measures]' || last.has(name.toLowerCase()));
	const places = new Map(listed.map(({ name }, at) => [name.toLowerCase(), at]));
	groups.sort(order);
	const pairs = groups.flatMap((item, group) =>
		item.dimensions.flatMap((name) => {
			const at = places.get(name.toLowerCase());
			return at === undefined ? [] : [rec(ADDL, start(GROUPS, 0x23).u32(0).u16(0).u32(group).u32(at).done())];
		}),
	);
	return [
		number(CACHE, 0x00, stream),
		rec(ADDL, start(CACHE, 0x02).u32(0).u16(0).u32(0xffffffff).u8(4).u8(3).bytes(new Uint8Array(10)).done()),
		number(CACHE, 0x18, 3),
		number(CACHE, 0x01, 2),
		number(CACHE, INFO, 6),
		number(CACHE, 0x34, 1),
		number(DIMENSIONS, 0x00, listed.length),
		...listed.map(({ name, caption }) => {
			const texts = [unquoted(name), name, caption];
			const out = start(DIMENSIONS, 0x1a).u32(0).u16(0).u32((last.get(name.toLowerCase()) ?? ON_DATA) >>> 0);
			for (const { length } of texts) out.u16(length);
			for (const value of texts) out.u8(needsWide(value) ? 1 : 0).chars(value, needsWide(value));
			return rec(ADDL, out.done());
		}),
		number(DIMENSIONS, END),
		...(groups.length
			? [
					rec(ADDL, start(GROUPS, 0x00).u32(groups.length).u16(0).u32(pairs.length).done()),
					...groups.flatMap(({ name, caption }) => [named(GROUP, 0x00, name), named(GROUP, 0x1f, caption), number(GROUP, END)]),
					...pairs,
					number(GROUPS, END),
				]
			: []),
		number(CACHE, 0x01, END),
		number(CACHE, END),
	];
}

/** The stream of a new cache, without fields. */
export const emptyCubeStream = (stream: number): Uint8Array =>
	new ByteWriter().u16(0x00c6).u16(20).u32(0).u16(stream).u16(2).u16(0).u16(0).u16(0).u16(0).u16(2).u16(0xffff).u16(0x0122).u16(12).f64(0).u32(0).u16(0x000a).u16(0).done();

function hierarchyRecord(item: XlsPivotHierarchyInput): XlsRec {
	const { name, caption, kind, all, key, time } = item;
	const bits = {
		measure: HIERARCHY_BITS.measure,
		attribute: HIERARCHY_BITS.attribute | (key ? HIERARCHY_BITS.key : 0),
		hierarchy: 0,
		set: HIERARCHY_BITS.set,
		kpi: HIERARCHY_BITS.indicator,
	}[kind] | HIERARCHY_BITS.inclusive | (time ? HIERARCHY_BITS.time : 0);
	const placed = kind === 'hierarchy' || kind === 'attribute';
	const texts = [name, caption, placed ? (item.default ?? all ?? '') : '', placed ? (all ?? '') : '', placed ? (item.dimension ?? dimensionOf(name)) : ''];
	const out = new ByteWriter().u16(HIERARCHY).u16(0).u32(bits).u16(0).u16(0).u32(0xffffffff).u32(0);
	out.u16(kind === 'measure' ? TO_VALUES : kind === 'kpi' ? 0 : TO_AXES);
	for (const value of texts) string(out, value);
	return rec(HIERARCHY, out.u32(0).u32(0).done());
}

function hierarchyDetails(item: XlsPivotHierarchyInput): XlsRec[] {
	const { kind, folder, group, of, icons, indicator = {}, hidden } = item;
	if (icons !== undefined && (!Number.isInteger(icons) || icons < 0 || icons > 11)) refuse('invalid-pivot-source');
	const info = (kind === 'measure' || kind === 'kpi' ? 0 : BALANCED) | (hidden ? HIDDEN : 0) | (kind === 'set' ? 4 : 0);
	return [
		named(OF_HIERARCHY, 0x00, item.name),
		...(of ? [named(OF_HIERARCHY, SET_PARENT, of)] : []),
		...(icons ? [number(OF_HIERARCHY, ICONS, icons)] : []),
		...(info ? [number(OF_HIERARCHY, INFO, info)] : []),
		...(folder ? [named(OF_HIERARCHY, FOLDER, folder)] : []),
		...(group ? [named(OF_HIERARCHY, MEASURE_GROUP, group)] : []),
		...(kind === 'kpi' ? Object.entries(INDICATOR).flatMap(([part, code]) => {
			const measure = indicator[part as keyof typeof INDICATOR];
			return measure ? [named(OF_HIERARCHY, code, text(measure))] : [];
		}) : []),
		number(OF_HIERARCHY, END),
	];
}

/** The records behind `SXEx` for a table on a cube that shows nothing yet. */
export function cubeTail(name: string, source: XlsPivotCubeSource): XlsRec[] {
	const { hierarchies } = checked(source);
	const connection = pieces(typeof source.connection === 'string' ? source.connection.replace(/^OLEDB;/i, '') : undefined, LINK_PIECE);
	return [
		// `fInvalid` and `fTensorEx`.
		rec(TAG, string(new ByteWriter().u16(TAG).u16(0).u16(1).u16(6).u32(0).u8(8).u8(3).u16(0x10), name).u16(0).done()),
		rec(QUERY_EX, [QUERY_EX, 0, 5, 1, 0x07e1, 0, 0x0400, 0, 0, 1, 0, 0, 0, 0].reduce((out, value) => out.u16(value), new ByteWriter()).done()),
		rec(LINK, new ByteWriter().u16(LINK).u16(0).u16(0).u16(connection.length).u32(0).done()),
		...connection.map((piece) => rec(TEXT, string(new ByteWriter().u16(TEXT).u16(0), piece).done())),
		rec(VIEW_EX, new ByteWriter().u16(VIEW_EX).u16(0).u32(hierarchies.length).u32(0).u32(0).u32(0).done()),
		...hierarchies.map(hierarchyRecord),
		// Excel 2003 and earlier cannot show all of the table.
		rec(VIEW_EX9, new ByteWriter().u16(VIEW_EX9).u16(2).u32(0).u32(0x20).u32(1).u8(0).done()),
		named(VIEW, 0x00, name),
		rec(ADDL, start(VIEW, 0x02).u8(3).u8(0xd1).u32(0x40).done()),
		rec(ADDL, start(VIEW, 0x19).u32(0x0040009f).u16(0).done()),
		...hierarchies.flatMap(hierarchyDetails),
		rec(ADDL, start(VIEW, 0x1e).u32(0).u16(0).u16(0x33).u16(17).chars('PivotStyleLight16', true).done()),
		number(VIEW, 0x01, 2),
		number(VIEW, 0x01, END),
		number(VIEW, END),
	];
}

const isPart = ({ op, data }: XlsRec, part: number, kind: number): boolean => op === ADDL && data.length >= 12 && data[4] === part && data[5] === kind;

/** The text of a record; nothing for one that goes on in others. */
function partText({ data }: XlsRec): string | undefined {
	const r = new ByteReader(data, 6);
	const total = r.u32();
	r.skip(2);
	if (r.remaining < 3) return undefined;
	const length = r.u16();
	const wide = (r.u8() & 1) !== 0;
	return length !== total || r.remaining < length * (wide ? 2 : 1) ? undefined : r.chars(length, wide);
}

/** Connection of the table, as the records behind `SXEx` hold it. */
export function cubeConnection(rest: readonly XlsRec[]): string | undefined {
	const at = rest.findIndex(({ op }) => op === LINK);
	let out = '';
	for (let i = at + 1; at >= 0 && rest[i]?.op === TEXT; i++) {
		const r = new ByteReader(rest[i]!.data, 4);
		if (r.remaining < 3) break;
		const length = r.u16();
		const wide = (r.u8() & 1) !== 0;
		if (r.remaining < length * (wide ? 2 : 1)) break;
		out += r.chars(length, wide);
	}
	return out || undefined;
}

/** What the records of the table say about each hierarchy besides `SXTH`, by its unique name and whether it is a key indicator. */
export function readDetails(rest: readonly XlsRec[]): Map<string, Partial<XlsPivotHierarchy>> {
	const out = new Map<string, Partial<XlsPivotHierarchy>>();
	let own: Partial<XlsPivotHierarchy> | undefined;
	let name = '';
	for (const record of rest) {
		if (record.op !== ADDL || record.data[4] !== OF_HIERARCHY || record.data.length < 12) continue;
		const kind = record.data[5]!;
		if (kind === 0) {
			name = partText(record) ?? '';
			own = {};
		} else if (!own) continue;
		else if (kind === END) {
			out.set(`${own.indicator ? 'kpi' : ''};${name}`, own);
			own = undefined;
		} else if (kind === SET_PARENT) own.of = partText(record) ?? '';
		else if (kind === FOLDER) own.folder = partText(record) ?? '';
		else if (kind === MEASURE_GROUP) own.group = partText(record) ?? '';
		else if (kind === ICONS) own.icons = viewOf(record.data).getUint32(6, true);
		else if (kind === INFO) {
			if (record.data[6]! & HIDDEN) own.hidden = true;
		} else {
			const part = Object.entries(INDICATOR).find(([, code]) => code === kind)?.[0];
			const measure = part && partText(record);
			if (measure) own.indicator = { ...own.indicator, [part]: measure };
		}
	}
	return out;
}

/** Dimensions and measure groups of a cube, by the records of its cache. */
export function readDimensions(records: readonly XlsRec[]): Pick<XlsPivotCubeInfo, 'dimensions' | 'measureGroups'> {
	const dimensions: XlsPivotMember[] = [];
	const groups: XlsPivotMeasureGroup[] = [];
	for (const record of records) {
		if (isPart(record, DIMENSIONS, 0x1a) && record.data.length >= 22) {
			const r = new ByteReader(record.data, 16);
			const lengths = [r.u16(), r.u16(), r.u16()];
			const texts = lengths.map((length) => {
				const wide = r.remaining > 0 && (r.u8() & 1) !== 0;
				return r.remaining < length * (wide ? 2 : 1) ? '' : r.chars(length, wide);
			});
			dimensions.push({ name: texts[1]!, caption: texts[2]! });
		} else if (isPart(record, GROUP, 0x00)) {
			const name = partText(record) ?? '';
			groups.push({ name, caption: name, dimensions: [] });
		} else if (isPart(record, GROUP, 0x1f) && groups.length) groups.at(-1)!.caption = partText(record) ?? '';
		else if (isPart(record, GROUPS, 0x23) && record.data.length >= 20) {
			const view = viewOf(record.data);
			const [group, name] = [groups[view.getUint32(12, true)], dimensions[view.getUint32(16, true)]?.name];
			if (group && name) (group.dimensions as string[]).push(name);
		}
	}
	const own = dimensions.filter(({ name }) => !same(name, '[Measures]'));
	return { ...(own.length ? { dimensions: own } : {}), ...(groups.length ? { measureGroups: groups } : {}) };
}
