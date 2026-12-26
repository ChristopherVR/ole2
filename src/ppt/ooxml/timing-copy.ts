/**
 * The OOXML copy of a slide's animations: two records of the slide itself, a
 * package with `p:timing` and a checksum. PowerPoint writes them where the time
 * tree cannot say everything, such as the parts of a SmartArt graphic one by one.
 *
 * PowerPoint 16 uses the copy when the checksum fits the time tree in the form
 * it has once loaded, followed by the identifiers of the slide's shapes. It
 * ignores the copy in all other cases and plays the time tree.
 *
 * @module ppt/ooxml/timing-copy
 */

import { drawingOf, shapeIdOf } from '../edit/shape-tree.js';
import { allShapes } from '../edit/drawing-ids.js';
import type { PptPackage } from '../edit/persist-package.js';
import { PPT10, readTag, writeTag } from '../edit/prog-tags.js';
import { atom, encodeNodes, viewOf, type PptNode } from '../edit/record-node.js';
import { EditSession } from '../edit/session.js';
import { getComplexProp, PROP } from '../edit/shape-props.js';
import { locateText, shapeTextRef } from '../edit/text-access.js';
import { refuse } from '../edit/text-body.js';
import { NODE_TYPE, setVariant, timeNode, TN, integer, VAR } from '../edit/time-nodes.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { arrangeSteps, copiedEffects, effectsOf, isCopied, orderedEffects, sequencesOf, setEffects, starterOf, targetsOf, type CopiedEffect } from './timing-steps.js';
import { loadedForm, TimingWriter } from './timing-xml.js';
import { attribute, child, element, elements, parseXml, setAttribute, writeXml, XmlError, type XmlDocument, type XmlElement } from './xml.js';
import { ZipError, ZipPackage } from './zip.js';

const RT_COPY = 0x2b0b;
const RT_CHECKSUM = 0x2b0d;
const RT_BUILDS = 0x2b02;
const RT_HASH = 0x2b00;
const PART = 'drs/timingInfo.xml';
const SLOT = 'slot';

let table: Uint32Array | undefined;
/** The CRC with the polynomial 0xaf that Office uses for its own records. */
function crc(value: number, data: Uint8Array): number {
	table ??= Uint32Array.from({ length: 256 }, (_, i) => {
		let entry = i << 24;
		for (let bit = 0; bit < 8; bit++) entry = (entry << 1) ^ (entry & 0x80000000 ? 0xaf : 0);
		return entry;
	});
	let result = value;
	for (const byte of data) result = (table[(result >>> 24) ^ byte]! ^ (result << 8)) >>> 0;
	return result;
}
const treeOf = (sheet: PptNode): PptNode | undefined => readTag(sheet, PPT10)?.find((node) => node.type === TN.node);
/** Checksum of the animations that a copy belongs to. */
export function timingChecksum(sheet: PptNode): number {
	let value = 0;
	const add = (node: PptNode): void => {
		if (node.children) return node.children.forEach(add);
		const data = node.data ?? new Uint8Array();
		if (node.type === TN.variant) value = crc(value, new ByteWriter().u16(node.instance << 4).u16(node.type).u32(data.length).toBytes());
		value = crc(value, data);
	};
	const tree = treeOf(sheet);
	if (tree) add(tree);
	// The group that holds all shapes comes first and does not count.
	for (const shape of [...allShapes(drawingOf(sheet))].slice(1)) value = crc(value, new ByteWriter().u32(shapeIdOf(shape)).toBytes());
	return value;
}
function isLoadedForm(tree: PptNode): boolean {
	let loaded = true;
	loadedForm(tree, () => {
		loaded = false;
	});
	return loaded;
}

interface TimingCopy {
	pack: ZipPackage;
	xml: XmlDocument;
}
/** The copy that PowerPoint plays instead of the time tree, if there is one. */
export function liveTiming(sheet: PptNode): TimingCopy | undefined {
	const [copy, sum] = [RT_COPY, RT_CHECKSUM].map((type) => sheet.children?.find((node) => node.type === type)?.data);
	if (!copy || sum?.length !== 4) return undefined;
	const tree = treeOf(sheet);
	if ((tree && !isLoadedForm(tree)) || viewOf(sum).getUint32(0, true) !== timingChecksum(sheet)) return undefined;
	try {
		const pack = new ZipPackage(copy);
		const part = pack.read(PART);
		if (!part) return undefined;
		const xml = parseXml(new TextDecoder().decode(part));
		return xml.root.name === 'p:timing' && sequencesOf(xml.root) ? { pack, xml } : undefined;
	} catch (error) {
		if (error instanceof ZipError || error instanceof XmlError) return undefined;
		throw error;
	}
}
/** Number that the copy uses for a shape: the one in the shape's own copy, or its identifier. */
function shapeNumber(shape: PptNode): number {
	const blob = getComplexProp(shape, PROP.metroBlob);
	const id = shapeIdOf(shape);
	if (!blob) return id;
	try {
		const part = new ZipPackage(blob).read('drs/downrev.xml');
		const value = part && Number(attribute(parseXml(new TextDecoder().decode(part)).root, 'shapeId'));
		return value && Number.isInteger(value) && value > 0 ? value : id;
	} catch (error) {
		if (error instanceof ZipError || error instanceof XmlError) return id;
		throw error;
	}
}
const numbersOf = (sheet: PptNode): Map<number, number> => new Map([...allShapes(drawingOf(sheet))].slice(1).map((shape) => [shapeIdOf(shape), shapeNumber(shape)]));

function store(sheet: PptNode, copy: TimingCopy): void {
	copy.pack.set(PART, new TextEncoder().encode(writeXml(copy.xml)));
	const record = sheet.children!.find((node) => node.type === RT_COPY)!;
	record.data = copy.pack.serialize();
	seal(sheet);
}
/** Make the checksum fit again. */
function seal(sheet: PptNode): void {
	const record = sheet.children!.find((node) => node.type === RT_CHECKSUM)!;
	record.data = new ByteWriter().u32(timingChecksum(sheet)).toBytes();
}
const discard = (sheet: PptNode): void => {
	sheet.children = sheet.children!.filter((node) => node.type !== RT_COPY && node.type !== RT_CHECKSUM);
};
/** Copy of a tag's records in the form that the checksum is made for. */
function normalized(sheet: PptNode): void {
	const records = readTag(sheet, PPT10) ?? [];
	let tree = records.find((node) => node.type === TN.node);
	if (!tree) {
		// PowerPoint keeps an empty tree beside a copy that has all the effects.
		tree = timeNode({ restart: 3, duration: -1, flags: 0x12 }, [integer(VAR.nodeType, NODE_TYPE.root)], []);
		records.push(...(records.some((node) => node.type === RT_HASH) ? [] : [atom(RT_HASH, new Uint8Array(4))]), tree);
	}
	loadedForm(tree, (node, kind) => setVariant(node, VAR.nodeType, kind));
	writeTag(sheet, PPT10, records);
}

/** Effects that only the copy of a slide has, with their places among all effects of the slide. */
export function copiedAnimations(sheet: PptNode): { effects: readonly CopiedEffect[]; total: number } | undefined {
	const live = liveTiming(sheet);
	if (!live) return undefined;
	const ids = new Map([...numbersOf(sheet)].map(([id, number]) => [number, id]));
	const found = copiedEffects(live.xml.root, ids);
	return found.effects.length ? found : undefined;
}
/** Change one effect that only the copy has, or its place among the others. */
export function editTimingCopy(sheet: PptNode, change: (timing: XmlElement) => void): void {
	const live = liveTiming(sheet) ?? refuse('Slide has no OOXML copy of its animations');
	change(live.xml.root);
	arrangeSteps(live.xml.root);
	store(sheet, live);
}
/**
 * Keep a place for the effect that is about to be added at a position among all
 * effects of a sequence. Returns the position in the time tree.
 */
export function reserveTiming(sheet: PptNode, starter: number | undefined, index: number): number {
	const live = liveTiming(sheet)!;
	const number = starter === undefined ? 0 : (numbersOf(sheet).get(starter) ?? -1);
	const sequence = sequencesOf(live.xml.root)!.find((item) => starterOf(item) === number);
	if (!sequence) return index;
	const list = effectsOf(sequence);
	if (!Number.isInteger(index) || index < 0 || index > list.length) refuse('Animation position is out of range');
	const own = list.slice(0, index).filter((effect) => !isCopied(effect)).length;
	list.splice(index, 0, element('p:par', {}, [element('p:cTn', { presetID: 0, presetClass: SLOT })]));
	setEffects(sequence, list);
	store(sheet, live);
	return own;
}
const isSlot = (effect: XmlElement): boolean => attribute(child(effect, 'p:cTn')!, 'presetClass') === SLOT;

/** Text of an effect without the numbers that depend on its place. */
const keyOf = (effect: XmlElement): string => writeXml({ before: '', root: effect, after: '' }).replace(/(<p:cTn\b[^>]*?) id="\d+"/g, '$1');

const kindOf = (effect: XmlElement): string => [...['presetID', 'presetClass'].map((name) => attribute(child(effect, 'p:cTn')!, name)), ...targetsOf(effect)].join(' ');

/**
 * Bring the copies of all changed slides in step with their time trees. Effects
 * that only a copy has stay behind the effect they followed.
 */
export function syncTimings(session: EditSession, open: () => PptPackage): void {
	let before: PptPackage | undefined;
	for (const [persistId, sheet] of session.changes) {
		if (!sheet.children?.some((node) => node.type === RT_COPY)) continue;
		before ??= open();
		if (!before.directory.has(persistId)) continue;
		const past = before.object(persistId);
		const was = liveTiming(past);
		if (!was) continue;
		const record = sheet.children.find((node) => node.type === RT_COPY)!;
		const xml = parseXml(new TextDecoder().decode(new ZipPackage(record.data!).read(PART)!));
		const edited = xml.root;
		const same = (type: number): boolean => {
			const [a, b] = [past, sheet].map((node) => encodeNodes((readTag(node, PPT10) ?? []).filter((item) => item.type === type)));
			return a!.length === b!.length && a!.every((value, i) => value === b![i]);
		};
		const numbers = numbersOf(sheet);
		const live = new Set(numbers.values());
		const gone = [...targetsOf(edited)].some((id) => !live.has(id));
		if (gone || !same(TN.node) || !same(RT_BUILDS) || !orderedEffects(edited).some(({ effect }) => isCopied(effect))) {
			normalized(sheet);
			const left = merge(session, new EditSession(before, false), persistId, edited, numbers);
			if (!left) {
				discard(sheet);
				continue;
			}
			arrangeSteps(edited);
			store(sheet, { pack: was.pack, xml });
		} else seal(sheet);
	}
}
/** Timing of a time tree in the form of the copy. */
function written(session: EditSession, persistId: number, numbers: ReadonlyMap<number, number>): XmlElement {
	const records = readTag(session.read(persistId), PPT10) ?? [];
	const tree = records.find((node) => node.type === TN.node);
	const texts = new Map<number, number[]>();
	const startsOf = (shapeId: number): number[] => {
		const ref = shapeTextRef(session, 0, persistId, shapeId);
		return (ref && locateText(session, ref, false).body?.paragraphStarts()) ?? [];
	};
	const writer = new TimingWriter({
		shape: (id) => numbers.get(id) ?? refuse('An animation names a shape that is not on the slide'),
		paragraphs: (id, start, end) => {
			const starts = texts.get(id) ?? startsOf(id);
			texts.set(id, starts);
			const [first, next] = [starts.indexOf(start), starts.indexOf(end)];
			return first >= 0 && next > first ? [first, next - 1] : undefined;
		},
	});
	return tree ? writer.write(tree, records.find((node) => node.type === RT_BUILDS)?.children ?? []) : element('p:timing');
}
/** Put the effects of the time tree into the copy. Returns whether the copy still says more than the tree. */
function merge(session: EditSession, earlier: EditSession, persistId: number, timing: XmlElement, numbers: ReadonlyMap<number, number>): boolean {
	const live = new Set(numbers.values());
	const next = written(session, persistId, numbers);
	const old = written(earlier, persistId, numbersOf(earlier.read(persistId)));
	const [held, made, known] = [timing, next, old].map((root) => sequencesOf(root) ?? []) as [XmlElement[], XmlElement[], XmlElement[]];
	const root = child(child(child(child(next, 'p:tnLst'), 'p:par'), 'p:cTn'), 'p:childTnLst');
	let more = false;
	const result: XmlElement[] = [];
	const at = (list: XmlElement[], sequence: XmlElement): XmlElement | undefined => list.find((item) => starterOf(item) === starterOf(sequence));
	for (const sequence of held) {
		const now = at(made, sequence);
		const own = effectsOf(sequence);
		const extra = own.filter((effect) => isCopied(effect) && [...targetsOf(effect)].every((id) => live.has(id)));
		const starter = starterOf(sequence);
		if (!extra.length || (starter && !live.has(starter))) {
			if (now) result.push(now);
			continue;
		}
		more = true;
		const base = now ?? sequence;
		const plain = at(known, sequence);
		const [before, after] = [plain ? effectsOf(plain) : [], now ? effectsOf(now) : []];
		const pairs = own.filter((effect) => !isCopied(effect) && !isSlot(effect));
		if (pairs.length !== before.length) refuse('OOXML copy of the animations does not match the time tree');
		// An unchanged effect keeps its own text. The copy may already be in the new order.
		const unused = before.map((effect) => {
			const found = pairs.findIndex((mine) => keyOf(mine) === keyOf(effect));
			const alike = found >= 0 ? found : pairs.findIndex((mine) => kindOf(mine) === kindOf(effect));
			if (alike < 0) refuse('OOXML copy of the animations does not match the time tree');
			return { key: keyOf(effect), mine: pairs.splice(alike, 1)[0]! };
		});
		const placed = new Map<XmlElement, XmlElement>();
		const slot = own.find(isSlot);
		const list = after.map((effect) => {
			const key = keyOf(effect);
			const index = unused.findIndex((item) => item.key === key);
			if (index < 0) return effect;
			const { mine } = unused.splice(index, 1)[0]!;
			placed.set(mine, mine);
			return mine;
		});
		// Changed effects take the places of those that are gone, in their order.
		const changed = list.filter((effect) => !placed.has(effect));
		const free = own.filter((effect) => (isSlot(effect) ? effect === slot : !isCopied(effect) && !placed.has(effect)));
		if (slot && changed.length) placed.set(slot, changed[changed.length - 1]!);
		else if (changed.length === free.length) free.forEach((effect, i) => placed.set(effect, changed[i]!));
		let anchor: XmlElement | undefined;
		for (const effect of own) {
			if (!isCopied(effect)) {
				anchor = placed.get(effect) ?? anchor;
				continue;
			}
			if (!extra.includes(effect)) continue;
			list.splice(anchor ? list.indexOf(anchor) + 1 : 0, 0, effect);
			anchor = effect;
		}
		setEffects(base, list);
		result.push(base);
	}
	if (!more) return false;
	for (const sequence of made) if (!at(held, sequence)) result.push(sequence);
	const target = child(child(child(child(timing, 'p:tnLst'), 'p:par'), 'p:cTn'), 'p:childTnLst')!;
	const others = root ? elements(root).filter((node) => node.name !== 'p:seq') : [];
	target.children = [...result, ...others];
	const effects = result.flatMap(effectsOf);
	const used = new Set(effects.flatMap((effect) => [...targetsOf(effect)].map((id) => `${id} ${attribute(child(effect, 'p:cTn')!, 'grpId') ?? 0}`)));
	const builds = (owner: XmlElement): XmlElement[] => elements(child(owner, 'p:bldLst') ?? element('p:bldLst'));
	const idOf = (build: XmlElement): string => `${attribute(build, 'spid')} ${attribute(build, 'grpId') ?? 0}`;
	const kept = [...builds(timing).filter((build) => build.name !== 'p:bldP'), ...builds(next)].filter((build) => used.has(idOf(build)));
	timing.children = [...timing.children.filter((node) => typeof node === 'string' || node.name !== 'p:bldLst'), ...(kept.length ? [element('p:bldLst', {}, kept)] : [])];
	return true;
}

/** Give a copied slide the copy of its animations. `ids` leads from the old shapes to the new ones. */
export function copyTiming(source: PptNode, sheet: PptNode, ids: ReadonlyMap<number, number>): void {
	const live = liveTiming(source);
	if (!live) {
		discard(sheet);
		return;
	}
	const numbers = numbersOf(sheet);
	const moved = new Map([...numbersOf(source)].map(([id, number]) => [number, numbers.get(ids.get(id) ?? 0)]));
	const visit = (node: XmlElement): void => {
		const value = attribute(node, 'spid');
		const next = value === undefined ? undefined : moved.get(Number(value));
		if (next !== undefined) setAttribute(node, 'spid', next);
		elements(node).forEach(visit);
	};
	visit(live.xml.root);
	store(sheet, live);
}
