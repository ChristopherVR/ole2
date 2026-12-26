/**
 * Keeps OOXML copies in step: compares each edited shape with its records before
 * the edit and repeats the difference in the copy. What a copy cannot follow is
 * refused, so that both always describe the same shape.
 *
 * @module ppt/ooxml/sync
 */

import { OA, RT } from '../record-types.js';
import { readShapeLink, type PptLinkTrigger } from '../edit/links.js';
import type { PptPackage } from '../edit/persist-package.js';
import { readPicture } from '../edit/pictures.js';
import { childOf, childrenOf, encodeNode, type PptNode } from '../edit/record-node.js';
import { EditSession } from '../edit/session.js';
import { readFill, readLine, type PptFillChange, type PptLineChange } from '../edit/shape-format.js';
import { adjustmentProps, readAdjustments } from '../edit/shape-insert.js';
import { presetName } from '../edit/shape-presets.js';
import { getProp, getTextProp, hasMirror, PROP, propertyTexts, removeMirror, setProps } from '../edit/shape-props.js';
import { isTable } from '../edit/tables.js';
import { FSP, fspOf, isSideways, ownFrame, placementOf, rotationOf, shapeFlags, shapeIdOf, shapesOf, type FoundShape, type Rect } from '../edit/shape-tree.js';
import { refuse, TextBody } from '../edit/text-body.js';
import { readFillXml } from './drawing-xml.js';
import { geometryXml, presetOf, readPreset } from './geometry-xml.js';
import { scaleDrawing } from './smart-art.js';
import { syncTable } from './table-copy.js';
import { copyOf, guarded, isStandIn, type ShapeCopy } from './shape-copy.js';
import { setAttribute } from './xml.js';

/** Property tables and scheme that apply to a shape, as the document model resolves them. */
export type Lineage = (found: FoundShape, persistId: number) => { chain: readonly PptNode[]; scheme?: readonly string[] };

const TRIGGERS: readonly PptLinkTrigger[] = ['click', 'hover'];
/** Links between shapes and the copy itself say nothing about the look. */
const NEUTRAL: ReadonlySet<number> = new Set([PROP.metroBlob, PROP.textId, PROP.nextShape]);
const same = (a: PptNode | undefined, b: PptNode | undefined): boolean => {
	if (!a || !b) return a === b;
	const [x, y] = [encodeNode(a), encodeNode(b)];
	return x.length === y.length && x.every((value, i) => value === y[i]);
};
/** Properties whose stored value differs. */
export function changedProps(before: PptNode, after: PptNode): number[] {
	const [old, now] = [propertyTexts(before), propertyTexts(after)];
	return [...new Set([...old.keys(), ...now.keys()])].filter((id) => !NEUTRAL.has(id) && old.get(id) !== now.get(id));
}
const within = (id: number, first: number, last: number): boolean => id >= first && id <= last;
export const isFill = (id: number): boolean => within(id, PROP.fillType, PROP.fillFlags);
/** Outline and adjustments of a shape. */
const isGeometry = (id: number): boolean => within(id, 320, 382);
const isLine = (id: number): boolean => within(id, PROP.lineColor, PROP.lineFlags);

/** Bring the copies of every edited shape in step. `before` holds the records as they were. */
export function syncCopies(session: EditSession, before: PptPackage, lineage: Lineage): void {
	const past = new EditSession(before, false);
	/**
	 * A table and all of its cells. Each cell has a checksum of its own, and PowerPoint shows the
	 * binary table when one is wrong or empty. It takes the copy where a cell has none at all.
	 */
	const syncWhole = (was: FoundShape, found: FoundShape, persistId: number): void => {
		if (!same(was.shape, found.shape)) syncShape(session, before, was, found, (item) => lineage(item, persistId));
		const content = ({ unit }: FoundShape): PptNode => ({ ...unit, children: unit.children!.slice(1) });
		const copy = copyOf(found.shape);
		if (!copy || copy.kind === 'checksum' || same(content(was), content(found))) return;
		if (copy.kind !== 'table') refuse('OOXML copy does not hold the table');
		guarded(() => {
			syncTable({ session: past, found: was }, { session, found }, persistId, copy, lineage);
			copy.store(found.shape, true);
		});
		const old = new Map(was.unit.children!.filter((node) => node.type === OA.SpContainer).map((node) => [shapeIdOf(node), node]));
		for (const member of found.unit.children!.slice(1)) if (hasMirror(member) && !same(member, old.get(shapeIdOf(member)))) removeMirror(member);
	};
	for (const [persistId, node] of session.changes) {
		if (!before.directory.has(persistId) || !SHEETS.has(node.type) || !node.children) continue;
		const now = [...shapesOf(node)];
		if (!now.some((found) => hasMirror(found.shape))) continue;
		const old = new Map([...shapesOf(before.object(persistId))].map((found) => [shapeIdOf(found.shape), found]));
		for (const found of now) {
			const was = old.get(shapeIdOf(found.shape));
			if (was && isTable(found.shape) && hasMirror(found.shape)) {
				if (!same(was.unit, found.unit)) syncWhole(was, found, persistId);
				continue;
			}
			// A round gradient and a rectangular one have the same records.
			if (was && same(was.shape, found.shape) && !session.gradients.has(found.shape)) continue;
			const owner = found.groups.find((group) => hasMirror(group));
			// The table has taken the changes of its cells already.
			if (owner && isTable(owner)) continue;
			const copy = owner && copyOf(owner);
			if (owner && copy && copy.kind !== 'checksum' && copy.kind !== 'group') {
				if (!was) refuse('A shape kept as OOXML cannot take another part');
				syncPart(was!, found, owner, copy);
			} else if (was && hasMirror(was.shape) && hasMirror(found.shape)) syncShape(session, before, was, found, (item) => lineage(item, persistId));
		}
	}
}
/** Slides, notes pages and masters, the handout master included. */
const SHEETS: ReadonlySet<number> = new Set([RT.Slide, RT.MainMaster, RT.Notes, 0x0fc9]);

/** The picture and the text box that stand in for a shape can change only in their text and links. */
function syncPart(was: FoundShape, found: FoundShape, owner: PptNode, copy: ShapeCopy): void {
	if (!isStandIn(owner, copy)) refuse(`A ${copy.kind} kept as OOXML can only change as a whole`);
	const rest = ({ shape }: FoundShape): PptNode => ({ ...shape, children: shape.children!.filter((node) => node.type !== OA.ClientTextbox && node.type !== OA.ClientData) });
	if (!same(rest(was), rest(found))) refuse('Part of a shape kept as OOXML; edit the group that has its name');
	if (copyText(was.shape, found.shape, copy)) guarded(() => copy.store(owner, false));
}

/** Text in the records of a shape itself. */
function ownText(shape: PptNode): string | undefined {
	const box = childOf(shape, OA.ClientTextbox);
	const headers = box?.children ? childrenOf(box, RT.TextHeaderAtom) : [];
	return box && headers.length === 1 ? new TextBody(box, headers[0]!).text : undefined;
}
/**
 * PowerPoint takes text and its format from the binary records, whatever the copy
 * says. The words go into the copy too, for readers that look only there.
 */
function copyText(was: PptNode, shape: PptNode, copy: ShapeCopy): boolean {
	const text = ownText(shape);
	if (text === undefined || text === ownText(was) || copy.text === undefined || /[\0-\x08\x0c\x0e-\x1f\ufffe\uffff]/.test(text)) return false;
	guarded(() => copy.setText(text));
	return true;
}

function syncShape(session: EditSession, before: PptPackage, was: FoundShape, found: FoundShape, lineage: (found: FoundShape) => ReturnType<Lineage>): void {
	const { shape } = found;
	const copy = copyOf(shape);
	if (!copy || copy.kind === 'checksum') return;
	const standIn = isStandIn(shape, copy);
	let edited = false;
	let release = false;
	const change = (covered: boolean, apply: () => void): void => {
		apply();
		edited = true;
		release ||= covered;
	};

	const [from, to] = [placementOf(was)?.frame, placementOf(found)?.frame];
	if (from && to && (from.x !== to.x || from.y !== to.y || from.width !== to.width || from.height !== to.height)) change(false, () => {
		if (copy.kind === 'smartArt' && from.width && from.height) guarded(() => scaleDrawing(copy, to.width / from.width, to.height / from.height));
		copy.moveFrame(from, to);
	});

	const flips = shapeFlags(was.shape) ^ shapeFlags(shape);
	const props = changedProps(was.shape, shape);
	if (fspOf(was.shape).instance !== fspOf(shape).instance || props.some(isGeometry)) {
		if (standIn || copy.kind !== 'shape') refuse(`The OOXML copy of a ${copy.kind} cannot take another outline`);
		change(true, () => copy.setGeometry(geometryXml(shape, ownFrame(shape) ?? refuse('PPT shape has no decoded anchor'), readPreset(copy.properties))));
	} else if (!standIn && copy.kind === 'shape' && from && to && (from.width !== to.width || from.height !== to.height)) keepOutline(shape, copy, to);
	if (props.includes(PROP.rotation) || flips & (FSP.flipH | FSP.flipV)) {
		if (!standIn && !['shape', 'connector', 'picture'].includes(copy.kind)) refuse(`A ${copy.kind} kept as OOXML cannot be turned`);
		if (standIn && found.groups.length && isSideways(rotationOf(shape))) refuse('A shape kept as OOXML inside a group cannot be turned to its side');
		change(true, () => turn(copy, was.shape, shape, standIn));
	}
	for (const id of props) {
		if (id === PROP.name || id === PROP.description) change(false, () => setAttribute(copy.identity, id === PROP.name ? 'name' : 'descr', getTextProp(shape, id) ?? (id === PROP.name ? '' : undefined)));
		else if (id === PROP.pictureIndex && copy.kind === 'picture') change(true, () => copy.setPicture(storedPicture(session, shape, id)));
		else if (id === PROP.tableRowHeights && copy.kind === 'table') continue;
		else if (id !== PROP.rotation && !isFill(id) && !isLine(id) && !isGeometry(id)) refuse(`OOXML copy cannot follow this change (property ${id})`);
	}
	if (props.some(isFill) || session.gradients.has(shape)) {
		plain(copy, standIn);
		change(true, () => {
			const next = fillChange(session, found, lineage);
			copy.setFill(next.gradient && !session.gradients.has(shape) && isRound(copy) ? { ...next, gradient: { ...next.gradient, shape: 'circle' } } : next);
		});
	}
	if (props.some(isLine)) {
		plain(copy, standIn);
		const { chain } = lineage(found);
		change(true, () => copy.setLine(lineChange(readLine([was.shape, ...chain.slice(1)]), readLine(chain))));
	}
	for (const trigger of TRIGGERS) {
		const link = readShapeLink(session.document, shape, trigger);
		if (JSON.stringify(link) === JSON.stringify(readShapeLink(before.document, was.shape, trigger))) continue;
		// PowerPoint takes this link from the binary records; other kinds only leave the copy.
		change(false, () => copy.setLink(link?.type === 'url' || link?.type === 'action' ? link : undefined, trigger));
	}
	if (copyText(was.shape, shape, copy)) edited = true;
	if (edited) guarded(() => copy.store(shape, release));
}
/**
 * OOXML measures most adjustments against the shorter side and the binary format against
 * each side, so that a shape of other proportions needs other stored values.
 */
function keepOutline(shape: PptNode, copy: ShapeCopy, { width, height }: Rect): void {
	const preset = presetOf(copy.properties, width, height);
	if (!preset || presetName(fspOf(shape).instance) !== preset.type) return;
	const stored = readAdjustments(shape);
	// A stored default says no more than a missing value.
	const next = preset.adjustments.map((value, i) => (value === undefined && stored[i] === undefined ? undefined : value));
	if (next.some((value, i) => value !== stored[i])) setProps(shape, new Map(adjustmentProps(next)));
}
/** Whether the copy has a round gradient, which the records show as a rectangular one. */
export const isRound = (copy: ShapeCopy): boolean => readFillXml(copy.properties, undefined).gradient?.shape === 'circle';
function plain(copy: ShapeCopy, standIn: boolean): void {
	if (standIn || !['shape', 'connector', 'picture'].includes(copy.kind)) refuse(`A ${copy.kind} kept as OOXML has no fill or line in its binary records`);
}
/**
 * A stand-in is drawn as the shape already looks, so its own angle counts from
 * the one in the copy; one flip mirrors that angle.
 */
function turn(copy: ShapeCopy, was: PptNode, shape: PptNode, standIn: boolean): void {
	const flips = shapeFlags(was) ^ shapeFlags(shape);
	const angle = rotationOf(shape);
	if (!standIn) {
		copy.setOrientation(angle, (shapeFlags(shape) & FSP.flipH) !== 0, (shapeFlags(shape) & FSP.flipV) !== 0);
		return;
	}
	const { rotation, flipH, flipV } = copy.orientation;
	const once = ((flips & FSP.flipH) !== 0) !== ((flips & FSP.flipV) !== 0);
	const offset = rotation - rotationOf(was);
	const next = (((angle + (once ? -offset : offset)) % 360) + 360) % 360;
	copy.setOrientation(next, flipH !== ((flips & FSP.flipH) !== 0), flipV !== ((flips & FSP.flipV) !== 0));
}
function storedPicture(session: EditSession, shape: PptNode, id: number): Uint8Array {
	const picture = readPicture(session.document, session.pictures, getProp(shape, id) ?? 0);
	return picture?.data ?? refuse('OOXML copy cannot hold a picture that is not stored');
}
/** The fill as it is now, stated in full. */
export function fillChange(session: EditSession, found: FoundShape, lineage: (found: FoundShape) => ReturnType<Lineage>): PptFillChange {
	const { chain } = lineage(found);
	const { visible, type, color, backColor, opacity, gradient, pattern } = readFill(chain, undefined, { document: session.document, pictures: session.pictures });
	if (!visible) return { visible };
	const front = (): NonNullable<typeof color> => color ?? refuse('OOXML copy cannot follow a computed colour');
	if (type === 'solid') return { type, color: front(), opacity };
	if (type === 'gradient' && gradient) {
		// The end colour takes the opacity and the start colour that of the background.
		const start = (getProp(found.shape, PROP.fillBackOpacity) ?? 65536) / 65536;
		if (start < 1) refuse('OOXML copy cannot follow a gradient that starts transparent');
		return { gradient: session.gradients.get(found.shape) === 'circle' ? { ...gradient, shape: 'circle' } : gradient, opacity };
	}
	if (type === 'pattern' && pattern) return { pattern, color: front(), ...(backColor ? { backColor } : {}), opacity };
	if (type === 'picture' || type === 'texture') return { picture: { data: storedPicture(session, found.shape, PROP.fillPicture), tile: type === 'texture' }, opacity };
	return refuse(`OOXML copy cannot follow a ${type} fill of this kind`);
}
function lineChange(old: ReturnType<typeof readLine>, now: ReturnType<typeof readLine>): PptLineChange {
	const differs = (key: keyof typeof old): boolean => JSON.stringify(old[key]) !== JSON.stringify(now[key]);
	if (!now.visible) return { visible: false };
	return {
		...(differs('visible') ? { visible: true } : {}),
		...(differs('color') || differs('visible') ? { color: now.color ?? refuse('OOXML copy cannot follow a computed colour'), opacity: now.opacity } : {}),
		...(differs('opacity') ? { opacity: now.opacity } : {}),
		...(differs('widthPoints') ? { widthPoints: now.widthPoints } : {}),
		...(differs('dash') ? { dash: now.dash } : {}),
		...(differs('start') ? { start: now.start ?? null } : {}),
		...(differs('end') ? { end: now.end ?? null } : {}),
	};
}
