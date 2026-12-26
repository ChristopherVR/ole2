/**
 * The outline of a shape in DrawingML: a preset with its adjustments, or a path
 * of its own (ECMA-376 part 1, 20.1.9).
 *
 * @module ppt/ooxml/geometry-xml
 */

import { readPath, type PptPathCommand } from '../edit/geometry.js';
import type { PptNode } from '../edit/record-node.js';
import { presetName } from '../edit/shape-presets.js';
import { readAdjustments } from '../edit/shape-insert.js';
import { fspOf, type Rect } from '../edit/shape-tree.js';
import { refuse } from '../edit/text-body.js';
import { drawing } from './drawing-xml.js';
import { binaryPreset, ooxmlPreset, type OoxmlPreset } from './preset-map.js';
import { attribute, child, childrenNamed, element, elements, type XmlElement } from './xml.js';

const EMU_PER_UNIT = 1587.5;
/** Path coordinates that Office reads without rounding trouble. */
const PATH_LIMIT = 0x7fffffff;

export interface PresetGeometry {
	name: string;
	adjustments: ReadonlyMap<string, number>;
}
/** Preset of a:prstGeom, with the adjustments it states. */
export function readPreset(properties: XmlElement | undefined): PresetGeometry | undefined {
	const node = child(properties, 'a:prstGeom');
	const name = node && attribute(node, 'prst');
	if (!name) return undefined;
	const list = child(node, 'a:avLst');
	return {
		name,
		adjustments: new Map(
			(list ? childrenNamed(list, 'a:gd') : []).flatMap((guide) => {
				const value = /^\s*val\s+(-?\d+)\s*$/.exec(attribute(guide, 'fmla') ?? '')?.[1];
				const key = attribute(guide, 'name');
				return key && value ? [[key, Number(value)] as const] : [];
			}),
		),
	};
}
export const presetXml = ({ name, adjustments }: OoxmlPreset): XmlElement =>
	drawing('a:prstGeom', { prst: name }, [element('a:avLst', {}, adjustments.map((item) => element('a:gd', { name: item.name, fmla: `val ${item.value}` })))]);

/** An outline in the units of `frame`. */
export function pathXml(path: readonly PptPathCommand[], frame: Rect): XmlElement {
	const at = (value: number, origin: number): number => Math.min(PATH_LIMIT, Math.max(-PATH_LIMIT, Math.round((value - origin) * EMU_PER_UNIT)));
	const point = (x: number, y: number): XmlElement => element('a:pt', { x: at(x, frame.x), y: at(y, frame.y) });
	const steps = path.map((step): XmlElement => {
		if (step.type === 'close') return element('a:close');
		if (step.type === 'curve') return element('a:cubicBezTo', {}, [point(step.x1, step.y1), point(step.x2, step.y2), point(step.x, step.y)]);
		return element(step.type === 'move' ? 'a:moveTo' : 'a:lnTo', {}, [point(step.x, step.y)]);
	});
	return drawing('a:custGeom', {}, [
		element('a:avLst'),
		element('a:gdLst'),
		element('a:ahLst'),
		element('a:cxnLst'),
		element('a:rect', { l: 0, t: 0, r: 'r', b: 'b' }),
		element('a:pathLst', {}, [element('a:path', { w: at(frame.x + frame.width, frame.x), h: at(frame.y + frame.height, frame.y) }, steps)]),
	]);
}
/**
 * Outline of a binary shape as DrawingML. Settings that the binary format has no
 * place for stay as `current` has them.
 */
export function geometryXml(shape: PptNode, frame: Rect, current?: PresetGeometry): XmlElement {
	const path = readPath(shape, frame);
	return path ? pathXml(path, frame) : presetGeometry(fspOf(shape).instance, readAdjustments(shape), frame, current);
}
/** The same for a preset by its binary type and adjustments. */
export function presetGeometry(type: number, adjustments: readonly (number | undefined)[], { width, height }: { width: number; height: number }, current?: PresetGeometry): XmlElement {
	const preset = ooxmlPreset(type, adjustments, width, height);
	if (!preset) return refuse(`An OOXML copy has no outline like that of the shape type ${presetName(type) ?? type}`);
	for (const item of preset.adjustments) if (item.fixed && current?.name === preset.name) item.value = current.adjustments.get(item.name) ?? item.value;
	return presetXml(preset);
}
/** Type and adjustments that show the outline of a copy in the binary format. */
export function presetOf(properties: XmlElement | undefined, width: number, height: number): { type: string; adjustments: (number | undefined)[] } | undefined {
	const preset = readPreset(properties);
	return preset && binaryPreset(preset.name, preset.adjustments, width, height);
}
/** Replace the outline of p:spPr. */
export function placeGeometry(properties: XmlElement, geometry: XmlElement): void {
	const old = elements(properties).find((item) => item.name === 'a:prstGeom' || item.name === 'a:custGeom');
	const at = old ? properties.children.indexOf(old) : properties.children.findIndex((item) => typeof item !== 'string' && item.name === 'a:xfrm') + 1;
	properties.children.splice(at, old ? 1 : 0, geometry);
}
