/**
 * Lays SmartArt out from its layout definition (ECMA-376 part 1, 21.4), as
 * PowerPoint does, and draws its shapes.
 *
 * Layouts that come out otherwise than in PowerPoint are refused with a reason.
 *
 * @module ppt/diagram
 */

import { attribute, child, childrenNamed, type XmlElement } from '../ooxml/xml.js';
import type { Theme } from '../render/theme.js';
import { readLayout, Unlaid } from './definition.js';
import { drawGraphic } from './drawing.js';
import { isProven, layoutId } from './proven.js';
import { isFlat, stockColors, stockLayout, stockStyle } from './stock.js';

export { Unlaid } from './definition.js';

export interface GraphicParts {
	/** Root of the data part. */
	readonly data: XmlElement;
	/** Roots of the definitions; undefined for a built-in one that only its identifier names. */
	readonly layout: XmlElement | undefined;
	readonly style: XmlElement | undefined;
	readonly colors: XmlElement | undefined;
	readonly theme: Theme;
	/** Size in EMU. */
	readonly width: number;
	readonly height: number;
	/** Whether PowerPoint has a layout with an identifier. */
	readonly isBuiltIn: (layout: string) => boolean;
}
/** Shapes of the drawing part. `proven` is false for a layout that was never compared with PowerPoint. */
export function layOutGraphic({ data, layout, style, colors, theme, width, height, isBuiltIn }: GraphicParts): { readonly shapes: XmlElement[]; readonly proven: boolean } {
	const points = childrenNamed(child(data, 'dgm:ptLst') ?? data, 'dgm:pt');
	const start = child(points.find((point) => attribute(point, 'type') === 'doc'), 'dgm:prSet');
	const name = (key: string): string => (start && attribute(start, key)) ?? '';
	const id = layoutId(name('loTypeId'));
	const proven = isProven(id);
	if (!proven && isBuiltIn(id)) throw new Unlaid('Layout is not laid out here as PowerPoint does');
	for (const part of ['dgm:bg', 'dgm:whole']) if (child(data, part)?.children.length) throw new Unlaid('SmartArt has a background of its own');
	if (!layout && isFlat(id)) {
		const root = attribute(points.find((point) => attribute(point, 'type') === 'doc') ?? data, 'modelId');
		const links = childrenNamed(child(data, 'dgm:cxnLst') ?? data, 'dgm:cxn').filter((link) => (attribute(link, 'type') ?? 'parOf') === 'parOf');
		if (links.some((link) => attribute(link, 'srcId') !== root)) unknown('layout');
	}
	const shapes = drawGraphic({
		data, theme, width, height,
		layout: layout ? readLayout(layout) : (stockLayout(id) ?? unknown('layout')),
		style: style ?? stockStyle(name('qsTypeId')) ?? unknown('style'),
		colors: colors ?? stockColors(name('csTypeId')) ?? unknown('colours'),
	});
	return { shapes, proven };
}
function unknown(what: string): never {
	throw new Unlaid(`PowerPoint has not stored the ${what} of the SmartArt in the file yet`);
}
