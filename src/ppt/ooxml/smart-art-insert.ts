/**
 * Puts new SmartArt on a slide: a picture with the OOXML copy that newer versions show instead.
 *
 * @module ppt/ooxml/smart-art-insert
 */

import { addStoredPicture } from '../edit/pictures.js';
import type { EditSession } from '../edit/session.js';
import { insertShape } from '../edit/shape-insert.js';
import { getTextProp, PROP, setProps, setTextProp } from '../edit/shape-props.js';
import type { Rect } from '../edit/shape-tree.js';
import { refuse } from '../edit/text-body.js';
import type { Theme } from '../render/theme.js';
import { diagramFile, type PptFallbackPicture } from './redraw.js';
import { guarded, PICTURE_FRAME } from './shape-copy.js';
import { createSmartArt, type PptSmartArtContent } from './smart-art-create.js';
import { layOut } from './smart-art-layout.js';
import { setAttribute } from './xml.js';

interface Setting {
	readonly name: string | undefined;
	readonly description: string | undefined;
	readonly theme: Theme;
	readonly fallback: PptFallbackPicture | undefined;
}
/** Returns the identifier of the shape. */
export function addSmartArt(session: EditSession, sheetId: number, bounds: Rect, content: PptSmartArtContent, { name, description, theme, fallback }: Setting): number {
	if (!session.updateMirrors) refuse("SmartArt exists only in an OOXML copy, which needs ooxmlMirror: 'update'");
	if (!(bounds.width > 0 && bounds.height > 0)) refuse('SmartArt needs a width and a height');
	const { id, shape } = insertShape(session, sheetId, {
		type: PICTURE_FRAME,
		bounds,
		name: name ?? 'Diagram ',
		props: [
			[PROP.pictureFlags, 0x60000],
			[PROP.fillFlags, 0x100000],
			[PROP.lineFlags, 0x80000],
		],
	});
	if (description !== undefined) setTextProp(shape, PROP.description, description);
	guarded(() => {
		const label = getTextProp(shape, PROP.name) ?? '';
		const copy = createSmartArt(id, label, bounds, content);
		if (description !== undefined) setAttribute(copy.identity, 'descr', description);
		layOut(copy, theme);
		const file = diagramFile(label, copy, bounds, theme, fallback) ?? refuse('SmartArt has no picture for other programs');
		setProps(shape, new Map([[PROP.pictureIndex, addStoredPicture(session, file)]]));
		copy.store(shape, true);
	});
	return id;
}
