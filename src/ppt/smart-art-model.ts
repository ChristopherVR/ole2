/**
 * Handle for SmartArt on a slide.
 *
 * @module ppt/smart-art-model
 */

import type { PptShape } from '../ppt-document.js';
import type { PptSmartArtInfo, PptSmartArtNode } from './ooxml/smart-art.js';

export type { PptSmartArtNode } from './ooxml/smart-art.js';

export interface SmartArtHost {
	read: () => PptSmartArtInfo;
	write: (id: string, text: string) => void;
}
/** The nodes, layout, style and colours of SmartArt, which only the OOXML copy of its shape holds. */
export class PptSmartArt {
	/** The shape that shows the graphic. */
	readonly shape: PptShape;
	readonly #host: SmartArtHost;
	constructor(shape: PptShape, host: SmartArtHost) {
		this.shape = shape;
		this.#host = host;
		Object.freeze(this);
	}
	/** Identifier of the layout, such as 'urn:microsoft.com/office/officeart/2005/8/layout/cycle4'. */
	get layout(): string {
		return this.#host.read().layout;
	}
	/** Identifier of the style. */
	get style(): string {
		return this.#host.read().style;
	}
	/** Identifier of the colours. */
	get colors(): string {
		return this.#host.read().colors;
	}
	/** Nodes in reading order, each before the ones below it. */
	get nodes(): readonly PptSmartArtNode[] {
		return this.#host.read().nodes;
	}
	/**
	 * Give a node another text. Needs `ooxmlMirror: 'update'`. PowerPoint lays the graphic
	 * out again; the picture for other programs is drawn here, without shadows and bevels.
	 */
	setText(id: string, text: string): void {
		this.#host.write(id, text);
	}
}
