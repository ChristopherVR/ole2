/**
 * Handle for SmartArt on a slide.
 *
 * @module ppt/smart-art-model
 */

import type { PptShape } from '../ppt-document.js';
import type { SmartArtLook } from './ooxml/smart-art-look.js';
import type { NodeEdit, PptSmartArtPlace } from './ooxml/smart-art-nodes.js';
import type { PptSmartArtInfo, PptSmartArtNode } from './ooxml/smart-art.js';

export type { PptSmartArtPlace } from './ooxml/smart-art-nodes.js';
export type { PptSmartArtNode } from './ooxml/smart-art.js';

export interface SmartArtHost {
	read: () => PptSmartArtInfo;
	write: (id: string, text: string) => void;
	/** Returns the identifier of the node that was edited or added. */
	edit: (edit: NodeEdit) => string;
	definition: (look: SmartArtLook) => string;
	define: (look: SmartArtLook, xml: string) => void;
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
	/**
	 * Add a node and return its identifier. Without a place it becomes the last one on the first
	 * level, which is the only way into a graphic without nodes. An assistant shows as one in organisation charts only.
	 *
	 * This and the other changes of the tree need `ooxmlMirror: 'update'`. PowerPoint lays the
	 * graphic out again as after the same change by its user. Other programs see the picture that
	 * `fallbackPicture` gives, or a plain list of the nodes.
	 */
	addNode(text: string, place?: PptSmartArtPlace, { assistant = false }: { assistant?: boolean } = {}): string {
		return this.#host.edit({ kind: 'add', text, place, assistant });
	}
	/** Move a node with everything below it. */
	moveNode(id: string, place: PptSmartArtPlace): void {
		this.#host.edit({ kind: 'move', id, place });
	}
	/** Raise a node by a level: it follows its parent, and the nodes after it on the old level go below it. */
	promoteNode(id: string): void {
		this.#host.edit({ kind: 'promote', id });
	}
	/** Lower a node by a level: it goes below the node before it. Nodes below it stay on their level. */
	demoteNode(id: string): void {
		this.#host.edit({ kind: 'demote', id });
	}
	/** Remove a node. The first node below it takes its place, with the others below that one. */
	removeNode(id: string): void {
		this.#host.edit({ kind: 'remove', id });
	}
	/** Definition of the style as XML (`dgm:styleDef`), for use in another graphic. */
	get styleDefinition(): string {
		return this.#host.definition('style');
	}
	/** Definition of the colours as XML (`dgm:colorsDef`), for use in another graphic. */
	get colorDefinition(): string {
		return this.#host.definition('colors');
	}
	/** Give the graphic another style. PowerPoint applies it; the picture for other programs stays unless `fallbackPicture` gives one. */
	setStyleDefinition(xml: string): void {
		this.#host.define('style', xml);
	}
	/** Give the graphic other colours. PowerPoint applies them; the picture for other programs stays unless `fallbackPicture` gives one. */
	setColorDefinition(xml: string): void {
		this.#host.define('colors', xml);
	}
}
