/**
 * Handle for the embedded or linked object that a shape shows.
 *
 * @module ppt/object-model
 */

import type { PptShape } from '../ppt-document.js';
import type { ObjectInfo, PptObjectFile, PptObjectKind } from './edit/objects.js';

export type { PptObjectFile, PptObjectKind } from './edit/objects.js';

export interface ObjectHost {
	info: () => ObjectInfo;
	file: () => PptObjectFile | undefined;
	setPath: (path: string) => void;
	replace: (data: Uint8Array, options: PptObjectReplaceOptions) => void;
}
export interface PptObjectReplaceOptions {
	/** New file name, for a packaged file or a sound. */
	readonly name?: string;
	/** Picture to show for the new content; without it the old picture stays until the object is opened. */
	readonly preview?: Uint8Array;
}

export class PptObject {
	/** The shape that shows the object. Its picture is the preview; delete the shape to remove the object. */
	readonly shape: PptShape;
	readonly #host: ObjectHost;
	constructor(shape: PptShape, host: ObjectHost) {
		this.shape = shape;
		this.#host = host;
		Object.freeze(this);
	}
	get kind(): PptObjectKind {
		return this.#host.info().kind;
	}
	/** Application class such as 'Excel.Sheet.12', 'Excel.Chart.8' or 'Package'. */
	get progId(): string | undefined {
		return this.#host.info().progId;
	}
	/** The application's own name for this kind of object. */
	get typeName(): string | undefined {
		return this.#host.info().typeName;
	}
	/** Whether the application is asked to draw an icon instead of the content. */
	get showAsIcon(): boolean {
		return this.#host.info().showAsIcon;
	}
	/** File of a linked sound or movie. */
	get path(): string | undefined {
		return this.#host.info().path;
	}
	set path(value: string | undefined) {
		this.#host.setPath(value as string);
	}
	/**
	 * The embedded file. For an Excel chart or a binary Office document it is a
	 * compound file that `parseXls`, `parseDoc` or `parsePpt` can open.
	 */
	get file(): PptObjectFile | undefined {
		return this.#host.file();
	}
	/** Replace the embedded file with one of the same kind. */
	replace(data: Uint8Array, options: PptObjectReplaceOptions = {}): void {
		this.#host.replace(data, options);
	}
}
