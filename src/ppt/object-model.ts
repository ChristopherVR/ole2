/**
 * Handle for the embedded or linked object that a shape shows.
 *
 * @module ppt/object-model
 */

import type { PptShape } from '../ppt-document.js';
import type { PptControl, PptControlChange } from './edit/form-controls.js';
import type { PptPlayback, PptPlaybackChange } from './edit/media.js';
import type { ObjectInfo, PptObjectFile, PptObjectKind, PptControlState, PptControlStreams } from './edit/objects.js';

export type { PptMediaStart, PptPlayback, PptPlaybackChange } from './edit/media.js';
export type { PptControlFont, PptControlTextAlign } from './edit/control-font.js';
export type { PptControl, PptControlChange, PptControlPictureAlign, PptControlPicturePosition, PptControlPictureSizeMode, PptControlType } from './edit/form-controls.js';
export type { PptControlState, PptControlStreams, PptObjectFile, PptObjectKind } from './edit/objects.js';

export interface ObjectHost {
	info: () => ObjectInfo;
	file: () => PptObjectFile | undefined;
	setPath: (path: string) => void;
	replace: (data: Uint8Array, options: PptObjectReplaceOptions) => void;
	playback: () => PptPlayback | undefined;
	setPlayback: (change: PptPlaybackChange) => void;
	control: () => PptControl | undefined;
	setControl: (change: PptControlChange, preview: Uint8Array | undefined) => void;
	controlState: () => PptControlState | undefined;
	setControlState: (state: PptControlStreams, preview: Uint8Array | undefined) => void;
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
	/** File of a linked object, sound or movie. */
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
	/** How a sound or movie starts and plays; undefined for other objects. */
	get playback(): PptPlayback | undefined {
		return this.#host.playback();
	}
	/** Values that are left out stay as they are. */
	setPlayback(change: PptPlaybackChange): void {
		this.#host.setPlayback({ ...change });
	}
	/** What a control of Microsoft Forms holds, such as its caption; undefined for other objects. */
	get control(): PptControl | undefined {
		return this.#host.control();
	}
	/** Change a control of Microsoft Forms. Values that are left out stay; the picture is drawn again unless one is given. */
	setControl(change: PptControlChange, options: { readonly preview?: Uint8Array } = {}): void {
		this.#host.setControl({ ...change }, options.preview);
	}
	/** Class and streams of any control, whatever library it is from; undefined for other objects. */
	get controlState(): PptControlState | undefined {
		return this.#host.controlState();
	}
	/** Replace the state of a control of another library with bytes that such a control wrote. Streams that are not named stay. */
	setControlState(state: PptControlStreams, options: { readonly preview?: Uint8Array } = {}): void {
		this.#host.setControlState(state, options.preview);
	}
	/** Replace the embedded file with one of the same kind. */
	replace(data: Uint8Array, options: PptObjectReplaceOptions = {}): void {
		this.#host.replace(data, options);
	}
}
