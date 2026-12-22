/** Handle of a text style. */

import { changeStyle, deleteStyle, renameStyle, styleIndex, type PubStyleChange } from './edit-styles.js';
import { characterFormat, paragraphFormat, readStoredStyles, styleCharacters, styleName, type PubCharacterFormat, type PubParagraphFormat, type StoredStyle } from './text-format.js';
import type { PubHost } from './text-model.js';

export class PubTextStyle {
	readonly #host: PubHost;
	#name: string;
	/** @internal */
	constructor(host: PubHost, name: string) {
		this.#host = host;
		this.#name = name;
	}
	#styles(): { styles: StoredStyle[]; own: StoredStyle } {
		const styles = readStoredStyles(this.#host.view().quill);
		return { styles, own: styles[styleIndex(styles, this.#name)]! };
	}
	get name(): string {
		return this.#name;
	}
	/** Built-in styles keep their names. */
	set name(value: string) {
		this.#host.edit((session) => {
			session.quill = renameStyle(session.quill, this.#name, value);
		});
		this.#name = value;
	}
	/** True for the styles that every publication starts with. */
	get builtIn(): boolean {
		return this.#styles().own.number !== 0;
	}
	/** Style this one takes everything from that it does not state itself. */
	get basedOn(): string | undefined {
		const { styles, own } = this.#styles();
		const base = styles[own.base];
		return base && styleName(base);
	}
	/** Style of the paragraph that follows. */
	get next(): string | undefined {
		const { styles, own } = this.#styles();
		const next = styles[own.next];
		return next && styleName(next);
	}
	/** Character formatting, with that of the base style. */
	get character(): PubCharacterFormat {
		return characterFormat(styleCharacters(this.#styles().own.character), this.#host.view().tables);
	}
	get paragraph(): PubParagraphFormat {
		return paragraphFormat(this.#styles().own.paragraph, this.#host.view().tables);
	}
	/** Change the style. Styles based on it and all text that uses it follow. */
	change(change: PubStyleChange): void {
		this.#host.edit((session) => {
			session.quill = changeStyle(session.quill, this.#name, change, session.scheme);
		});
	}
	/** Paragraphs that use the style take the first style, `Normal`. */
	delete(): void {
		this.#host.edit((session) => {
			session.quill = deleteStyle(session.quill, this.#name);
		});
	}
}
