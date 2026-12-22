/**
 * Text styles. A style stores all properties that hold for it and, when it is
 * based on another style, separately those it states itself. A change is worked
 * into the styles based on the changed one too.
 *
 * @module pub/edit-styles
 */

import { encodeFields, numberOf, sameBytes, withField, wordField, type PubField } from './fields.js';
import { withoutLayout } from './layout.js';
import type { PubQuill } from './quill.js';
import { refusePub } from './refusal.js';
import {
	applyChanges,
	characterChanges,
	mergeFields,
	neutralField,
	paragraphChanges,
	readStoredStyles,
	styleIndexOf,
	styleName,
	TextTableEditor,
	writeStoredStyles,
	type PubCharacterChange,
	type PubParagraphChange,
	type StoredStyle,
} from './text-format.js';

export interface PubStyleChange {
	/** Changes to the font; `null` takes a property back to that of the base style. */
	readonly character?: PubCharacterChange;
	readonly paragraph?: Omit<PubParagraphChange, 'styleName'>;
	/** Style this one is based on, or `null` for none. */
	readonly basedOn?: string | null;
	/** Style of the paragraph that follows. */
	readonly next?: string;
}
type Scheme = readonly (string | undefined)[];
type Changes = ReadonlyMap<number, PubField | undefined>;

const MAX_STYLES = 4000;
/** Publisher refuses longer names and shows only this much of them. */
const NAME_LENGTH = 31;
const PARAGRAPH_STYLE = 0x19;

export function styleIndex(styles: readonly StoredStyle[], name: string): number {
	const index = styles.findIndex((style) => styleName(style) === name);
	return index < 0 ? refusePub('The publication has no text style with this name') : index;
}
function checkName(styles: readonly StoredStyle[], name: string): string {
	if (typeof name !== 'string' || !name.trim() || name.length > NAME_LENGTH || /\p{Cc}/u.test(name)) refusePub(`A style name must have 1 to ${NAME_LENGTH} characters`);
	const wanted = name.toLowerCase();
	if (styles.some((style) => styleName(style).toLowerCase() === wanted)) refusePub('The publication already has a text style with this name');
	return name;
}
/** Apply changes without the empty field that text runs start with. */
const changed = (fields: readonly PubField[], changes: Changes): PubField[] => applyChanges(fields, changes).slice(1);
const difference = (fields: readonly PubField[], base: readonly PubField[]): PubField[] =>
	fields.filter((field) => {
		const other = base.find((item) => item.id === field.id);
		return !other || !sameBytes(encodeFields([field]), encodeFields([other]));
	});
const statesNothing = { ownCharacter: [], ownParagraph: [] } as const;

/** Work a style into every style based on it. */
function cascade(styles: StoredStyle[], changedIndex: number): void {
	const queue = [changedIndex];
	const seen = new Set(queue);
	while (queue.length) {
		const base = queue.pop()!;
		styles.forEach((style, i) => {
			if (style.base !== base || seen.has(i)) return;
			seen.add(i);
			queue.push(i);
			styles[i] = resolved(style, styles[base]!);
		});
	}
}
const resolved = (style: StoredStyle, base: StoredStyle): StoredStyle => ({
	...style,
	character: mergeFields(base.character, style.ownCharacter),
	paragraph: mergeFields(base.paragraph, style.ownParagraph),
});
/** Base a style on another one so that its look stays the same. */
function rebased(style: StoredStyle, base: number, styles: readonly StoredStyle[]): StoredStyle {
	const parent = styles[base];
	if (!parent) return { ...style, ...statesNothing, base: -1 };
	const own = (fields: readonly PubField[], inherited: readonly PubField[], kind: 'character' | 'paragraph'): PubField[] => {
		const taken = inherited.flatMap((field) => neutralField(field, kind) ?? []);
		return difference(mergeFields(taken, fields), inherited);
	};
	return resolved(
		{ ...style, base, ownCharacter: own(style.character, parent.character, 'character'), ownParagraph: own(style.paragraph, parent.paragraph, 'paragraph') },
		parent,
	);
}
function edited(style: StoredStyle, styles: readonly StoredStyle[], character: Changes, paragraph: Changes): StoredStyle {
	const base = styles[style.base];
	if (!base) return { ...style, character: changed(style.character, character), paragraph: changed(style.paragraph, paragraph) };
	return resolved({ ...style, ownCharacter: changed(style.ownCharacter, character), ownParagraph: changed(style.ownParagraph, paragraph) }, base);
}

function applyStyleChange(quill: PubQuill, styles: StoredStyle[], index: number, change: PubStyleChange, scheme: Scheme): PubQuill {
	if (typeof change !== 'object' || change === null) refusePub('A style change must be an object');
	for (const key of Object.keys(change)) if (!['character', 'paragraph', 'basedOn', 'next'].includes(key)) refusePub(`Unknown text style property ${key}`);
	if (change.paragraph && 'styleName' in change.paragraph) refusePub('A text style cannot apply another one');
	if (change.basedOn !== undefined) {
		const base = change.basedOn === null ? -1 : styleIndex(styles, change.basedOn);
		for (let at = base, steps = 0; at >= 0 && steps <= styles.length; at = styles[at]?.base ?? -1, steps++)
			if (at === index) refusePub('A text style cannot be based on itself');
		styles[index] = rebased(styles[index]!, base, styles);
	}
	if (change.next !== undefined) styles[index] = { ...styles[index]!, next: styleIndex(styles, change.next) };
	const editor = new TextTableEditor(quill, scheme);
	const character = characterChanges(change.character ?? {}, editor);
	const paragraph = paragraphChanges(change.paragraph ?? {}, editor);
	styles[index] = edited(styles[index]!, styles, character, paragraph);
	cascade(styles, index);
	return withoutLayout(writeStoredStyles(editor.quill, styles));
}
export function changeStyle(quill: PubQuill, name: string, change: PubStyleChange, scheme: Scheme): PubQuill {
	const styles = readStoredStyles(quill);
	return applyStyleChange(quill, styles, styleIndex(styles, name), change, scheme);
}
/** A new style starts out like the one it is based on, or like the first style. */
export function addStyle(quill: PubQuill, name: string, change: PubStyleChange, scheme: Scheme): PubQuill {
	const styles = readStoredStyles(quill);
	if (!styles.length) refusePub('The publication has no text styles');
	if (styles.length >= MAX_STYLES) refusePub('The publication has too many text styles');
	const index = styles.length;
	const from = styles[change.basedOn ? styleIndex(styles, change.basedOn) : 0]!;
	const style: StoredStyle = { ...from, ...statesNothing, label: checkName(styles, name), number: 0, base: -1, next: index };
	return applyStyleChange(quill, [...styles, style], index, change, scheme);
}
export function renameStyle(quill: PubQuill, name: string, next: string): PubQuill {
	const styles = readStoredStyles(quill);
	const index = styleIndex(styles, name);
	if (name === next) return quill;
	if (styles[index]!.number) refusePub('A built-in text style cannot be renamed');
	const others = styles.filter((_, i) => i !== index);
	styles[index] = { ...styles[index]!, label: checkName(others, next) };
	return writeStoredStyles(quill, styles);
}
/** Paragraphs of a deleted style take the first style, styles based on it keep their look. */
export function deleteStyle(quill: PubQuill, name: string): PubQuill {
	const styles = readStoredStyles(quill);
	const index = styleIndex(styles, name);
	if (index === 0) refusePub('The first text style cannot be deleted');
	const { base } = styles[index]!;
	const moved = (at: number): number => (at > index ? at - 1 : at);
	const rest = styles
		.map((style) => (style.base === index ? rebased(style, base, styles) : style))
		.map((style, i) => ({ ...style, base: moved(style.base), next: style.next === index ? moved(i) : moved(style.next) }))
		.filter((_, i) => i !== index);
	const paragraphs = quill.paragraphs.map((run) => {
		const at = numberOf(run.fields, PARAGRAPH_STYLE) === undefined ? 0 : styleIndexOf(run.fields);
		if (at < index) return run;
		const field = run.fields.find((item) => item.id === PARAGRAPH_STYLE)!;
		return { ...run, fields: withField(run.fields, PARAGRAPH_STYLE, at === index ? undefined : wordField(PARAGRAPH_STYLE, at - 1, field.type)) };
	});
	return withoutLayout(writeStoredStyles({ ...quill, paragraphs }, rest));
}
