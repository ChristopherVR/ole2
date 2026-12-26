/**
 * The state of a tab strip ([MS-OFORMS] 2.2.9), which also carries the tabs
 * of a MultiPage.
 *
 * @module vba-form-tabs
 */

import { readText, writeText, type TextState } from './ppt/edit/control-font.js';
import { storedPictureSize } from './ppt/edit/control-picture.js';
import { ByteWriter } from './ppt/writer/byte-writer.js';
import { FormReader, malformed, readBlock, writeBlock, type FormField, type FormValues } from './vba-form-block.js';
import type { VbaFormTab } from './vba-form-types.js';
import { checkText, invalid } from './vba-form-values.js';

const TABS: readonly FormField[] = [
	['selected', 0, 4], ['fillColor', 1, 4], ['textColor', 2, 4], ['size', 4, 'pair'], ['captions', 5, 'texts'], ['pointer', 6, 1],
	['orientation', 8, 4], ['style', 9, 4], ['multiRow', 10, 'flag'], ['tabWidth', 11, 4], ['tabHeight', 12, 4], ['noTips', 13, 'flag'],
	['tips', 15, 'texts'], ['names', 17, 'texts'], ['bits', 18, 4], ['newVersion', 19, 'flag'], ['allocated', 20, 4], ['tags', 21, 'texts'],
	['flags', 22, 4], ['accelerators', 23, 'texts'], ['mouseIcon', 24, 2],
];
const VISIBLE = 1;
const ENABLED = 2;
const MAX_TABS = 1024;
/** Flags of a tab strip that stores none. */
export const TAB_BITS = 0x1b;

export interface TabState {
	values: FormValues;
	mouseIcon?: Uint8Array;
	text: TextState;
	flags: number[];
}

export function readTabState(data: Uint8Array): TabState {
	const stream = new FormReader(data);
	const values = readBlock(stream, TABS);
	const state: TabState = { values, text: {}, flags: [] };
	if (values.has('mouseIcon')) state.mouseIcon = stream.take(storedPictureSize(data, stream.at) ?? malformed('a damaged picture')).slice();
	const text = readText(data.subarray(stream.at)) ?? malformed('a damaged font');
	stream.take(text.size);
	state.text = text.state;
	const count = (values.get('flags') as number | undefined) ?? 0;
	if (count > MAX_TABS || count * 4 > stream.left) malformed('too many tabs');
	for (let i = 0; i < count; i++) state.flags.push(stream.number(4));
	return state;
}
export function writeTabState({ values, mouseIcon, text, flags }: TabState): Uint8Array {
	if (mouseIcon) values.set('mouseIcon', 0xffff);
	else values.delete('mouseIcon');
	const w = new ByteWriter().bytes(writeBlock(values, TABS)).bytes(mouseIcon ?? new Uint8Array(0)).bytes(writeText(text));
	for (const flag of flags) w.u32(flag);
	return w.toBytes();
}

export function tabsOf({ values, flags }: TabState): VbaFormTab[] {
	const list = (name: string): readonly string[] => (values.get(name) as readonly string[] | undefined) ?? [];
	return list('captions').map((caption, i) =>
		Object.freeze({
			caption,
			name: list('names')[i] ?? '',
			tip: list('tips')[i] ?? '',
			tag: list('tags')[i] ?? '',
			accelerator: list('accelerators')[i] ?? '',
			visible: ((flags[i] ?? VISIBLE) & VISIBLE) !== 0,
			enabled: ((flags[i] ?? ENABLED) & ENABLED) !== 0,
		}),
	);
}

export function setTabs(state: TabState, tabs: readonly Partial<VbaFormTab>[]): void {
	if (!Array.isArray(tabs) || tabs.length > MAX_TABS) invalid(`tabs must be a list of at most ${MAX_TABS}`);
	const { values } = state;
	const names = tabs.map(({ name }, i) => checkText(name ?? `Tab${i + 1}`, 'Tab name', 40));
	if (new Set(names.map((name) => name.toLowerCase())).size !== names.length || names.includes('')) invalid('Every tab needs a name of its own');
	const texts = (key: 'caption' | 'tip' | 'tag' | 'accelerator', fallback: (i: number) => string): string[] =>
		tabs.map((tab, i) => checkText(tab[key] ?? fallback(i), `Tab ${key}`, key === 'accelerator' ? 1 : 4096));
	const lists: Record<string, string[]> = {
		captions: texts('caption', (i) => names[i]!),
		names,
		tips: texts('tip', () => ''),
		tags: texts('tag', () => ''),
		accelerators: texts('accelerator', () => ''),
	};
	for (const [name, list] of Object.entries(lists))
		if (list.length) values.set(name, list);
		else values.delete(name);
	const flag = (value: unknown, bit: number): number => (value === undefined || value === true ? bit : value === false ? 0 : invalid('A tab is visible and enabled, or not'));
	state.flags = tabs.map(({ visible, enabled }, i) => ((state.flags[i] ?? 0) & ~(VISIBLE | ENABLED)) | flag(visible, VISIBLE) | flag(enabled, ENABLED));
	if (tabs.length) values.set('flags', tabs.length);
	else values.delete('flags');
	values.set('allocated', Math.max((values.get('allocated') as number | undefined) ?? 0, tabs.length));
	const selected = ((values.get('selected') as number | undefined) ?? -1) | 0;
	if (selected >= tabs.length) values.set('selected', (tabs.length - 1) >>> 0);
	// Office shows the first tab of a new strip.
	else if (selected < 0 && tabs.length) values.set('selected', 0);
}

/** State of a new tab strip without tabs. */
export const newTabState = (text: TextState): TabState => ({ values: new Map<string, number | readonly [number, number]>([['size', [0, 0]], ['newVersion', 1]]) as FormValues, text: { ...text }, flags: [] });
