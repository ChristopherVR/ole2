/**
 * Slide transitions and slide show timing ([MS-PPT] 2.6.6).
 *
 * @module ppt/edit/transitions
 */

import { RT } from '../record-types.js';
import { addSoundData, readSound, releaseSound } from './objects.js';
import { atom, childOf, patched, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { refuse } from './text-body.js';

const RT_SHOW_INFO = 0x03f9;
const AT = { time: 0, sound: 4, direction: 8, effect: 9, flags: 10, speed: 12 } as const;
const FLAG = { manual: 0x0001, hidden: 0x0004, sound: 0x0010, loop: 0x0040, stop: 0x0100, auto: 0x0400 } as const;
const MAX_TIME = 86399000;

const EDGES = ['left', 'up', 'right', 'down'] as const;
const CORNERS = ['leftUp', 'rightUp', 'leftDown', 'rightDown'] as const;
const ORIENTATIONS = ['horizontal', 'vertical'] as const;
const NONE = [] as const;
export type PptTransitionDirection =
	| (typeof EDGES)[number]
	| (typeof CORNERS)[number]
	| (typeof ORIENTATIONS)[number]
	| 'out'
	| 'in'
	| 'horizontalOut'
	| 'horizontalIn'
	| 'verticalOut'
	| 'verticalIn';
/** Effect number and the directions it takes, by their stored number. */
const EFFECTS = {
	random: [1, NONE],
	blinds: [2, ['vertical', 'horizontal']],
	checkerboard: [3, ORIENTATIONS],
	cover: [4, [...EDGES, ...CORNERS]],
	dissolve: [5, NONE],
	fadeThroughBlack: [6, NONE],
	uncover: [7, [...EDGES, ...CORNERS]],
	randomBars: [8, ORIENTATIONS],
	strips: [9, [undefined, undefined, undefined, undefined, ...CORNERS]],
	wipe: [10, EDGES],
	box: [11, ['out', 'in']],
	split: [13, ['horizontalOut', 'horizontalIn', 'verticalOut', 'verticalIn']],
	diamond: [17, NONE],
	plus: [18, NONE],
	wedge: [19, NONE],
	push: [20, EDGES],
	comb: [21, ORIENTATIONS],
	newsflash: [22, NONE],
	fade: [23, NONE],
	wheel: [26, NONE],
	circle: [27, NONE],
} as const satisfies Record<string, readonly [number, ReadonlyArray<PptTransitionDirection | undefined>]>;
export type PptTransitionEffect = keyof typeof EFFECTS | 'none' | 'cutThroughBlack';
const SPEEDS = ['slow', 'medium', 'fast'] as const;
const SPOKES = [1, 2, 3, 4, 8];

export interface PptTransition {
	/** 'other' for an effect number this version does not know. */
	readonly effect: PptTransitionEffect | 'other';
	readonly direction?: PptTransitionDirection;
	/** Spokes of the 'wheel' effect. */
	readonly spokes?: number;
	readonly speed: (typeof SPEEDS)[number];
	readonly advanceOnClick: boolean;
	/** Milliseconds until the show moves on by itself; undefined when it waits. */
	readonly advanceAfterMs?: number;
	/** Whether a sound starts with the transition. */
	readonly sound: boolean;
	/** Present when that sound repeats until another one starts. */
	readonly soundLoops?: true;
	/** Present when the transition ends the sound that is playing. */
	readonly stopsSound?: true;
}
export interface PptTransitionSound {
	/** WAV file. */
	readonly data: Uint8Array;
	readonly name?: string;
	/** Repeat until another sound starts. */
	readonly loop?: boolean;
}
export interface PptTransitionChange {
	/** 'none' removes the effect; timing stays. */
	readonly effect?: PptTransitionEffect;
	readonly direction?: PptTransitionDirection;
	readonly spokes?: number;
	readonly speed?: PptTransition['speed'];
	readonly advanceOnClick?: boolean;
	readonly advanceAfterMs?: number | null;
	/** A sound to play, 'stop' to end the one that is playing, or `null` for neither. */
	readonly sound?: PptTransitionSound | 'stop' | null;
}

const infoOf = (slide: PptNode): PptNode | undefined => {
	const node = childOf(slide, RT_SHOW_INFO);
	return (node?.data?.length ?? 0) >= 16 ? node : undefined;
};
export function readTransition(slide: PptNode): PptTransition {
	const node = infoOf(slide);
	if (!node) return Object.freeze({ effect: 'none', speed: 'medium', advanceOnClick: true, sound: false });
	const view = viewOf(node.data!);
	const type = view.getUint8(AT.effect);
	const way = view.getUint8(AT.direction);
	const flags = view.getUint16(AT.flags, true);
	const name = (Object.keys(EFFECTS) as Array<keyof typeof EFFECTS>).find((key) => EFFECTS[key][0] === type);
	const directions: ReadonlyArray<PptTransitionDirection | undefined> = name ? EFFECTS[name][1] : [];
	const direction = directions[way];
	return Object.freeze({
		effect: type === 0 ? (way === 1 ? 'cutThroughBlack' : 'none') : (name ?? 'other'),
		...(direction ? { direction } : {}),
		...(name === 'wheel' ? { spokes: way } : {}),
		speed: SPEEDS[view.getUint8(AT.speed)] ?? 'medium',
		advanceOnClick: (flags & FLAG.manual) !== 0,
		...(flags & FLAG.auto ? { advanceAfterMs: view.getInt32(AT.time, true) } : {}),
		sound: (flags & FLAG.sound) !== 0,
		...((flags & (FLAG.sound | FLAG.loop)) === (FLAG.sound | FLAG.loop) ? { soundLoops: true } : {}),
		...(flags & FLAG.stop ? { stopsSound: true } : {}),
	});
}

function editInfo(slide: PptNode): PptNode {
	const existing = childOf(slide, RT_SHOW_INFO);
	if (existing) return infoOf(slide) ?? refuse('Slide has unreadable slide show settings');
	const node = atom(RT_SHOW_INFO, new Uint8Array(16));
	patched(node, (view) => {
		view.setUint16(AT.flags, FLAG.manual, true);
		view.setUint8(AT.speed, 1);
	});
	slide.children!.splice(slide.children!.findIndex((child) => child.type === RT.SlideAtom) + 1, 0, node);
	return node;
}
const onOff = (value: unknown, what: string): boolean =>
	typeof value === 'boolean' ? value : refuse(`${what} must be true or false`);

/** The embedded sound a transition plays. */
export function transitionSound(document: PptNode, slide: PptNode): PptTransitionSound | undefined {
	const view = viewOf(infoOf(slide)?.data ?? new Uint8Array(16));
	const flags = view.getUint16(AT.flags, true);
	const sound = flags & FLAG.sound ? readSound(document, view.getUint32(AT.sound, true)) : undefined;
	return sound && Object.freeze({ ...sound, loop: (flags & FLAG.loop) !== 0 });
}
function writeSound(session: EditSession, slide: PptNode, sound: NonNullable<PptTransitionChange['sound']> | null): void {
	if (sound !== null && sound !== 'stop' && (typeof sound !== 'object' || !(sound.data instanceof Uint8Array))) refuse("Transition sound must be a WAV file, 'stop' or null");
	const loop = sound !== null && typeof sound === 'object' && onOff(sound.loop ?? false, 'Sound loop');
	const id = sound !== null && typeof sound === 'object' ? addSoundData(session, sound.data, sound.name ?? 'sound.wav').id : 0;
	const node = editInfo(slide);
	const old = viewOf(node.data!).getUint32(AT.sound, true);
	patched(node, (view) => {
		const flags = view.getUint16(AT.flags, true) & ~(FLAG.sound | FLAG.loop | FLAG.stop);
		view.setUint32(AT.sound, id, true);
		view.setUint16(AT.flags, flags | (id ? FLAG.sound : 0) | (loop ? FLAG.loop : 0) | (sound === 'stop' ? FLAG.stop : 0), true);
	});
	releaseSound(session, old);
}

export function writeTransition(session: EditSession, slide: PptNode, change: PptTransitionChange): void {
	const { effect, direction, spokes, speed, advanceOnClick, advanceAfterMs } = change;
	const old = readTransition(slide);
	const name = effect ?? old.effect;
	const own = name in EFFECTS && Object.hasOwn(EFFECTS, name) ? EFFECTS[name as keyof typeof EFFECTS] : undefined;
	if (!own && name !== 'none' && name !== 'cutThroughBlack' && (effect !== undefined || name !== 'other')) refuse('Unknown transition effect');
	const directions: ReadonlyArray<PptTransitionDirection | undefined> = own?.[1] ?? [];
	let way: number | undefined;
	if (direction !== undefined) {
		way = directions.indexOf(direction);
		if (way < 0) refuse(`Transition ${name} does not have that direction`);
	} else if (effect !== undefined && effect !== old.effect)
		way = effect === 'cutThroughBlack' ? 1 : effect === 'wheel' ? 4 : Math.max(0, directions.findIndex((item) => item !== undefined));
	if (spokes !== undefined) {
		if (name !== 'wheel') refuse('Only the wheel transition has spokes');
		if (!SPOKES.includes(spokes)) refuse('A wheel has 1, 2, 3, 4 or 8 spokes');
		way = spokes;
	}
	const pace = speed === undefined ? undefined : SPEEDS.indexOf(speed);
	if (pace !== undefined && pace < 0) refuse('Unknown transition speed');
	if (advanceAfterMs !== undefined && advanceAfterMs !== null && !(Number.isInteger(advanceAfterMs) && advanceAfterMs >= 0 && advanceAfterMs <= MAX_TIME))
		refuse('Slide time must be 0 to 86399000 milliseconds');
	const click = advanceOnClick === undefined ? undefined : onOff(advanceOnClick, 'Advance on click');
	patched(editInfo(slide), (view) => {
		let flags = view.getUint16(AT.flags, true);
		const set = (bit: number, on: boolean): void => {
			flags = on ? flags | bit : flags & ~bit;
		};
		if (effect !== undefined) view.setUint8(AT.effect, own?.[0] ?? 0);
		if (way !== undefined) view.setUint8(AT.direction, way);
		if (pace !== undefined) view.setUint8(AT.speed, pace);
		if (click !== undefined) set(FLAG.manual, click);
		if (advanceAfterMs !== undefined) {
			set(FLAG.auto, advanceAfterMs !== null);
			view.setInt32(AT.time, advanceAfterMs ?? 0, true);
		}
		view.setUint16(AT.flags, flags, true);
	});
	if (change.sound !== undefined) writeSound(session, slide, change.sound);
}
export function isHidden(slide: PptNode): boolean {
	const node = infoOf(slide);
	return node !== undefined && (viewOf(node.data!).getUint16(AT.flags, true) & FLAG.hidden) !== 0;
}
export function setHidden(slide: PptNode, hidden: boolean): void {
	const on = onOff(hidden, 'Hidden');
	if (on === isHidden(slide)) return;
	patched(editInfo(slide), (view) => {
		const flags = view.getUint16(AT.flags, true);
		view.setUint16(AT.flags, on ? flags | FLAG.hidden : flags & ~FLAG.hidden, true);
	});
}
