/**
 * Sounds and movies on slides: inserting them and choosing how they play.
 *
 * A sound or movie is a picture shape that names an external object. The slide's
 * time tree holds a player node for it and the effects that start it; the
 * object, the action of the shape and its older animation record repeat part
 * of that for earlier versions ([MS-PPT] 2.10.4 and 2.8.15).
 *
 * @module ppt/edit/media
 */

import { EmfCanvas } from '../../chart-picture/emf-canvas.js';
import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { editAnimations, visualTarget, type Timeline } from './animations.js';
import { clientData, externalObjects, insertClientRecord, newExternalId } from './links.js';
import { addSoundData, checkMediaPath, kindOf, objectOf, type PptObjectKind } from './objects.js';
import { addStoredPicture } from './pictures.js';
import { PPT10, readTag } from './prog-tags.js';
import { atom, childOf, container, patched, viewOf, walk, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { insertShape } from './shape-insert.js';
import { PROP } from './shape-props.js';
import { shapeIdOf, type Rect } from './shape-tree.js';
import { refuse } from './text-body.js';
import { condition, float, integer, NODE_TYPE, nodeVariant, startAfter, text, timeNode, TN, VAR, words } from './time-nodes.js';

const RT_VIDEO = 0x1005;
const RT_AVI = 0x1006;
const RT_SOUND_EMBEDDED = 0x100f;
const RT_SOUND_LINKED = 0x1010;
const RT_SOUND_ATOM = 0x1013;
const PICTURE_FRAME = 75;
const FLAG = { loop: 1, rewind: 2 } as const;
const PLAYER = 4;
const MEDIA_CALL = 6;
const FOREVER = 0x7f7fffff;
const FULL_VOLUME = 0.8;
const MAX_SLIDES = 999;

export type PptMediaStart = 'whenClicked' | 'inSequence' | 'automatically';
export interface PptPlayback {
	/** 'whenClicked' plays when the shape is clicked, 'inSequence' at a click in the animation order, 'automatically' after the effect before it. */
	readonly start: PptMediaStart;
	readonly loop: boolean;
	/** Show the shape only while it plays. */
	readonly hideWhenStopped: boolean;
	/** Go back to the first frame at the end. */
	readonly rewind: boolean;
	/** Number of slides after which it stops; undefined when it stops with this slide. */
	readonly stopAfterSlides?: number;
	/** 0 to 1. */
	readonly volume: number;
	readonly muted: boolean;
	/** Whether a movie fills the screen. */
	readonly fullScreen: boolean;
}
export type PptPlaybackChange = { readonly [Key in Exclude<keyof PptPlayback, 'stopAfterSlides'>]?: PptPlayback[Key] } & {
	/** `null` stops it with this slide. */
	readonly stopAfterSlides?: number | null;
};

const MOVIES: readonly PptObjectKind[] = ['movie', 'mciMovie'];
const SOUNDS: readonly PptObjectKind[] = ['sound', 'linkedSound', 'midi', 'cdAudio'];
export const isMediaKind = (kind: PptObjectKind | undefined): boolean => kind !== undefined && (MOVIES.includes(kind) || SOUNDS.includes(kind));
const mediaAtom = (object: PptNode): PptNode | undefined => {
	for (const { node } of walk(object)) if (node.type === RT.ExternalMediaAtom && node.data?.length === 8) return node;
	return undefined;
};
const lengthOf = (object: PptNode): number => {
	const data = childOf(object, RT_SOUND_ATOM)?.data;
	return data && data.length >= 8 ? Math.max(1, viewOf(data).getUint32(4, true)) : 1;
};
const flagOf = (node: PptNode | undefined, id: number): boolean => {
	const data = node && childOf(node, TN.props)?.children?.find((item) => item.instance === id)?.data;
	return data?.[0] === 0 && data[1] === 1;
};
const numberOf = (node: PptNode | undefined, id: number): number | undefined => {
	const data = node && childOf(node, TN.props)?.children?.find((item) => item.instance === id)?.data;
	return data?.length === 5 && data[0] === 2 ? viewOf(data).getFloat32(1, true) : undefined;
};
const infoOf = (shape: PptNode): PptNode | undefined => {
	const client = childOf(shape, OA.ClientData);
	const info = client && childOf(client, 0x1014);
	const data = info && childOf(info, 0x0ff1);
	return data?.data?.length === 28 ? data : undefined;
};

/** Play settings of a sheet without a time tree come from the records of older versions. */
export function readPlayback(session: EditSession, sheetId: number, shape: PptNode): PptPlayback {
	const object = objectOf(session.document, shape);
	if (!object || !isMediaKind(kindOf(object))) refuse('Shape is not a sound or movie');
	const flags = viewOf(mediaAtom(object)?.data ?? new Uint8Array(8)).getUint16(4, true);
	const id = shapeIdOf(shape);
	const records = readTag(session.read(sheetId), PPT10) ?? [];
	const info = infoOf(shape);
	const old = info && viewOf(info.data!);
	let result: PptPlayback = {
		start: old && old.getUint16(4, true) & 0x0100 ? (old.getUint16(4, true) & 0x0c ? 'automatically' : 'inSequence') : 'whenClicked',
		loop: (flags & FLAG.loop) !== 0,
		rewind: (flags & FLAG.rewind) !== 0,
		hideWhenStopped: old !== undefined && (old.getUint16(4, true) & 0x1000) !== 0,
		volume: FULL_VOLUME,
		muted: false,
		fullScreen: false,
		...(old && old.getUint16(18, true) ? { stopAfterSlides: old.getUint16(18, true) } : {}),
	};
	if (records.some((node) => node.type === TN.node)) {
		const { player, start } = scan(records, id);
		const slides = player && nodeVariant(player, VAR.slideCount);
		if (player)
			result = {
				start: result.start,
				loop: result.loop || player.children!.some((node) => node.type === TN.modifier && viewOf(node.data!).getUint32(0, true) === 0),
				rewind: result.rewind || viewOf(childOf(player, TN.nodeAtom)!.data!).getInt32(12, true) === 1,
				hideWhenStopped: flagOf(player, VAR.hideWhenStopped),
				volume: Math.round((numberOf(player, VAR.volume) ?? FULL_VOLUME) * 1000) / 1000,
				muted: flagOf(player, VAR.muted),
				fullScreen: flagOf(player, VAR.fullScreen),
				...(slides ? { stopAfterSlides: slides } : {}),
			};
		result = { ...result, start };
	}
	return Object.freeze(result);
}
/** Find the player and the way it starts without changing the tree. */
function scan(records: readonly PptNode[], shapeId: number): { player?: PptNode; start: PptMediaStart } {
	let player: PptNode | undefined;
	let start: PptMediaStart = 'whenClicked';
	const mine = (node: PptNode): boolean => [...walk(node)].some(({ node: item }) => item.type === TN.visual && item.data?.length === 20 && viewOf(item.data).getUint32(8, true) === shapeId);
	const root = records.find((node) => node.type === TN.node)!;
	for (const node of root.children!.filter((item) => item.type === TN.node)) {
		const target = childOf(node, TN.target);
		if (!childOf(node, TN.sequence)) {
			if (target && mine(target)) player ??= node;
			continue;
		}
		if (nodeVariant(node, VAR.nodeType) !== NODE_TYPE.mainSequence) continue;
		for (const { node: effect } of walk(node))
			if (effect.type === TN.node && [5, MEDIA_CALL].includes(nodeVariant(effect, VAR.effectClass) ?? 0) && nodeVariant(effect, VAR.effectId) === 1 && mine(effect))
				start = nodeVariant(effect, VAR.nodeType) === NODE_TYPE.click ? 'inSequence' : 'automatically';
	}
	return { ...(player ? { player } : {}), start };
}

/** Effect that starts a sound or movie, or for `toggle` starts and pauses it. */
function playEffect(target: () => PptNode, nodeType: number, length: number, toggle: boolean): PptNode {
	const command = container(TN.command, [
		atom(TN.commandAtom, words(3, 1)),
		text(toggle ? 'togglePause' : 'playFrom(0.0)', 1),
		container(TN.behavior, [atom(TN.behaviorAtom, words(0, 0, 0, 0)), container(TN.names, [], 1), container(TN.target, [target()])]),
	]);
	return timeNode(
		{ fill: 3, flags: 1 },
		[integer(VAR.effectId, toggle ? 2 : 1), integer(VAR.effectClass, MEDIA_CALL), integer(VAR.direction, 0), integer(VAR.nodeType, nodeType)],
		[startAfter(0), timeNode({ kind: 3, fill: 3, duration: length, flags: 0x19 }, [], [command])],
	);
}
const bool = (id: number): PptNode => atom(TN.variant, Uint8Array.of(0, 1), id);
function playerNode(target: () => PptNode, movie: boolean, settings: PptPlayback): PptNode {
	const { loop, rewind, hideWhenStopped, stopAfterSlides, volume, muted, fullScreen } = settings;
	const slide = atom(TN.slideTarget, new ByteWriter().u32(1).toBytes());
	return timeNode(
		{ kind: PLAYER, fill: rewind ? 1 : 3, flags: 9 },
		[
			integer(2, 1),
			atom(TN.variant, new ByteWriter().u8(2).bytes(float(volume)).toBytes(), VAR.volume),
			...(hideWhenStopped ? [bool(VAR.hideWhenStopped)] : []),
			...(muted ? [bool(VAR.muted)] : []),
			...(fullScreen ? [bool(VAR.fullScreen)] : []),
			...(stopAfterSlides === undefined ? [] : [integer(VAR.slideCount, stopAfterSlides)]),
		],
		[
			container(TN.target, [target()]),
			startAfter(-1),
			// A sound ends when another one starts.
			...(movie || stopAfterSlides !== undefined ? [] : [condition(2, [1, 11, 0, 0], slide)]),
			...(loop ? [atom(TN.modifier, new ByteWriter().u32(0).u32(FOREVER).toBytes())] : []),
		],
	);
}
const starts: readonly PptMediaStart[] = ['whenClicked', 'inSequence', 'automatically'];
function resolve(old: PptPlayback, change: PptPlaybackChange, movie: boolean): PptPlayback {
	const { start = old.start, volume = old.volume, stopAfterSlides = old.stopAfterSlides ?? null } = change;
	if (!starts.includes(start)) refuse('Unknown way to start a sound or movie');
	if (typeof volume !== 'number' || !(volume >= 0 && volume <= 1)) refuse('Volume must be 0 to 1');
	if (stopAfterSlides !== null && !(Number.isInteger(stopAfterSlides) && stopAfterSlides >= 1 && stopAfterSlides <= MAX_SLIDES)) refuse('A sound or movie stops after 1 to 999 slides');
	const flag = (name: 'loop' | 'rewind' | 'hideWhenStopped' | 'muted' | 'fullScreen'): boolean => {
		const value = change[name] ?? old[name];
		return typeof value === 'boolean' ? value : refuse(`Playback value ${name} must be true or false`);
	};
	const result = { start, volume, loop: flag('loop'), rewind: flag('rewind'), hideWhenStopped: flag('hideWhenStopped'), muted: flag('muted'), fullScreen: flag('fullScreen') };
	if (result.fullScreen && !movie) refuse('Only a movie can fill the screen');
	return { ...result, ...(stopAfterSlides === null ? {} : { stopAfterSlides }) };
}
/** Write the settings to the time tree, the object and the older records. */
export function writePlayback(session: EditSession, sheetId: number, shape: PptNode, change: PptPlaybackChange): void {
	const settings = readPlayback(session, sheetId, shape);
	const object = objectOf(session.editDocument(), shape)!;
	const movie = MOVIES.includes(kindOf(object)!);
	const next = resolve(settings, change, movie);
	const id = shapeIdOf(shape);
	patched(mediaAtom(object) ?? refuse('Sound or movie has no settings'), (view) =>
		view.setUint16(4, (view.getUint16(4, true) & ~3) | (next.loop ? FLAG.loop : 0) | (next.rewind ? FLAG.rewind : 0), true),
	);
	const target = (): PptNode => visualTarget(id, movie ? 4 : 3);
	const length = lengthOf(object);
	editAnimations(session, sheetId, (timeline: Timeline) => {
		timeline.setPlayer(id, playerNode(target, movie, next));
		const plays = timeline.plays(id);
		const main = plays.filter(({ starter }) => starter === undefined);
		const own = plays.filter(({ starter }) => starter === id);
		const type = next.start === 'inSequence' ? NODE_TYPE.click : NODE_TYPE.after;
		if (!(next.start !== 'whenClicked' && main.length === 1 && settings.start === next.start)) {
			const gone = new Set(main.map(({ effect }) => effect));
			if (gone.size) timeline.drop((effect) => gone.has(effect));
			if (next.start !== 'whenClicked') timeline.place([playEffect(target, type, length, false)]);
		}
		// A click pauses and resumes a movie; a sound that starts by itself ignores it.
		const clickable = movie || next.start === 'whenClicked';
		if (clickable && !own.length) timeline.place([playEffect(target, NODE_TYPE.click, length, movie)], undefined, timeline.interactive(id, movie ? 4 : 3));
		if (!clickable && own.length) {
			const gone = new Set(own.map(({ effect }) => effect));
			timeline.drop((effect) => gone.has(effect));
		}
	});
}

const GREY = '595959';
/** Loudspeaker shown for a sound without a picture. */
export function soundIcon(width: number, height: number): Uint8Array {
	const canvas = new EmfCanvas(width, height);
	const size = Math.min(width, height);
	const at = (x: number, y: number): readonly [number, number] => [width / 2 + (x - 0.5) * size, height / 2 + (y - 0.5) * size];
	canvas.polygon([at(0.08, 0.36), at(0.26, 0.36), at(0.52, 0.12), at(0.52, 0.88), at(0.26, 0.64), at(0.08, 0.64)], GREY);
	for (const radius of [0.16, 0.28, 0.4])
		canvas.polyline(
			Array.from({ length: 13 }, (_, i) => at(0.52 + radius * Math.cos(((i - 6) * Math.PI) / 18), 0.5 + radius * Math.sin(((i - 6) * Math.PI) / 18))),
			{ rgb: GREY, width: Math.max(0.75, size * 0.05) },
		);
	return canvas.toBytes();
}
/** Dark frame with a play mark for a movie without a picture. */
export function movieIcon(width: number, height: number): Uint8Array {
	const canvas = new EmfCanvas(width, height);
	const size = Math.min(width, height) * 0.4;
	canvas.rect(0, 0, width, height, '262626');
	canvas.polygon([[width / 2 - size * 0.35, height / 2 - size / 2], [width / 2 + size * 0.5, height / 2], [width / 2 - size * 0.35, height / 2 + size / 2]], 'FFFFFF');
	return canvas.toBytes();
}

export interface NewMedia {
	movie: boolean;
	data: Uint8Array | undefined;
	path: string | undefined;
	fileName: string | undefined;
	preview: Uint8Array | undefined;
	bounds: Rect;
	name: string | undefined;
	playback: PptPlaybackChange;
}
export function addMedia(session: EditSession, sheetId: number, options: NewMedia): number {
	const { movie, data, path, bounds } = options;
	if ((data === undefined) === (path === undefined)) refuse(movie ? 'A movie needs the path of its file' : 'A sound needs either the data of a WAV file or the path of a file');
	const file = path === undefined ? undefined : checkMediaPath(path);
	const [width, height] = [bounds.width / 8, bounds.height / 8];
	const usable = [bounds.x, bounds.y, bounds.width, bounds.height].every(Number.isInteger) && bounds.width > 0 && bounds.height > 0;
	if (!usable) refuse('Geometry must use integer master units and positive extents');
	const picture = addStoredPicture(session, options.preview ?? (movie ? movieIcon(width, height) : soundIcon(width, height)));
	const document = session.editDocument();
	const media = (id: number): PptNode => atom(RT.ExternalMediaAtom, new ByteWriter().u32(id).u32(0).toBytes());
	const link = (): PptNode => atom(RT.CString, new ByteWriter().utf16(file!).toBytes());
	const sound = data && addSoundData(session, data, options.fileName ?? 'sound.wav');
	const id = newExternalId(document);
	externalObjects(document).children!.push(
		movie
			? container(RT_AVI, [container(RT_VIDEO, [media(id), link()])])
			: sound
				? container(RT_SOUND_EMBEDDED, [media(id), atom(RT_SOUND_ATOM, new ByteWriter().u32(sound.id).u32(sound.length).toBytes(), 1, 1)])
				: container(RT_SOUND_LINKED, [media(id), link()]),
	);
	const { id: shapeId, shape } = insertShape(session, sheetId, {
		type: PICTURE_FRAME,
		bounds,
		name: options.name ?? (movie ? 'Movie ' : 'Sound '),
		props: [
			[PROP.protection, 0x01fb0080],
			[PROP.pictureIndex, picture],
			[PROP.pictureFlags, 0x60000],
			[PROP.fillFlags, 0x110001],
			[PROP.lineFlags, 0x80000],
		],
	});
	const client = clientData(shape);
	insertClientRecord(client, atom(RT.ExternalObjectRefAtom, new ByteWriter().u32(id).toBytes()));
	const action = new Uint8Array(16);
	action[8] = MEDIA_CALL;
	action[12] = 0xff;
	insertClientRecord(client, container(RT.InteractiveInfo, [atom(RT.InteractiveInfoAtom, action)]));
	writePlayback(session, sheetId, shape, options.playback);
	return shapeId;
}
