/**
 * The `\u0003VBFrame` stream of a form: settings of its window that the
 * project keeps as text ([MS-OVBA] 2.3.5).
 *
 * @module vba-form-frame
 */

import { decodeVbaText, encodeVbaText } from './vba-codepage.js';
import { malformed } from './vba-form-block.js';
import type { VbaForm } from './vba-form-types.js';
import { checkText, invalid } from './vba-form-values.js';

/** Settings in the order in which the editor writes them. */
const KEYS = [
	'Caption', 'ClientHeight', 'ClientLeft', 'ClientTop', 'ClientWidth', 'Enabled', 'HelpContextID', 'RightToLeft', 'ShowModal', 'StartUpPosition', 'Tag',
	'TypeInfoVer', 'Visible', 'WhatsThisButton', 'WhatsThisHelp',
] as const;
type Key = (typeof KEYS)[number];
const POSITIONS = [['manual', 'Manual'], ['centerOwner', 'CenterOwner'], ['centerScreen', 'CenterScreen'], ['windowsDefault', 'Windows Default']] as const;
const FORMS = '{C62A69F0-16DC-11CE-9E98-00AA00574A4F}';
/** More than the 130 characters of [MS-OVBA] 2.3.5.2: the editor itself writes longer captions. */
const MAX_TEXT = 255;

export type FormFrame = Map<Key, string>;
type FrameSettings = Pick<VbaForm, 'caption' | 'left' | 'top' | 'startUpPosition' | 'showModal' | 'rightToLeft' | 'tag' | 'helpContextId' | 'whatsThisButton' | 'whatsThisHelp'>;
export const FRAME_SETTINGS: ReadonlySet<string> = new Set<keyof FrameSettings>(['caption', 'left', 'top', 'startUpPosition', 'showModal', 'rightToLeft', 'tag', 'helpContextId', 'whatsThisButton', 'whatsThisHelp']);

export function readFrame(data: Uint8Array, codePage: number, name: string): FormFrame {
	if (data.length > 65536) malformed('window settings that are too long');
	const lines = decodeVbaText(data, codePage).trimEnd().split(/\r\n|\r|\n/);
	const begin = /^Begin[ \t]+(\{[^}]*\})[ \t]+(\S+)[ \t]*$/i.exec(lines[1] ?? '');
	if (lines[0] !== 'VERSION 5.00' || lines.at(-1) !== 'End' || begin?.[1]!.toUpperCase() !== FORMS || begin[2]!.toLowerCase() !== name.toLowerCase()) malformed('window settings of an unknown form');
	const frame: FormFrame = new Map();
	for (const line of lines.slice(2, -1)) {
		const found = /^[ \t]*(\w+)[ \t]*=[ \t]*(.*?)[ \t]*$/.exec(line);
		const key = KEYS.find((item) => item.toLowerCase() === found?.[1]!.toLowerCase());
		if (!found || !key || frame.has(key)) malformed('a window setting that is not known');
		const quoted = /^"((?:[^"]|"")*)"/.exec(found![2]!);
		frame.set(key!, quoted ? quoted[0] : found![2]!.replace(/[ \t]*'.*$/, ''));
	}
	return frame;
}

export function writeFrame(frame: FormFrame, codePage: number, name: string): Uint8Array {
	const lines = KEYS.flatMap((key) => {
		const value = frame.get(key);
		if (value === undefined) return [];
		const note = key === 'StartUpPosition' ? `  '${POSITIONS[Number(value)]?.[1] ?? ''}` : value === '0' && /^(Enabled|RightToLeft|ShowModal|Visible|WhatsThis)/.test(key) ? `   'False` : value === '-1' && /^(Enabled|RightToLeft|ShowModal|Visible|WhatsThis)/.test(key) ? `  'True` : '';
		return [`   ${key.padEnd(16)}=   ${value}${note}`];
	});
	return encodeVbaText(['VERSION 5.00', `Begin ${FORMS} ${name} `, ...lines, 'End', ''].join('\r\n'), codePage);
}

const text = (value: string | undefined): string => (value?.startsWith('"') ? value.slice(1, -1).replaceAll('""', '"') : '');
const quote = (value: unknown, name: string): string => {
	const words = checkText(value, name, MAX_TEXT);
	return /[\r\n]/.test(words) ? invalid(`${name} must be one line`) : `"${words.replaceAll('"', '""')}"`;
};
const truth = (value: string | undefined, fallback: boolean): boolean => (value === undefined ? fallback : !/^(0|false)$/i.test(value));
/** Twips. */
const points = (value: string | undefined): number | undefined => (value === undefined || !Number.isFinite(Number(value)) ? undefined : Number(value) / 20);

export function frameSettings(frame: FormFrame): FrameSettings {
	const [left, top] = [points(frame.get('ClientLeft')), points(frame.get('ClientTop'))];
	return {
		caption: text(frame.get('Caption')),
		...(left === undefined ? {} : { left }),
		...(top === undefined ? {} : { top }),
		startUpPosition: POSITIONS[Number(frame.get('StartUpPosition') ?? 0)]?.[0] ?? 'manual',
		showModal: truth(frame.get('ShowModal'), true),
		rightToLeft: truth(frame.get('RightToLeft'), false),
		tag: text(frame.get('Tag')),
		helpContextId: Number.parseInt(frame.get('HelpContextID') ?? '0', 10) || 0,
		whatsThisButton: truth(frame.get('WhatsThisButton'), false),
		whatsThisHelp: truth(frame.get('WhatsThisHelp'), false),
	};
}
export const frameEnabled = (frame: FormFrame): boolean => truth(frame.get('Enabled'), true);

/** Store a setting that `FRAME_SETTINGS` names, or whether the form is enabled. */
export function changeFrame(frame: FormFrame, name: string, value: unknown): void {
	const flag = (key: Key, usual: boolean): void => {
		if (typeof value !== 'boolean') invalid(`${name} must be true or false`);
		if (value === usual) frame.delete(key);
		else frame.set(key, value ? '-1' : '0');
	};
	const twips = (key: Key): void => void (typeof value === 'number' && Math.abs(value) <= 7200 ? frame.set(key, String(Math.round(value * 20))) : invalid(`${name} must lie between -7200 and 7200 points`));
	switch (name) {
		case 'caption':
			frame.set('Caption', quote(value, name));
			break;
		case 'tag':
			if (value === '') frame.delete('Tag');
			else frame.set('Tag', quote(value, name));
			break;
		case 'left':
			return twips('ClientLeft');
		case 'top':
			return twips('ClientTop');
		case 'startUpPosition': {
			const at = POSITIONS.findIndex(([item]) => item === value);
			if (at < 0) invalid(`${name} must be one of ${POSITIONS.map(([item]) => item).join(', ')}`);
			if (at) frame.set('StartUpPosition', String(at));
			else frame.delete('StartUpPosition');
			break;
		}
		case 'helpContextId':
			if (!Number.isInteger(value) || Math.abs(value as number) > 0x7fffffff) invalid(`${name} must be a whole number`);
			if (value) frame.set('HelpContextID', String(value));
			else frame.delete('HelpContextID');
			break;
		case 'enabled':
			return flag('Enabled', true);
		case 'showModal':
			return flag('ShowModal', true);
		case 'rightToLeft':
			return flag('RightToLeft', false);
		case 'whatsThisButton':
			return flag('WhatsThisButton', false);
		case 'whatsThisHelp':
			return flag('WhatsThisHelp', false);
	}
}
/** The size of the window follows that of the form; both count from the same change. */
export function sizeFrame(frame: FormFrame, width: number, height: number): void {
	frame.set('ClientWidth', String(Math.round((width * 1440) / 2540)));
	frame.set('ClientHeight', String(Math.round((height * 1440) / 2540)));
}
export function countChange(frame: FormFrame): void {
	frame.set('TypeInfoVer', String((Number.parseInt(frame.get('TypeInfoVer') ?? '0', 10) || 0) + 1));
}
/** Settings of a new form. */
export const newFrame = (name: string): FormFrame => new Map<Key, string>([['Caption', `"${name}"`], ['ClientLeft', '110'], ['ClientTop', '450'], ['StartUpPosition', '1']]);
