/**
 * Names and paths of the motion path effects.
 *
 * @module ppt/edit/motion-paths
 */

import { PATHS } from './motion-path-data.js';
import { refuse } from './text-body.js';

export type PptMotionPathEffect = keyof typeof PATHS | 'customPath';
export const NAMES = Object.keys(PATHS) as Array<keyof typeof PATHS>;
export const isMotionPath = (name: string): name is PptMotionPathEffect => name === 'customPath' || Object.hasOwn(PATHS, name);
export const motionPathId = (name: PptMotionPathEffect): number => (name === 'customPath' ? 0 : NAMES.indexOf(name) + 1);
export const motionPathName = (id: number): PptMotionPathEffect | undefined => (id === 0 ? 'customPath' : NAMES[id - 1]);
export const presetPath = (name: Exclude<PptMotionPathEffect, 'customPath'>): string => PATHS[name];

const MAX_PATH = 32000;
const ARGUMENTS: Readonly<Record<string, number>> = { m: 2, l: 2, c: 6, z: 0, e: 0 };
/** A path is a list of M, L and C commands (lower case for relative ones), closed by Z or ended by E. */
export function checkPath(path: string): string {
	const wrong = (): never => refuse("Motion path must look like 'M 0 0 L 0.25 0 E', with the commands M, L, C, Z and E");
	if (typeof path !== 'string' || !path.trim() || path.length > MAX_PATH) wrong();
	const words = path.trim().replace(/([a-z])/gi, ' $1 ').trim().split(/[\s,]+/);
	if (words[0]!.toLowerCase() !== 'm') wrong();
	for (let i = 0; i < words.length; ) {
		const count = ARGUMENTS[words[i]!.toLowerCase()];
		if (count === undefined) wrong();
		i++;
		let numbers = 0;
		while (i < words.length && !/^[a-z]$/i.test(words[i]!)) {
			if (!/^[+-]?(\d+\.?\d*|\.\d+)$/.test(words[i]!) || Math.abs(Number(words[i])) > 100) wrong();
			numbers++;
			i++;
		}
		if (count === 0 ? numbers !== 0 || i !== words.length : !numbers || numbers % count! !== 0) wrong();
	}
	return path.trim();
}
