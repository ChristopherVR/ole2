import { describe, expect, it } from 'vitest';
import { plainTheme } from '../src/ppt/render/plain-theme.js';

const NAMES = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
const themeColors = (scheme: string): string => {
	const { colors } = plainTheme(scheme.split(' '));
	return NAMES.map((name) => colors.get(name)).join(' ');
};

describe('theme of presentations without one', () => {
	// Colours that PowerPoint 16 gave the theme when it saved presentations with these schemes.
	it.each([
		['FFFFFF 000000 808080 000000 BBE0E3 333399 009999 99CC00', '000000 FFFFFF 000000 808080 BBE0E3 333399 FFFFFF 000000 DAEDEF 2D2D8A 009999 99CC00'],
		['91BDD6 AED073 B3177D 8FF272 C69C9D 427627 654873 A3BEB7', 'B3177D AED073 91BDD6 8FF272 C69C9D 427627 C7DBE8 94B161 DFCBCC 3B6A22 654873 A3BEB7'],
		['255EAE DA199F 5EAEAC 9C4D26 4E568E C19562 1A49C6 3CB25F', 'DA199F 255EAE 9C4D26 5EAEAC 4E568E C19562 ACB6D3 BA1487 B2B4C6 AF8758 1A49C6 3CB25F'],
		['04A80E 798652 71E1E3 BB63AE 79A139 1685CD 5F8979 5CDAC2', '71E1E3 798652 04A80E BB63AE 79A139 1685CD AAD1AA 667245 BECDAE 1378BA 5F8979 5CDAC2'],
	])('has the colours that PowerPoint makes from %s', (scheme, expected) => expect(themeColors(scheme)).toBe(expected));
	it('names the colours of slides by their places in the scheme', () => {
		const { colors, fonts } = plainTheme('91BDD6 AED073 B3177D 8FF272 C69C9D 427627 654873 A3BEB7'.split(' '), { major: 'Georgia' });
		expect(['bg1', 'tx1', 'bg2', 'tx2'].map((name) => colors.get(name))).toEqual(['91BDD6', 'AED073', 'B3177D', '8FF272']);
		expect(fonts).toEqual({ major: 'Georgia', minor: 'Arial' });
	});
});
