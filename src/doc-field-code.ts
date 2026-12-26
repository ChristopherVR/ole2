/**
 * The words, switches and formats of a field instruction ([MS-DOC] 2.9.90,
 * ECMA-376 part 1, 17.16.2).
 *
 * @module doc-field-code
 */

export interface FieldWord {
	text: string;
	quoted: boolean;
}

/** Words of an instruction. A nested field counts as one operand, whatever its result holds. */
function words(parts: readonly (string | { readonly value: string })[]): FieldWord[] {
	const out: FieldWord[] = [];
	let open: FieldWord | undefined;
	const push = (text: string) => { if (!open) out.push(open = { text: '', quoted: false }); open.text += text; };
	let inQuotes = false;
	for (const part of parts) {
		if (typeof part !== 'string') {
			push(part.value);
			open!.quoted = true;
			continue;
		}
		for (let i = 0; i < part.length; i++) {
			const c = part[i]!;
			if (inQuotes) {
				if (c === '"' || c === '\u201d' || c === '\u201c') { inQuotes = false; open = undefined; }
				else if (c === '\\' && /["\\]/u.test(part[i + 1] ?? '')) push(part[++i]!);
				else push(c);
			} else if (/\s/u.test(c)) open = undefined;
			else if (c === '"' || c === '\u201c' || c === '\u201d') {
				out.push(open = { text: '', quoted: true });
				inQuotes = true;
			} else push(c);
		}
	}
	return out;
}

export interface ParsedField {
	readonly name: string;
	readonly args: readonly FieldWord[];
	readonly switches: ReadonlyMap<string, string>;
	readonly formats: readonly string[];
	/** The text of a formula, up to its switches. */
	readonly formula: string;
}

/** Switches that take a value, beside the three every field has. */
const VALUED: Readonly<Record<string, string>> = {
	SEQ: 'rs', REF: 'd', DOCPROPERTY: '', DATE: '', TIME: '', TOC: 'abcdflnopst', TC: 'fl', INDEX: 'bcdefghklpsz', XE: 'frty',
	ASK: 'd', FILLIN: 'd', INCLUDETEXT: 'cntx', INCLUDEPICTURE: 'c',
};

export function parseFieldCode(parts: readonly (string | { readonly value: string })[]): ParsedField {
	const all = words(parts);
	const first = all[0]?.text ?? '';
	const formula = first.startsWith('=');
	const name = formula ? '=' : first.toUpperCase();
	const args: FieldWord[] = [], formats: string[] = [], switches = new Map<string, string>();
	const list = formula ? [...(first.length > 1 ? [{ text: first.slice(1), quoted: false }] : []), ...all.slice(1)] : all.slice(1);
	for (let i = 0; i < list.length; i++) {
		const w = list[i]!;
		if (w.quoted || !/^\\./u.test(w.text)) { args.push(w); continue; }
		const key = w.text[1]!.toLowerCase();
		let value = w.text.slice(2);
		const next = list[i + 1];
		if (!value && next && ('*@#'.includes(key) || (VALUED[name] ?? '').includes(key)) && (next.quoted || !next.text.startsWith('\\'))) { value = next.text; i++; }
		if (key === '*') formats.push(value);
		else switches.set(key, value);
	}
	return { name, args, switches, formats, formula: args.map((a) => a.text).join(' ') };
}
