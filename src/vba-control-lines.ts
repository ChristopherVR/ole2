/**
 * The lines `Attribute VB_Control` of the module of a sheet or slide. They name
 * the controls on it as members of the module, by the number that the document
 * gives each control: `Name, number, order, library, class`. Excel and
 * PowerPoint do not start a control without its line, or without a reference to
 * its library, once the document has a macro project; and Excel reports a line
 * without a control as an error. Word writes its own lines when it opens a file.
 *
 * @module vba-control-lines
 */

import { controlClass, needControlLibrary } from './vba-control-libraries.js';
import type { VbaModule, VbaProject } from './vba-model.js';

/** A control on a sheet or slide. */
export interface VbaDocumentControl {
	readonly name?: string;
	readonly id: number;
	readonly progId?: string;
}

const LINE = /^Attribute VB_Control = "([^",\r\n]*), *(\d+), *(\d+), *([^"\r\n]*)"\r?\n/gim;
const HEAD = /^(?:\ufeff?Attribute VB_[^\r\n]*(?:\r?\n|$))*/i;
const MAX_NAME = 40;

/** A name that code can use, made from that of a shape: `CheckBox 1` is `CheckBox1`. */
function memberName(name: string | undefined, className: string, taken: ReadonlySet<string>): string {
	const plain = (name ?? '').replace(/[^\p{L}\p{N}_]/gu, '').slice(0, MAX_NAME);
	const stem = /^\p{L}/u.test(plain) ? plain : className;
	let result = stem === plain ? stem : `${stem}1`;
	for (let number = stem === plain ? 2 : 1; taken.has(result.toLowerCase()); number++) result = `${stem.replace(/\d+$/, '')}${number}`;
	return result;
}

/**
 * Bring the lines of a module in step with the controls that are there. Lines
 * of controls that stay are not touched, because their names can be others than
 * those of the shapes. Returns whether something changed.
 */
export function syncControlLines(project: VbaProject, module: VbaModule, controls: readonly VbaDocumentControl[]): boolean {
	const head = HEAD.exec(module.source)![0];
	const ids = new Set(controls.map(({ id }) => id));
	const seen = new Set<number>();
	const taken = new Set<string>();
	let order = -1;
	let kept = head.replace(LINE, (line, name: string, id: string, index: string) => {
		const number = Number(id);
		// An unnamed line is what PowerPoint writes for a control that it could not start.
		if (!ids.has(number) || seen.has(number) || !name) return '';
		seen.add(number);
		taken.add(name.toLowerCase());
		order = Math.max(order, Number(index));
		return line;
	});
	for (const { id, name, progId } of controls) {
		const found = seen.has(id) ? undefined : controlClass(progId);
		if (!found) continue;
		const { library, className } = found;
		const member = memberName(name, className, taken);
		seen.add(id);
		taken.add(member.toLowerCase());
		if (kept && !kept.endsWith('\n')) kept += '\r\n';
		kept += `Attribute VB_Control = "${member}, ${id}, ${++order}, ${library.name}, ${className}"\r\n`;
		needControlLibrary(project, library);
	}
	if (kept === head) return false;
	module.source = kept + module.source.slice(head.length);
	return true;
}

/** Give the module of a copy the lines of its original under the numbers that the copied controls have. */
export function renumberControlLines(module: VbaModule, numbers: ReadonlyMap<number, number>): void {
	const head = HEAD.exec(module.source)![0];
	module.source = head.replace(LINE, (line, _name, id: string) => {
		const next = numbers.get(Number(id));
		return next === undefined ? line : line.replace(/, *\d+/, `, ${next}`);
	}) + module.source.slice(head.length);
}
