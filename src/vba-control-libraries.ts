/**
 * Libraries of controls, as a macro project refers to them: the reference that
 * Office 16 adds with the first control of a library, and the class names that
 * code uses, by the program identifier in the document.
 *
 * @module vba-control-libraries
 */

import type { VbaProject } from './vba-model.js';
import { randomVbaProjectId } from './vba-password.js';

export interface VbaControlLibrary {
	/** Name in code and in the reference. */
	readonly name: string;
	readonly typeLibrary: string;
	readonly version: string;
	readonly file: string;
	readonly title: string;
}

const FORMS: VbaControlLibrary = { name: 'MSForms', typeLibrary: '{0D452EE1-E08F-101A-852E-02608C4D0BB4}', version: '2.0', file: 'C:\\Windows\\System32\\FM20.DLL', title: 'Microsoft Forms 2.0 Object Library' };
const COMMON: VbaControlLibrary = { name: 'MSComctlLib', typeLibrary: '{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}', version: '2.2', file: 'C:\\Windows\\System32\\MSCOMCTL.OCX', title: 'Microsoft Windows Common Controls 6.0 (SP6)' };
const REF_EDIT: VbaControlLibrary = { name: 'RefEdit', typeLibrary: '{00024517-0000-0000-C000-000000000046}', version: '1.2', file: 'C:\\Program Files\\Microsoft Office\\Office16\\REFEDIT.DLL', title: 'Ref Edit Control' };

/** Classes of the common controls: program identifier, name in code. */
const COMMON_CLASSES: Readonly<Record<string, string>> = {
	listviewctrl: 'ListView',
	treectrl: 'TreeView',
	progctrl: 'ProgressBar',
	slider: 'Slider',
	imagelistctrl: 'ImageList',
	tabstrip: 'TabStrip',
	toolbar: 'Toolbar',
	sbarctrl: 'StatusBar',
	imagecomboctl: 'ImageCombo',
};

export interface VbaControlClass {
	readonly library: VbaControlLibrary;
	readonly className: string;
}

/** The class behind a program identifier such as `Forms.CheckBox.1`, when its library is known here. */
export function controlClass(progId: string | undefined): VbaControlClass | undefined {
	const [library, name, , more] = (progId ?? '').split('.');
	if (!library || !name || more !== undefined || !/^\w+$/.test(name)) return undefined;
	if (library.toLowerCase() === 'forms') return { library: FORMS, className: name };
	if (library.toLowerCase() === 'refedit') return { library: REF_EDIT, className: 'RefEdit' };
	const className = library.toLowerCase() === 'mscomctllib' ? COMMON_CLASSES[name.toLowerCase()] : undefined;
	return className ? { library: COMMON, className } : undefined;
}

/** Add the reference to a library, unless the project has it. */
export function needControlLibrary(project: VbaProject, library: VbaControlLibrary = FORMS): void {
	const known = project.references.some((item) => {
		const libid = item.kind === 'control' ? `${item.libidOriginal ?? ''}${item.originalTypeLib}` : item.kind === 'project' ? '' : item.kind === 'original' ? item.libidOriginal : item.libid;
		return libid.toUpperCase().includes(library.typeLibrary);
	});
	if (known) return;
	const { name, typeLibrary, version, file, title } = library;
	project.references.push({
		kind: 'control',
		name,
		libidOriginal: `*\\G${typeLibrary}#${version}#0#${file}#${title}`,
		libidTwiddled: '*\\G{00000000-0000-0000-0000-000000000000}#0.0#0##',
		extendedName: name,
		libidExtended: `*\\G${randomVbaProjectId()}#${version}#0#${name}.exd#${title}`,
		originalTypeLib: typeLibrary,
		cookie: 1,
	});
}
