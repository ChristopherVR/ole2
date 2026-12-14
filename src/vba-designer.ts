import { VbaError } from './vba-limits.js';
import { decodeVbaText } from './vba-codepage.js';
import type { VbaProject } from './vba-model.js';
import { readControl } from './vba-designer-controls.js';
import { checkDesign, DesignerReader, skipTextProps, UnsupportedDesign } from './vba-designer-reader.js';
import type { VbaUserFormControlDesign, VbaUserFormDesign } from './vba-designer-types.js';

/** [MS-OVBA] 2.3.5. Only the Forms designer and its outer frame
 * properties are recognized. Never resolve a file or nested property. */
function frameProperties(frame: Uint8Array, codePage: number, name: string) {
	checkDesign(frame.length <= 65536);
	const lines = decodeVbaText(frame, codePage)
		.trimEnd()
		.split(/\r\n?|\n/);
	checkDesign(lines.length <= 1024 && lines[0] === 'VERSION 5.00' && lines.at(-1) === 'End');
	const begin = /^Begin[ \t]+\{C62A69F0-16DC-11CE-9E98-00AA00574A4F\}[ \t]+(\S+)[ \t]*$/i.exec(
		lines[1] ?? '',
	);
	checkDesign(begin && begin[1]!.toLowerCase() === name.toLowerCase());
	const fields = new Map<string, string>();
	for (const line of lines.slice(2, -1)) {
		if (!line.trim()) continue;
		const property = /^[ \t]*(\w+)[ \t]*=(.*)$/.exec(line);
		checkDesign(property);
		const key = property[1]!.toLowerCase();
		checkDesign(!fields.has(key));
		fields.set(key, property[2]!.trim());
	}
	const caption = fields.get('caption');
	let title: string | undefined;
	if (caption !== undefined) {
		checkDesign(/^"(?:[^"\0]|"")*"$/.test(caption));
		title = caption.slice(1, -1).replaceAll('""', '"');
		checkDesign(title.length <= 255);
	}
	const modal = fields.get('showmodal')?.split("'")[0]!.trim().toLowerCase() ?? '-1';
	checkDesign(['0', 'false', '-1', 'true'].includes(modal));
	const dimension = (key: string) => {
		const value = fields.get(key);
		if (value === undefined) return;
		checkDesign(/^[0-9]{1,6}$/.test(value) && Number(value) > 0);
		return Number(value) / 20;
	};
	return {
		title,
		showModal: modal !== '0' && modal !== 'false',
		width: dimension('clientwidth'),
		height: dimension('clientheight'),
	};
}

/** [MS-OFORMS] GuidAndFont. These are the only two recognized records.
 * Consume font bytes as data without creating a host font. */
function font(stream: DesignerReader) {
	const guid = Array.from({ length: 16 }, () => stream.u8().toString(16).padStart(2, '0')).join('');
	if (guid === '2009c2af4edace11b94300aa006887b4') return skipTextProps(stream);
	checkDesign(guid === '0352e30b918fce119de300aa004bb851' && stream.u8() === 1);
	stream.skip(9);
	const length = stream.u8();
	checkDesign(length < 32);
	stream.skip(length);
}

// [MS-OFORMS] 2.2.10.1-5. Opaque images, custom classes, scroll offsets
// and disabled forms cannot be represented by this host.
function formProperties(stream: DesignerReader) {
	const r = stream.record(4);
	const { mask, has, read } = r.properties();
	checkDesign(!(mask & 0xf020c031));
	read(1);
	read(2);
	read(3);
	const flags = read(6, 4, 4);
	checkDesign(flags & 4 && !(flags & ~0xc004));
	read(7, 1);
	read(8, 1);
	read(9, 1);
	read(13);
	read(16, 1);
	read(17, 1);
	read(18);
	const captionData = read(19);
	if (has(20)) checkDesign(read(20, 2) === 0xffff);
	checkDesign(read(22, 4, 100) === 100);
	read(23, 1);
	read(25, 1);
	read(26);
	read(27);
	r.align();
	const size = has(10) ? r.size() : undefined;
	if (has(11)) r.skip(8);
	if (has(12)) checkDesign(r.u32() === 0 && r.u32() === 0);
	const caption = r.string(captionData, 255);
	r.finish();
	if (has(20)) font(stream);
	return { size, caption, flags };
}

function readSites(stream: DesignerReader, objects: DesignerReader, flags: number) {
	if (!(flags & 0x8000)) checkDesign(stream.u16() === 0);
	const count = stream.u32();
	checkDesign(count <= 128);
	const sites = stream.section(stream.u32());
	// [MS-OFORMS] 2.2.10.6-7. Run lengths apply to consecutive
	// descriptors only. A depth above zero would require a container.
	for (let total = 0; total < count;) {
		checkDesign(sites.u8() === 0);
		const record = sites.u8();
		const repeat = !!(record & 0x80);
		const n = repeat ? record & 0x7f : 1;
		checkDesign(n > 0 && n <= count - total && (repeat ? sites.u8() : record) === 1);
		total += n;
	}
	sites.align();
	const controls: VbaUserFormControlDesign[] = [];
	const names = new Set([
		'name',
		'showmodal',
		'caption',
		'enabled',
		'visible',
		'controls',
		'show',
		'hide',
	]);
	for (let i = 0; i < count; i++) {
		const control = readControl(sites, objects);
		const key = control.name.toLowerCase();
		checkDesign(!names.has(key));
		names.add(key);
		controls.push(control);
	}
	sites.finish();
	objects.finish();
	if (flags & 0x4000) {
		const designer = stream.record(2);
		const { mask, read } = designer.properties();
		checkDesign(!(mask & ~31));
		read(0);
		read(1);
		read(2);
		read(3, 1);
		read(4, 1);
		designer.align();
		designer.finish();
	}
	stream.finish();
	return controls;
}

/** Read a fresh snapshot without exposing, modifying or persisting any
 * underlying designer bytes. A single unsupported site rejects the form. */
export function readVbaUserForm(
	project: VbaProject,
	moduleName: string,
): VbaUserFormDesign | undefined {
	if (project.protection.locked) return;
	const key = moduleName.toLowerCase();
	const module = project.modules.find((candidate) => candidate.name.toLowerCase() === key);
	if (module?.kind !== 'designer') return;
	const storage = module.streamName.toLowerCase();
	const streams = new Map<string, Uint8Array>();
	for (const { path, data } of project.preserved) {
		if (path[0]?.toLowerCase() !== storage || path.length === 1) continue;
		if (path.length !== 2 || !data) return;
		const key = path[1]!.toLowerCase();
		if (streams.has(key)) return;
		streams.set(key, data);
	}
	const frame = streams.get('\u0003vbframe');
	const f = streams.get('f'),
		o = streams.get('o') ?? new Uint8Array();
	if (!frame || !f || f.length + o.length > 1024 * 1024) return;
	try {
		const { name } = module;
		const outer = frameProperties(frame, project.info.codePage, name);
		const stream = new DesignerReader(f);
		const { size, caption, flags } = formProperties(stream);
		const controls = readSites(stream, new DesignerReader(o), flags);
		return {
			name,
			caption: outer.title ?? (caption || name),
			showModal: outer.showModal,
			width: size?.width ?? outer.width ?? (4000 * 72) / 2540,
			height: size?.height ?? outer.height ?? (3000 * 72) / 2540,
			controls,
		};
	} catch (error) {
		if (error instanceof UnsupportedDesign || error instanceof VbaError) return;
		throw error;
	}
}
