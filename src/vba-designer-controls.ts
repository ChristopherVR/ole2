import type { VbaUserFormControlDesign } from './vba-designer-types.js';
import { checkDesign, DesignerReader, skipTextProps, UnsupportedDesign } from './vba-designer-reader.js';

// [MS-OFORMS] 2.2.1, 2.2.4. These share the first seven properties.
// Ignore styling, but reject mouse icons, pictures and unknown payloads.
function captioned(stream: DesignerReader, kind: 'Label' | 'CommandButton') {
	const r = stream.record(2);
	const { mask, has, read } = r.properties();
	checkDesign(has(5) && !(mask & ~(kind === 'Label' ? 0x0bff : 0x037f)));
	read(0);
	read(1);
	const bits = read(2, 4, 0x1b);
	checkDesign(!(bits & 4));
	const label = read(3);
	read(4);
	read(6, 1);
	if (kind === 'Label') {
		read(7);
		read(8, 2);
		read(9, 2);
		read(11, 2);
	} else read(8, 2);
	r.align();
	const caption = r.string(label, 255);
	const size = r.size();
	r.finish();
	return { kind, enabled: !!(bits & 2), caption, ...size };
}

// [MS-OFORMS] 2.2.5. Only plain TextBox and two-state CheckBox are
// supported. Do not expose password data, locked values, lists or pictures.
function morph(stream: DesignerReader, cls: number) {
	const r = stream.record(2);
	const { mask, has, read } = r.properties();
	checkDesign(r.u32() === 0 && has(31) && has(8) && !(mask & ~0xa7c001ff));
	const bits = read(0, 4, 0x2c80081b);
	checkDesign(!(bits & 4));
	read(1);
	read(2);
	checkDesign(read(3) === 0);
	read(4, 1);
	read(5, 1);
	const style = read(6, 1, 1);
	checkDesign(
		(style === 1 && (cls === 23 || cls === 15)) || (style === 4 && (cls === 26 || cls === 15)),
	);
	read(7, 1);
	const data = read(22);
	const label = read(23);
	read(24);
	read(25);
	read(26);
	read(29, 2);
	r.align();
	const size = r.size();
	const value = r.string(data, 32767);
	const caption = r.string(label, 255);
	r.finish();
	const enabled = !!(bits & 2);
	if (style === 1) {
		checkDesign(!caption);
		return { kind: 'TextBox' as const, enabled, value, ...size };
	}
	checkDesign(value === '' || value === '0' || value === '1');
	return { kind: 'CheckBox' as const, enabled, caption, value: value === '1', ...size };
}

function properties(stream: DesignerReader, cls: number) {
	// [MS-OFORMS] FormEmbeddedActiveXControlCached. An index into
	// a custom class table must never be treated as a built-in control.
	switch (cls) {
		case 17:
			return captioned(stream, 'CommandButton');
		case 21:
			return captioned(stream, 'Label');
		case 15:
		case 23:
		case 26:
			return morph(stream, cls);
		default:
			throw new UnsupportedDesign();
	}
}

// [MS-OFORMS] 2.2.10.12. A site identifies one consecutive record in
// the object stream. Neither control sources nor licensing data are used.
export function readControl(
	sites: DesignerReader,
	objects: DesignerReader,
): VbaUserFormControlDesign {
	const r = sites.record(0);
	const { mask, has, read } = r.properties();
	checkDesign(!(mask & ~0x0bff) && has(0) && has(5) && has(7));
	const nameData = read(0);
	const tag = read(1);
	read(2);
	read(3);
	const flags = read(4, 4, 0x33);
	checkDesign(flags & 0x10);
	const size = read(5);
	const index = read(6, 2, 0xffff);
	const cls = read(7, 2);
	read(9, 2);
	const tip = read(11);
	r.align();
	const name = r.string(nameData, 40);
	checkDesign(/^\p{L}[\p{L}\p{Nd}_]{0,39}$/u.test(name));
	r.string(tag, 32767);
	const left = has(8) ? r.points() : 0;
	const top = has(8) ? r.points() : 0;
	r.string(tip, 32767);
	r.finish();
	const stream = objects.section(size);
	const data = properties(stream, cls);
	skipTextProps(stream);
	stream.finish();
	checkDesign(index <= 32767 || index === 0xffff);
	return {
		name,
		left,
		top,
		visible: !!(flags & 2),
		...(index === 0xffff ? {} : { tabIndex: index }),
		...data,
	};
}
