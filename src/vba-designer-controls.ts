import { rangeControl } from './vba-designer-ranges.js';
import type { VbaUserFormControlDesign } from './vba-designer-types.js';
import {
	checkDesign,
	DesignerReader,
	skipTextProps,
	UnsupportedDesign,
} from './vba-designer-reader.js';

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

// [MS-OFORMS] 2.2.5. Validate the display style against the site's
// class. 15 is the generic MorphData class. The other classes are specific.
const classes = [0, 23, 24, 25, 26, 27, 28, 25] as const;
function morph(stream: DesignerReader, cls: number) {
	const r = stream.record(2);
	const { mask, has, read } = r.properties();
	const high = r.u32();
	const listFields = 0x0017fc00;
	// Reject password data, pictures, mouse icons, reserved fields and extensions.
	checkDesign(high <= 1 && has(31) && has(8) && !(mask & ~(0xa7e001ff | listFields)));
	const bits = read(0, 4, 0x2c80081b);
	checkDesign(!(bits & 4));
	read(1);
	read(2);
	const maxLength = read(3);
	read(4, 1);
	read(5, 1);
	const style = read(6, 1, 1);
	checkDesign(style >= 1 && style <= 7 && (cls === 15 || cls === classes[style]));
	const combo = style === 3 || style === 7;
	const list = style === 2 || combo;
	checkDesign(!high || style === 5);
	checkDesign(list || !(mask & listFields));
	checkDesign(!maxLength || ((style === 1 || style === 3) && maxLength <= 32767));
	read(7, 1);
	read(10);
	// Support a single unbound text column. A column info structure
	// would be a separate stream after TextProps.
	checkDesign(read(11, 2, 1) === 1);
	const textColumn = read(12, 2, 0xffff);
	checkDesign(textColumn === 0xffff || textColumn === 1);
	checkDesign(read(13, 2, 1) === 1);
	const listRows = read(14, 2, 8);
	checkDesign(read(15, 2) === 0 && listRows > 0 && listRows <= 32767);
	const matchEntry = read(16, 1, 0);
	const listStyle = read(17, 1);
	read(18, 1);
	read(20, 1);
	const multiSelect = read(21, 1);
	checkDesign(matchEntry <= 2 && listStyle <= 1);
	// Excel stores TripleState in the MultiSelect byte of each two- or three-state control.
	const button = style === 4 || style === 5 || style === 6;
	checkDesign(multiSelect <= (style === 2 ? 2 : button ? 1 : 0));
	const data = read(22);
	const label = read(23);
	read(24);
	read(25);
	read(26);
	read(29, 2);
	r.align();
	const group = high ? r.u32() : 0;
	const size = r.size();
	const value = r.string(data, 32767);
	const caption = r.string(label, 255);
	const groupName = r.string(group, 255);
	r.finish();
	const base = { enabled: !!(bits & 2), ...size };
	const text = { ...(maxLength && { maxLength }) };
	if (style === 1) {
		checkDesign(!caption);
		return {
			kind: 'TextBox' as const,
			...base,
			...text,
			value,
			...(bits & 0x80000000 && { multiLine: true }),
			...(bits & 0x100000 && { enterKeyBehavior: true }),
			...(bits & 0x400000 && { tabKeyBehavior: true }),
			...(!(bits & 0x800000) && { wordWrap: false }),
		};
	}
	if (list) {
		checkDesign(!caption && !(bits & 0x400));
		const props = { ...base, matchEntry: matchEntry as 0 | 1 | 2, listStyle: listStyle as 0 | 1 };
		if (style === 2) {
			checkDesign(!value);
			return { kind: 'ListBox' as const, ...props, multiSelect: multiSelect as 0 | 1 | 2 };
		}
		return {
			kind: 'ComboBox' as const,
			...props,
			...text,
			value,
			style: style === 7 ? (2 as const) : (0 as const),
			listRows,
			matchRequired: !!(bits & 0x1000),
		};
	}
	checkDesign(value === '' || value === '0' || value === '1' || (multiSelect && value === '2'));
	const toggle = {
		...base,
		caption,
		value: value === '2' ? null : value === '1',
		...(multiSelect && { tripleState: true }),
	};
	if (style === 5) return { kind: 'OptionButton' as const, ...toggle, groupName };
	return { kind: style === 6 ? ('ToggleButton' as const) : ('CheckBox' as const), ...toggle };
}

function properties(stream: DesignerReader, cls: number) {
	// [MS-OFORMS] FormEmbeddedActiveXControlCached. An index into
	// a custom class table must never be treated as a built-in control.
	switch (cls) {
		case 16:
		case 47:
			return rangeControl(stream, cls === 47);
		case 17:
			return captioned(stream, 'CommandButton');
		case 21:
			return captioned(stream, 'Label');
		case 15:
		case 23:
		case 24:
		case 25:
		case 26:
		case 27:
		case 28:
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
	const tagText = r.string(tag, 32767);
	const left = has(8) ? r.points() : 0;
	const top = has(8) ? r.points() : 0;
	const controlTipText = r.string(tip, 32767);
	r.finish();
	const stream = objects.section(size);
	const data = properties(stream, cls);
	if (cls !== 16 && cls !== 47) skipTextProps(stream);
	checkDesign(!(flags & 12) || cls === 17);
	stream.finish();
	checkDesign(index <= 32767 || index === 0xffff);
	return {
		name,
		left,
		top,
		visible: !!(flags & 2),
		...(tagText && { tag: tagText }),
		...(controlTipText && { controlTipText }),
		...(!(flags & 1) && { tabStop: false }),
		...(flags & 4 && { default: true }),
		...(flags & 8 && { cancel: true }),
		...(index === 0xffff ? {} : { tabIndex: index }),
		...data,
	};
}
