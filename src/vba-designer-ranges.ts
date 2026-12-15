import { checkDesign, type DesignerReader } from './vba-designer-reader.js';

// [MS-OFORMS] ScrollBar and SpinButton have different mask positions,
// alignments and defaults. Neither carries a TextProps record.
export function rangeControl(stream: DesignerReader, scroll: boolean) {
	const r = stream.record(2);
	const { mask, has, read } = r.properties();
	checkDesign(has(3) && !(mask & ~(scroll ? 0xfeff : 0x5fef)));
	read(0);
	read(1);
	const bits = read(2, 4, 0x1b);
	checkDesign(!(bits & 4));
	if (scroll) read(4, 1);
	const min = read(5) | 0;
	const max = read(6, 4, scroll ? 32767 : 100) | 0;
	const value = read(7) | 0;
	checkDesign(value >= Math.min(min, max) && value <= Math.max(min, max));
	const start = scroll ? 9 : 8;
	checkDesign(has(start) === has(start + 1));
	read(start);
	read(start + 1);
	const smallChange = read(start + 2, 4, 1) | 0;
	const largeChange = scroll ? read(12, 4, 1) | 0 : undefined;
	const orientation = read(scroll ? 13 : 11, 4, -1) | 0;
	checkDesign(orientation === -1 || orientation === 0 || orientation === 1);
	if (scroll) read(14, 2);
	const delay = read(scroll ? 15 : 12, 4, 50);
	if (!scroll) read(14, 1);
	r.align();
	const size = r.size();
	r.finish();
	return {
		kind: scroll ? ('ScrollBar' as const) : ('SpinButton' as const),
		enabled: !!(bits & 2),
		min,
		max,
		value,
		smallChange,
		...(largeChange !== undefined && { largeChange }),
		orientation: orientation as -1 | 0 | 1,
		delay,
		...size,
	};
}
