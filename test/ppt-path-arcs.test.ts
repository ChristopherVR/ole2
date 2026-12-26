import { describe, expect, it } from 'vitest';
import { createPpt, parsePpt, type PptOutlineCommand } from '../src/index.js';
import { calculate } from '../src/ppt/edit/path-arcs.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { walk } from '../src/ppt/edit/record-node.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { setComplexProp, setProps } from '../src/ppt/edit/shape-props.js';
import { ByteWriter } from '../src/ppt/writer/byte-writer.js';
import { expectRefusal, reopen } from './ppt-editing-helpers.js';

const DEGREE = 65536;
const [MOVE, CLOSE, END] = [0x4000, 0x6001, 0x8000];
const escape = (code: number, points: number): number => 0xa000 | (code << 8) | points;
const guide = (index: number): number => 0x80000000 + index;
const array = (size: number, items: readonly (readonly number[])[]): Uint8Array => {
	const w = new ByteWriter().u16(items.length).u16(items.length).u16(size);
	for (const item of items) for (const value of item) size === 8 && item.length === 2 ? w.u32(value >>> 0) : w.u16(value);
	return w.toBytes();
};
/** A freeform of 21600 master units with the given stored outline; PowerPoint does not write arcs itself. */
function outline(points: readonly (readonly number[])[], segments: readonly number[], guides?: readonly (readonly number[])[]) {
	const made = createPpt();
	made.addSlide().addFreeform({ path: [{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 21600, y: 0 }, { type: 'line', x: 21600, y: 21600 }] });
	const pkg = new PptPackage(made.serialize());
	const session = new EditSession(pkg, false);
	const slide = session.edit([...pkg.directory.keys()].find((id) => pkg.object(id).type === 0x03ee)!, 'Slide');
	const shape = [...walk(slide)].filter(({ node }) => node.type === 0xf004).pop()!.node;
	setProps(shape, new Map([[320, 0], [321, 0], [322, 21600], [323, 21600], [324, 4], [327, 7000]]));
	setComplexProp(shape, 325, array(8, points));
	setComplexProp(shape, 326, array(2, segments.map((segment) => [segment])));
	if (guides) setComplexProp(shape, 342, array(8, guides));
	return parsePpt(session.commit(pkg.baseline));
}
/** Commands as letters with rounded end points. */
const ends = (document: ReturnType<typeof outline>) =>
	document.slides[0]!.shapes[0]!.path?.map((command) => (command.type === 'close' ? 'z' : `${command.type[0]}${Math.round(command.x)},${Math.round(command.y)}`)).join(' ');

// The expected outlines were compared with PowerPoint 16 drawing the same records.
describe('PPT freeforms with arcs and formulas', () => {
	it('turns ellipses and arcs into curves', () => {
		expect(ends(outline([[10800, 10800], [10000, 6000], [0, 360 * DEGREE]], [escape(2, 3), CLOSE, END]))).toBe('m20800,10800 c10800,4800 c800,10800 c10800,16800 c20800,10800 z');
		expect(ends(outline([[10800, 10800], [10800, 10800], [10000, 6000], [90 * DEGREE, -90 * DEGREE]], [MOVE, escape(1, 3), CLOSE, END]))).toBe('m10800,10800 l10800,4800 c20800,10800 z');
		const box = [[2000, 3000], [20000, 18000], [20000, 10500], [11000, 3000]];
		expect(ends(outline(box, [escape(4, 4), END]))).toBe('m20000,10500 c11000,3000');
		expect(ends(outline(box, [escape(6, 4), END]))).toBe('m20000,10500 c11000,18000 c2000,10500 c11000,3000');
		expect(ends(outline([[0, 0], ...box], [MOVE, escape(3, 4), END]))).toBe('m0,0 l20000,10500 c11000,3000');
		expect(ends(outline([[0, 0], ...box], [MOVE, escape(5, 4), END]))).toBe('m0,0 l20000,10500 c11000,18000 c2000,10500 c11000,3000');
	});
	it('reads quadrants and quadratic curves', () => {
		const quadrants = outline([[0, 0], [20000, 8000], [4000, 20000]], [MOVE, escape(7, 2), CLOSE, END]);
		expect(ends(quadrants)).toBe('m0,0 c20000,8000 c4000,20000 z');
		// The first quadrant leaves along the horizontal axis, the second one along the vertical axis.
		expect(quadrants.slides[0]!.shapes[0]!.path!.slice(1, 3)).toMatchObject([{ y1: 0, x2: 20000 }, { x1: 20000, y2: 20000 }]);
		const points = [[3000, 3000], [20000, 0], [20000, 20000], [5000, 20000], [2000, 9000]];
		expect(ends(outline(points, [MOVE, escape(9, 2), 2, CLOSE, END]))).toBe('m3000,3000 c20000,10000 c5000,20000 l2000,9000 z');
		expect(ends(outline(points.slice(0, 3), [MOVE, escape(9, 2), CLOSE, END]))).toBe('m3000,3000 c20000,10000 c3000,3000 z');
		// PowerPoint draws nothing when the curve has no end.
		expect(ends(outline(points.slice(0, 3), [MOVE, escape(9, 2), END]))).toBeUndefined();
	});
	it('evaluates the formulas behind computed points', () => {
		const formulas = [
			[0x2000, 0x142, 0, 1000], // width - 1000
			[0x2001, 0x143, 1, 2], // height / 2
			[0x2000, 327, 100, 0], // adjustment + 100
			[0x6002, 0x143, 0x401, 0], // average of the height and the second formula
			[14, 0, 60, 0], // 60 degrees
			[0x400a, 20000, 0x404, 0], // cosine
			[12, 20000, 3000, 4000], // sine of the angle to a point
		];
		const document = outline([[guide(0), guide(1)], [guide(2), guide(3)], [guide(5), guide(6)]], [MOVE, 2, CLOSE, END], formulas);
		expect(ends(document)).toBe('m20600,10800 l7100,16200 l10000,16000 z');
		const shape = document.slides[0]!.shapes[0]!;
		shape.setPath(shape.path!);
		expect(ends(reopen(document))).toBe('m20600,10800 l7100,16200 l10000,16000 z');
		// A formula may not use a later one, and screen sizes are unknown.
		expect(ends(outline([[0, 0], [guide(0), 5]], [MOVE, 1, END], [[0x2000, 0x401, 0, 0], [0, 1, 0, 0]]))).toBeUndefined();
		expect(ends(outline([[0, 0], [guide(0), 5]], [MOVE, 1, END], [[0x2000, 0x4f8, 0, 0]]))).toBeUndefined();
	});
	it('writes arcs and reads them as arcs again', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const pie = slide.addFreeform({ path: [{ type: 'move', x: 1000, y: 1000 }, { type: 'arc', x: 1000, y: 1000, radiusX: 800, radiusY: 500, startAngle: -30, sweepAngle: -250 }, { type: 'close' }] });
		expect(pie.bounds).toEqual({ x: 200, y: 500, width: 1493, height: 1000 });
		// PowerPoint 16 has a site at each end and where the arc crosses its axes.
		expect(pie.connectionSites).toEqual([{ x: 1000, y: 1000 }, { x: 1693, y: 750 }, { x: 1000, y: 500 }, { x: 200, y: 1000 }, { x: 1000, y: 1500 }, { x: 1139, y: 1492 }]);
		const ring: PptOutlineCommand[] = [
			{ type: 'arc', x: 1000, y: 1000, radiusX: 700, radiusY: 400, startAngle: 0, sweepAngle: 360 },
			{ type: 'close' },
			{ type: 'arc', x: 1000, y: 1000, radiusX: 300, radiusY: 200, startAngle: 0, sweepAngle: -360 },
			{ type: 'close' },
		];
		slide.addFreeform({ path: ring, name: 'Ring' });
		const [first, second] = reopen(document).slides[0]!.shapes;
		expect(first!.pathWithArcs!.map(({ type }) => type)).toEqual(['move', 'line', 'arc', 'close']);
		expect(first!.pathWithArcs![2]).toMatchObject({ x: 1000, y: 1000, radiusX: 800, radiusY: 500, startAngle: -30, sweepAngle: -250 });
		expect(first!.path!.map(({ type }) => type)).toEqual(['move', 'line', 'curve', 'curve', 'curve', 'close']);
		const arcs = second!.pathWithArcs!;
		expect(arcs.filter(({ type }) => type === 'arc')).toEqual(ring.filter(({ type }) => type === 'arc'));
		expect(second!.connectionSites).toHaveLength(10);
		// Writing back what was read changes nothing.
		second!.setPath(arcs);
		expect(second!.pathWithArcs).toEqual(arcs);
		first!.setPath(first!.pathWithArcs!);
		expect(first!.connectionSites).toHaveLength(6);
	});
	it('gives quadrants and boxed arcs as arcs', () => {
		const arcs = (document: ReturnType<typeof outline>) => document.slides[0]!.shapes[0]!.pathWithArcs!.flatMap((command) => (command.type === 'arc' ? [[command.x, command.y, command.radiusX, command.radiusY, command.startAngle, command.sweepAngle].map(Math.round)] : []));
		expect(arcs(outline([[0, 0], [20000, 8000], [4000, 20000]], [MOVE, escape(7, 2), CLOSE, END]))).toEqual([[0, 8000, 20000, 8000, -90, 90], [4000, 8000, 16000, 12000, 0, 90]]);
		expect(arcs(outline([[2000, 3000], [20000, 18000], [20000, 10500], [11000, 3000]], [escape(6, 4), END]))).toEqual([[11000, 10500, 9000, 7500, 0, 270]]);
	});
	it('refuses arcs that cannot be drawn', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const arc = { type: 'arc', x: 0, y: 0, radiusX: 10, radiusY: 10, startAngle: 0, sweepAngle: 90 } as const;
		for (const wrong of [{ radiusX: 0 }, { radiusY: -1 }, { sweepAngle: 0 }, { sweepAngle: 361 }, { startAngle: Number.NaN }, { x: 1e7 }])
			expectRefusal(document, () => slide.addFreeform({ path: [{ ...arc, ...wrong }, { type: 'close' }] }), /arc/i);
	});
	it('leaves damaged outlines alone', () => {
		expect(ends(outline([[0, 0], [1, 1]], [MOVE, escape(4, 4), END]))).toBeUndefined();
		expect(ends(outline([[0, 0], [1, 1], [2, 2]], [MOVE, escape(1, 2), END]))).toBeUndefined();
	});
	it('takes the third value of an angle sum away', () => {
		// Curved arrows of Office depend on it.
		expect(calculate(14, 10, 270, 90)).toBe(10 + (270 - 90) * DEGREE);
	});
});
