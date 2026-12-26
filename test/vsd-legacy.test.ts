import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseOle2, parseVsd, VsdDocument, type VsdPage, type VsdShape } from '../src/index.js';

const file = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd-legacy/${name}`, import.meta.url)));
const open = (name: string): VsdDocument => new VsdDocument(file(`${name}.vsd`));

type Point = readonly [number, number];

/** Records of a placeable metafile. */
function metafile(name: string): { type: number; data: DataView }[] {
	const bytes = file(`${name}.wmf`);
	const view = new DataView(bytes.buffer);
	const records = [];
	for (let at = 40; at + 6 <= bytes.length; ) {
		const size = view.getUint32(at, true) * 2;
		if (size < 6) break;
		records.push({
			type: view.getUint16(at + 4, true),
			data: new DataView(bytes.buffer, at + 6, size - 6),
		});
		at += size;
	}
	return records;
}

const polylines = (name: string): Point[][] =>
	metafile(name)
		.filter(({ type }) => type === 0x324 || type === 0x325)
		.map(({ data }) =>
			Array.from({ length: data.getInt16(0, true) }, (_, i): Point => [
				data.getInt16(2 + i * 4, true),
				data.getInt16(4 + i * 4, true),
			]),
		);

/** Move a point of a shape through its groups to the page. */
function toPage(page: VsdPage, shape: VsdShape | undefined, [x, y]: Point): Point {
	for (let at = shape; at?.transform; ) {
		const t = at.transform;
		const dx = (t.flipX ? -1 : 1) * (x - t.localPinX);
		const dy = (t.flipY ? -1 : 1) * (y - t.localPinY);
		x = t.pinX + dx * Math.cos(t.angle) - dy * Math.sin(t.angle);
		y = t.pinY + dx * Math.sin(t.angle) + dy * Math.cos(t.angle);
		const { parentId } = at;
		at = page.shapes.find(({ id }) => id === parentId);
	}
	return [x, y];
}

describe('VSD versions 5 and 6', () => {
	it.each([
		// Where the lower left corner of the room is, pixels for its 120 inches, and what the
		// reader does not claim: line ends and boxes behind text, and in version 6 the room.
		['Visio5PlanWithDimensions', [44, 282], 238, 41],
		['Visio6PlanWithDimensions', [113, 306], 237, 43],
	] as const)('reads the outlines that the metafile of %s shows', (name, [left, bottom], size, count) => {
		const page = open(name).page(0);
		expect([page.width, page.height, page.shapes.length]).toEqual([528, 408, 50]);
		const outlines = page.shapes.flatMap((shape) =>
			shape.geometrySections
				.filter((section) => !section.noShow)
				.map((section) =>
					section.rows.map((row: any): Point => {
						const [x, y] = toPage(page, shape, [row.x, row.y]);
						return [left + ((x - 84) * size) / 120, bottom - ((y - 220.8) * size) / 120];
					}),
				),
		);
		const near = (a: Point, b: Point): boolean =>
			Math.abs(a[0] - b[0]) < 1.6 && Math.abs(a[1] - b[1]) < 1.6;
		const drawn = polylines(name);
		expect(drawn).toHaveLength(61);
		const found = drawn.filter((line) =>
			outlines.some((points) => line.every((a) => points.some((b) => near(a, b)))),
		);
		expect(found).toHaveLength(count);
	});

	it('reads the formats of version 6 that the metafile shows', () => {
		const page = open('Visio6PlanWithDimensions').page(0);
		const label = page.shape(38);
		expect(label.text).toBe('Bold Custom Color \ufffc   \n');
		expect(label.characterRuns).toMatchObject([
			{ start: 0, end: 18, fontName: 'Liberation Sans', bold: true, italic: true },
			{ start: 18, end: 23, fontName: 'Liberation Sans', bold: true, italic: false },
		]);
		// Text backgrounds and the fill of the frame are the brushes with a colour.
		const brushes = metafile('Visio6PlanWithDimensions')
			.filter(({ type, data }) => type === 0x2fc && data.getUint16(0, true) === 0)
			.map(({ data }) => [data.getUint8(2), data.getUint8(3), data.getUint8(4)].join())
			.filter((color) => color !== '255,255,255');
		const colors = [
			page.shape(50).fill!.foreground,
			label.textBlock!.background!,
			page.shape(42).textBlock!.background!,
		].map(({ red, green, blue }) => [red, green, blue].join());
		expect(colors.sort()).toEqual(brushes.sort());
	});

	it('reads names, layers and user cells of version 6', () => {
		const doc = open('v6-non-utf16le');
		expect(doc.version).toBe(6);
		expect(doc.masters.map(({ name }) => name)).toEqual(['Entity', 'Relationship']);
		expect(doc.fonts[2]).toEqual({ id: 2, name: 'Times New Roman' });
		expect(doc.styles[4]!.name).toBe('Guide');
		const page = doc.page(0);
		expect(page.name).toBe('Page-1');
		expect(page.layers.map(({ name }) => name)).toEqual(['Entities', 'Relationships']);
		expect(page.shape(1)).toMatchObject({ name: 'Entity', kind: 'group', childShapeIds: [2, 3] });
		expect(page.shape(2).text).toBe('PropertySheet\n');
		// The shape's own list of names has all three; the last row itself is only in the master.
		expect(page.shape(2).userRows.map(({ name }) => name)).toEqual(['Width', 'Height', 'SubShapeID']);
		expect(page.shape(2).userRows[2]).toMatchObject({ value: 5, formula: 'GUARD(5)' });
		expect(page.connections).toHaveLength(2);
		expect(page.shapes.flatMap(({ actions }) => actions)).toHaveLength(14);
		expect(page.shape(1).hyperlinks).toEqual([]);
		// No sample drawing of version 6 holds any of these.
		for (const read of [
			() => page.comments,
			() => page.shape(1).containers,
		]) {
			expect(read).toThrow('version-6');
		}
	});

	it('reads cells, actions, fields and connections of version 6', () => {
		const page = open('Visio6PlanWithDimensions').page(0);
		for (const shape of page.shapes) {
			const { pinX, pinY, width, height } = shape.transform!;
			expect(shape.cell('PinX').value).toBeCloseTo(pinX, 9);
			expect(shape.cell('PinY').value).toBeCloseTo(pinY, 9);
			expect(shape.cell('Width').value).toBeCloseTo(width, 9);
			expect(shape.cell('Height').value).toBeCloseTo(height, 9);
		}
		expect(page.shape(1).actions[1]).toMatchObject({
			menu: '_Auto Si&ze',
			prompt: 'Automatically size the Space to its current location',
			action: 'RUNADDON("AutoSpaceResize")',
		});
		expect(page.shape(1).fields.map(({ formula }) => formula)).toEqual([
			'User.visFmName',
			'User.visFMAreaDisplay',
		]);
		// The formula of the glued end and the stored connection name the same point.
		expect(page.shape(38).cell('BeginX').formula).toBe(
			'PAR(PNT(Wall!Connections.X3,Wall!Connections.Y3))',
		);
		expect(page.shape(38).connections[0]).toEqual({
			connectorId: 38,
			end: 'begin',
			shapeId: 2,
			pointIndex: 2,
		});
		expect(() => {
			page.shape(38).text = 'no';
		}).toThrow('version-6');
	});

	it('reads names, formats, rows and styles of version 5', () => {
		const doc = open('v5_Connection_Types');
		expect(doc.version).toBe(5);
		expect(doc.pageOrder).toEqual([0]);
		expect(doc.fonts[2]).toEqual({ id: 2, name: 'Times New Roman' });
		const page = doc.page(0);
		expect([page.width, page.height, page.shapes.length]).toEqual([8.5, 11, 15]);
		expect(open('Visio5PlanWithDimensions').page(0).shape(38).text).toBe(
			'Indexed Background Colour \ufffc\n',
		);
		expect(page.name).toBe('Page-1');
		expect(page.layers.map(({ name }) => name)).toEqual(['Flowchart']);
		expect(doc.masters.map(({ name }) => name)).toEqual(['Process']);
		expect(doc.styles).toHaveLength(12);
		expect(doc.styles.slice(3, 6).map(({ name }) => name)).toEqual([
			'Normal',
			'Flow Normal',
			'White line',
		]);
		const shape = page.shape(1);
		expect(shape.name).toBe('Process');
		expect(shape.properties.map(({ name }) => name)).toEqual(['Cost', 'Duration', 'Resources']);
		expect(() => shape.hyperlinks).toThrow('version-5');
		expect(() => {
			page.shape(12).text = 'no';
		}).toThrow('version-5');
	});

	// Both files hold the same drawing, apart from a few texts and sizes.
	it('reads the same from versions 5 and 6 of a drawing', () => {
		const [old, next] = ['Visio5PlanWithDimensions', 'Visio6PlanWithDimensions'].map(open) as [
			VsdDocument,
			VsdDocument,
		];
		expect(old.styles).toEqual(next.styles);
		expect(old.masters).toEqual(next.masters);
		expect(old.page(0).layers).toEqual(next.page(0).layers);
		// Guides 44 to 49 and shape 50.
		const resized = new Set([44, 45, 46, 47, 48, 49, 50]);
		for (const shape of old.page(0).shapes) {
			const other = next.page(0).shape(shape.id);
			expect(shape.name).toBe(other.name);
			expect(shape.fill).toEqual(other.fill);
			expect(shape.properties).toEqual(other.properties);
			expect(shape.actions).toEqual(other.actions);
			expect(shape.connections).toEqual(other.connections);
			expect(shape.layerIndexes).toEqual(other.layerIndexes);
			if (resized.has(shape.id)) continue;
			// The corners of one dimension line are rounded more in the newer file.
			if (shape.id !== 38) expect(shape.line).toEqual(other.line);
			expect(shape.cell('PinX').formula).toBe(other.cell('PinX').formula);
			expect(shape.cell('Width').formula).toBe(other.cell('Width').formula);
		}
		expect(old.page(0).shape(40).fields).toEqual([
			{ position: 0, formula: 'User.LengthText', format: 'FIELDPICTURE(0)', text: `5'-0"` },
		]);
	});

	it.each(['Visio5PlanWithDimensions', 'v6-non-utf16le'])('leaves %s as it is', (name) => {
		const bytes = file(`${name}.vsd`);
		const doc = parseVsd(bytes);
		expect(parseOle2(bytes).kind).toBe('vsd');
		const shape = doc.pages[0]!.shapes.find((item) => item.transform)!;
		const edits = [
			() => (shape.transform = { ...shape.transform!, pinX: 1 }),
			() => shape.delete(),
			() => doc.addPage({ name: 'New' }),
			() => doc.addFont('Arial'),
		];
		for (const edit of edits) expect(edit).toThrow(`version-${doc.version}`);
		expect(Buffer.compare(doc.getBytes(), bytes)).toBe(0);
		expect(doc.dirty).toBe(false);
	});

	it('fails cleanly on damaged drawings', () => {
		for (const name of ['v5_Connection_Types', 'v6-non-utf16le']) {
			const bytes = file(`${name}.vsd`);
			for (let at = 1600; at < bytes.length; at += 397) {
				const damaged = new Uint8Array(bytes);
				damaged[at] = damaged[at]! ^ 0xff;
				try {
					new VsdDocument(damaged);
				} catch (error) {
					expect(error).toBeInstanceOf(Error);
					expect(error).not.toBeInstanceOf(RangeError);
					expect(error).not.toBeInstanceOf(TypeError);
				}
			}
		}
	});
});
