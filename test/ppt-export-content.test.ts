import { describe, expect, it } from 'vitest';
import { parsePpt } from '../src/index.js';
import { buildPptFile as writePptFile, type WAnyShape, type WDeck } from '../src/legacy-ppt-writer.js';
import { preparePptDeck } from '../src/ppt-deck.js';
import { buildGroupContainer } from '../src/ppt/writer/group-writer.js';
import { HyperlinkCollector } from '../src/ppt/writer/hyperlink-writer.js';
import { MediaCollector } from '../src/ppt/writer/media-writer.js';
import { OleCollector } from '../src/ppt/writer/ole-writer.js';
import { ShapeIdAllocator } from '../src/ppt/writer/shape-id-allocator.js';
import type { PptDocument, PptShape } from '../src/ppt-document.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { fixture } from './ppt-editing-helpers.js';

const at = (x: number, y: number, w: number, h: number) => ({ x: x * 12700, y: y * 12700, w: w * 12700, h: h * 12700 });
const units = (x: number, y: number, width: number, height: number) => ({ x: x * 8, y: y * 8, width: width * 8, height: height * 8 });
const CHART = { type: 'column', title: 'Sales', categories: ['Q1', 'Q2', 'Q3'], series: [{ name: 'North', values: [3, 5, 2] }, { name: 'South', values: [4, 1, 6] }] } as const;
const buildPptFile = async (deck: WDeck, options?: Parameters<typeof writePptFile>[1]): Promise<Uint8Array> => writePptFile(preparePptDeck(deck), options);
const deck = (...shapes: WAnyShape[]): WDeck => ({ widthEmu: 9144000, heightEmu: 6858000, pictures: [], slides: [{ shapes }] });
const shapesOf = (document: PptDocument): readonly PptShape[] => document.slides[0]!.shapes;

describe('charts, linked media and SmartArt of a new presentation', () => {
	it.each([undefined, 'pw'])('writes a chart as an Excel object with its picture (password %s)', async (password) => {
		const document = parsePpt(await buildPptFile(deck({ kind: 'chart', name: 'Chart A', anchor: at(40, 40, 400, 250), chart: CHART }), { password }), { password });
		const [shape] = shapesOf(document);
		expect(shape!.object).toMatchObject({ kind: 'embedded', progId: 'Excel.Chart.8' });
		expect(shape!.chart).toMatchObject({ program: 'excel', type: 'column', title: 'Sales' });
		expect(shape!.chart!.series.map((series) => series.values.cache)).toEqual([[3, 5, 2], [4, 1, 6]]);
		expect(shape!.bounds).toEqual(units(40, 40, 400, 250));
		expect(document.pictures.map(({ image }) => image?.format)).toEqual(['emf']);
		shape!.chart!.edit((chart) => chart.setTitle('Changed'));
		expect(parsePpt(document.getBytes(), { password }).slides[0]!.charts[0]!.title).toBe('Changed');
	});
	it('takes the OOXML copy and the workbook of a chart from the caller', async () => {
		const first = parsePpt(await buildPptFile(deck({ kind: 'chart', anchor: at(0, 0, 300, 200), chart: CHART })));
		let workbook = new Uint8Array();
		shapesOf(first)[0]!.chart!.edit((_chart, book) => { workbook = new Uint8Array(book.serialize()); });
		const metroBlob = parsePpt(fixture('ppt/ooxml-copies.ppt')).slides.flatMap((slide) => slide.shapes).find((shape) => shape.smartArt)!.ooxmlCopy!.data;
		const [shape] = shapesOf(parsePpt(await buildPptFile(deck({ kind: 'chart', anchor: at(0, 0, 300, 200), chart: workbook, metroBlob }))));
		expect(shape!.chart!.title).toBe('Sales');
		expect(shape!.ooxmlCopy!.data).toEqual(metroBlob);
	});
	it('links movies and sounds behind a poster', async () => {
		const document = parsePpt(
			await buildPptFile(
				deck(
					{ kind: 'linkedMedia', media: 'movie', name: 'Movie', anchor: at(10, 10, 160, 120), path: 'clips\\intro.mp4' },
					{ kind: 'group', name: 'Both', anchor: at(200, 10, 100, 50), children: [{ kind: 'linkedMedia', media: 'sound', name: 'Sound', anchor: at(200, 10, 50, 50), path: 'C:\\media\\song.mp3' }, { kind: 'chart', anchor: at(250, 10, 50, 50), chart: CHART }] },
				),
			),
		);
		const [movie, , sound] = shapesOf(document);
		expect(movie!.object).toMatchObject({ kind: 'movie', path: 'clips\\intro.mp4', playback: { start: 'whenClicked' } });
		expect(sound!.object).toMatchObject({ kind: 'linkedSound', path: 'C:\\media\\song.mp3' });
		expect(document.pictures).toHaveLength(3);
		await expect(buildPptFile(deck({ kind: 'linkedMedia', media: 'movie', anchor: at(0, 0, 10, 10), path: '' }))).rejects.toThrow(/path/i);
		await expect(buildPptFile(deck({ kind: 'linkedMedia', media: 'movie', anchor: at(0, 0, 10, 10), path: 'a.mp4', pictureIndex: 4 }))).rejects.toThrow('no picture 4');
	});
	it('draws SmartArt from its copy', async () => {
		const source = parsePpt(fixture('ppt/ooxml-copies.ppt')).slides.flatMap((slide) => slide.shapes).find((shape) => shape.smartArt)!;
		const metroBlob = source.ooxmlCopy!.data;
		const document = parsePpt(await buildPptFile(deck({ kind: 'smartArt', name: 'Diagram', anchor: at(30, 40, 300, 200), metroBlob })), { ooxmlMirror: 'update' });
		const [shape] = shapesOf(document);
		expect(shape!.smartArt!.nodes).toEqual(source.smartArt!.nodes);
		expect(shape!.bounds).toEqual(units(30, 40, 300, 200));
		expect(document.pictures[0]!.image?.format).toBe('emf');
		await expect(buildPptFile(deck({ kind: 'smartArt', anchor: at(0, 0, 10, 10), metroBlob: new Uint8Array(40) }))).rejects.toThrow('OOXML copy cannot be read');
	});
	it('makes SmartArt from a layout and nodes, also in a deck without a theme', async () => {
		const BASE = 'urn:microsoft.com/office/officeart/2005/8/';
		const art = { kind: 'smartArt', anchor: at(30, 40, 700, 260), layout: `${BASE}layout/cycle2`, nodes: [{ text: 'Start here' }, { text: 'And end over there' }] } as const;
		const reasons: string[] = [];
		const prepared = preparePptDeck({ ...deck({ ...art, name: 'Ring' }, { ...art, name: 'Radial', layout: `${BASE}layout/radial2` }, { kind: 'group', name: 'Both', anchor: at(0, 320, 300, 200), children: [{ ...art, name: 'Inner', anchor: at(0, 320, 300, 200), layout: `${BASE}layout/process1`, style: `${BASE}quickstyle/simple5`, colors: `${BASE}colors/accent2_2` }] }), masters: [{ roundTrip: { placeholders: [], schemeColors: ['1E8E00', '373C3B', 'CFB1EC', 'B1B598', 'ACA8CA', '96A2DF', '263DEC', '711DD1'] } }] }, { fallbackPicture: ({ name, reason }) => { reasons.push(`${name}: ${reason}`); return undefined; } });
		const document = parsePpt(await writePptFile(prepared), { ooxmlMirror: 'update' });
		expect(reasons).toEqual(['Radial: SmartArt has to be laid out again: Layout is not laid out here as PowerPoint does']);
		const found = shapesOf(document).filter((shape) => shape.smartArt);
		expect(found.map(({ name, smartArt }) => [name, smartArt!.layout.split('/').pop(), smartArt!.nodes.map(({ text }) => text)])).toEqual([['Ring', 'cycle2', ['Start here', 'And end over there']], ['Radial', 'radial2', ['Start here', 'And end over there']], ['Inner', 'process1', ['Start here', 'And end over there']]]);
		expect(found[0]!.bounds).toEqual(units(30, 40, 700, 260));
		const zip = new ZipPackage(found[0]!.ooxmlCopy!.data);
		const places = [...new TextDecoder().decode(zip.read('drs/diagrams/drawing1.xml')).matchAll(/<a:xfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/g)].map((item) => item.slice(1).map(Number));
		// In a wide frame PowerPoint 16 moves the two circles apart until they fill it.
		const expected = [[2675, 1488, 3299023, 3299023], [3149865, -483816, 2451503, 1113420], [5588301, 1488, 3299023, 3299023], [3288630, 2672395, 2451503, 1113420]];
		expect(places).toHaveLength(4);
		places.forEach((place, i) => place.forEach((value, k) => expect(Math.abs(value - expected[i]![k]!)).toBeLessThan(8890000 * 0.004)));
		expect(document.pictures.map(({ image }) => image?.format)).toEqual(['emf', 'emf', 'emf']);
		await expect(buildPptFile(deck({ ...art, anchor: at(0, 0, 0, 10) }))).rejects.toThrow('needs a width and a height');
	});
	it('asks for the step that prepares such a deck', async () => {
		const metroBlob = new Uint8Array(40), anchor = at(0, 0, 10, 10);
		await expect(writePptFile(deck({ kind: 'chart', anchor, chart: CHART, pictureIndex: 0 }))).rejects.toThrow('A deck with charts needs preparePptDeck');
		await expect(writePptFile(deck({ kind: 'linkedMedia', media: 'movie', anchor, path: 'a.mp4', pictureIndex: 0 }))).rejects.toThrow('A deck with linked media needs preparePptDeck');
		await expect(writePptFile(deck({ kind: 'smartArt', anchor, metroBlob }))).rejects.toThrow('A deck with SmartArt needs preparePptDeck');
	});
	it('keeps the names, angles and flips of shapes and groups', async () => {
		const box = (name: string, extra = {}): WAnyShape => ({ kind: 'shape', name, spt: 1, isConnector: false, anchor: at(20, 100, 200, 50), ...extra });
		const placed = [{ rotationDeg: 30 }, { rotationDeg: 90 }, { rotationDeg: 90, flipH: true }, { rotationDeg: 200, flipH: true, flipV: true }, { rotationDeg: 300, flipV: true }];
		const shapes = shapesOf(parsePpt(await buildPptFile(deck(...placed.map((extra, i) => box(`Box ${i}`, extra)), { kind: 'group', name: 'Turned', anchor: at(300, 20, 200, 60), rotationDeg: 90, flipH: true, children: [box('In')] }))));
		// PowerPoint 16 shows the same angles, and frames of 200 by 50; bounds are upright for a shape on its side.
		placed.forEach(({ rotationDeg, flipH = false, flipV = false }: { rotationDeg: number; flipH?: boolean; flipV?: boolean }, i) => {
			const shape = shapes[i]!;
			expect([shape.name, shape.rotation, shape.flipHorizontal, shape.flipVertical, shape.bounds]).toEqual([`Box ${i}`, rotationDeg, flipH, flipV, rotationDeg === 90 || rotationDeg === 300 ? units(95, 25, 50, 200) : units(20, 100, 200, 50)]);
		});
		expect(shapes[5]).toMatchObject({ name: 'Turned', rotation: 90, flipHorizontal: true, bounds: units(370, -50, 60, 200) });
	});
	it.each([[{}, [0xf009, 0xf00a, 0xf010]], [{ name: 'Named' }, [0xf009, 0xf00a, 0xf00b, 0xf010]], [{ rotationDeg: 30 }, [0xf009, 0xf00a, 0xf00b, 0xf010]]])('gives a group shape properties only for a name or a turn (%j)', (extra, expected) => {
		const links = new HyperlinkCollector();
		const child: WAnyShape = { kind: 'shape', spt: 1, isConnector: false, anchor: at(0, 0, 50, 50) };
		const bytes = buildGroupContainer({ kind: 'group', anchor: at(0, 0, 100, 50), children: [child], ...extra }, [], new ShapeIdAllocator(1, 1024), links, new OleCollector(links), new MediaCollector(links));
		const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
		const types: number[] = [];
		// The group's own record is the first one in the container.
		for (let offset = 16; offset < 16 + view.getUint32(12, true); offset += 8 + view.getUint32(offset + 4, true)) types.push(view.getUint16(offset + 2, true));
		expect(types).toEqual(expected);
	});
});
