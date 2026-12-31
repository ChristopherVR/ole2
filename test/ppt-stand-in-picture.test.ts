import { gunzipSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { PptDocument, type PptFallbackRequest, type PptShape } from '../src/ppt-document.js';
import { readPicture } from '../src/ppt/edit/pictures.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { getProp, PROP } from '../src/ppt/edit/shape-props.js';
import { fspOf, placementOf, shapeIdOf, shapesOf } from '../src/ppt/edit/shape-tree.js';
import { parseXml } from '../src/ppt/ooxml/xml.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { outlinedPresets, presetOutline } from '../src/ppt/render/outlines.js';
import { pathOutline, pathPresets } from '../src/ppt/render/preset-paths.js';
import { drawShape, pictureFrame, Undrawable } from '../src/ppt/render/shape-picture.js';
import { readTheme } from '../src/ppt/render/theme.js';
import { decodePng } from '../src/utils/png-decoder.js';
import { encodePng } from '../src/utils/png-encoder.js';
import { fixture } from './ppt-editing-helpers.js';

interface Sample { xml: string; frame: [number, number, number, number]; png: string }
const SAMPLES = JSON.parse(gunzipSync(fixture('ppt/stand-in-pictures.json.gz')).toString()) as Record<'random' | 'edited', Record<string, Sample>>;
const LINES = JSON.parse(gunzipSync(fixture('ppt/stand-in-lines.json.gz')).toString()) as Record<string, Sample>;
const DECK = fixture('ppt/stand-ins.ppt');
const session = new EditSession(new PptPackage(DECK), false, true);
const SLIDE = new PptDocument(DECK).slides[0]!.persistId;
const theme = readTheme(session, SLIDE);
const PIXELS = 150 / 576;

/** Mean difference of two pictures on white, in steps of 255. */
function difference(a: Uint8Array, b: Uint8Array): number {
	let sum = 0;
	for (let i = 0; i < a.length; i += 4) {
		const [x, y] = [a[i + 3]! / 255, b[i + 3]! / 255];
		let most = Math.abs(x - y) * 255;
		for (let k = 0; k < 3; k++) most = Math.max(most, Math.abs(a[i + k]! * x + 255 * (1 - x) - b[i + k]! * y - 255 * (1 - y)));
		sum += most;
	}
	return sum / (a.length / 4);
}
function compare({ xml, frame, png }: Sample): { off: number; mean: number | undefined } {
	const mine = drawShape({ shape: parseXml(xml).root, theme, image: () => undefined }, true);
	const stored = decodePng(Buffer.from(png, 'base64'))!;
	const at = [mine.frame.x, mine.frame.y, mine.frame.width, mine.frame.height];
	const same = mine.frame.width === stored.width && mine.frame.height === stored.height;
	return { off: Math.max(...frame.map((value, i) => Math.abs(Math.round(value * PIXELS) - at[i]!))), mean: same ? difference(mine.canvas.toRgba(), stored.rgba) : undefined };
}
const deck = (fallbackPicture?: (request: PptFallbackRequest) => Uint8Array | undefined): PptDocument => new PptDocument(DECK, { ooxmlMirror: 'update', ...(fallbackPicture ? { fallbackPicture } : {}) });
const find = (document: PptDocument, name: string): PptShape => document.slides[0]!.shapes.find((shape) => shape.name === name)!;
/** Picture and frame that stand for a shape in the records of a file. */
function shown(document: PptDocument, name: string): { file: Uint8Array; frame: { x: number; y: number; width: number; height: number }; checks: string[] } {
	const saved = new EditSession(new PptPackage(document.getBytes()), false, true);
	const id = find(document, name).shapeId;
	const found = [...shapesOf(saved.read(SLIDE))].find((item) => shapeIdOf(item.shape) === id)!;
	const image = fspOf(found.shape).instance === 75 ? found.shape : found.unit.children!.find((node) => node.type === 0xf004 && fspOf(node).instance === 75)!;
	const inner = [...shapesOf(saved.read(SLIDE))].find((item) => item.shape === image)!;
	expect(placementOf(inner)!.frame).toEqual(placementOf(found)!.frame);
	const shapes = document.slides[0]!.shapes.filter((shape) => shape.name === name && shape.ooxmlCopy);
	const checks = shapes.map((shape) => new TextDecoder().decode(new ZipPackage(shape.ooxmlCopy!.data).read('drs/downrev.xml')));
	return { file: readPicture(saved.document, saved.pictures, getProp(image, PROP.pictureIndex)!)!.data, frame: placementOf(found)!.frame, checks };
}

describe('drawing the pictures of PowerPoint', () => {
	it.each(Object.keys(SAMPLES.random))('has the frame and the look of random shape %s', (name) => {
		const { off, mean } = compare(SAMPLES.random[name]!);
		expect(off).toBeLessThanOrEqual(2);
		if (mean !== undefined) expect(mean).toBeLessThan(6);
	});
	it.each(Object.keys(LINES))('has the frame and the look of %s', (name) => {
		const { off, mean } = compare(LINES[name]!);
		expect(off).toBeLessThanOrEqual(2);
		if (mean !== undefined) expect(mean).toBeLessThan(4);
	});
	it('finds the exact frame of most shapes', () => {
		const exact = Object.values(SAMPLES.random).filter((sample) => compare(sample).off === 0);
		expect(exact.length / Object.keys(SAMPLES.random).length).toBeGreaterThan(0.85);
	});
	it('knows its outlines at any size', () => {
		for (const name of [...outlinedPresets, ...pathPresets]) for (const [width, height] of [[100, 60], [1, 300], [40, 40]] as const) {
			const outlines = (presetOutline(name, new Map(), width, height) ?? pathOutline(name, new Map(), width, height))!;
			expect(outlines.length, name).toBeGreaterThan(0);
			for (const { points } of outlines) for (const [x, y] of points) expect(Number.isFinite(x) && Number.isFinite(y), name).toBe(true);
		}
	});
	it.each([
		['a solid body', '<a:sp3d/>'],
		['a chain of effects', '<a:effectDag/>'],
		['an unknown effect', '<a:effectLst><a:innerShdw/></a:effectLst>'],
	])('says that it does not know %s', (_, extra) => {
		const xml = SAMPLES.random.b16!.xml.replace(/<a:effectLst.*<\/a:effectLst>/s, extra);
		expect(() => drawShape({ shape: parseXml(xml).root, theme, image: () => undefined }, true)).toThrow(Undrawable);
	});
	it('says that it does not know a compound line of an unknown form', () => {
		const { xml } = LINES['cmpd_dbl_4.5']!;
		expect(xml).toContain('cmpd="dbl"');
		expect(() => drawShape({ shape: parseXml(xml.replace('cmpd="dbl"', 'cmpd="other"')).root, theme, image: () => undefined }, true)).toThrow('Line has a form that is not known here');
	});
	it('reads an outline that the shape states itself', () => {
		const shape = (geometry: string): string => SAMPLES.random.b16!.xml.replace(/<a:prstGeom.*<\/a:prstGeom>/s, geometry);
		const custom = shape('<a:custGeom><a:avLst><a:gd name="x" fmla="val 50000"/></a:avLst><a:gdLst><a:gd name="m" fmla="*/ w x 100000"/></a:gdLst><a:pathLst><a:path><a:moveTo><a:pt x="l" y="t"/></a:moveTo><a:lnTo><a:pt x="r" y="t"/></a:lnTo><a:lnTo><a:pt x="r" y="b"/></a:lnTo><a:lnTo><a:pt x="l" y="b"/></a:lnTo><a:close/><a:moveTo><a:pt x="m" y="t"/></a:moveTo><a:lnTo><a:pt x="m" y="b"/></a:lnTo></a:path></a:pathLst></a:custGeom>');
		const plain = shape('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>');
		const frame = (xml: string) => pictureFrame({ shape: parseXml(xml).root, theme, image: () => undefined });
		expect(frame(custom)).toEqual(frame(plain));
	});
});

describe('pictures of edited shapes', () => {
	const EDITS: Record<string, (shape: PptShape) => void> = {
		glow: (shape) => { shape.setFill({ color: { rgb: '20A060' } }); shape.setLine({ widthPoints: 5, color: { rgb: '802020' } }); },
		soft: (shape) => shape.setPresetType('ellipse'),
		reflection: (shape) => { shape.bounds = { ...shape.bounds, width: 900, height: 760 }; },
		gradient: (shape) => shape.setFill({ gradient: { angle: 90, stops: [{ position: 0, color: { rgb: 'FFFFFF' } }, { position: 0.4, color: { rgb: '204080' } }, { position: 1, color: { rgb: '000000' } }] } }),
		shadow: (shape) => shape.setLine({ visible: false }),
		star: (shape) => shape.setPresetType('chevron'),
	};
	it.each(Object.keys(EDITS))('looks like the picture that PowerPoint stores after the edit: %s', (name) => {
		const document = deck();
		const before = shown(document, name).file;
		EDITS[name]!(find(document, name));
		const { file, frame, checks } = shown(document, name);
		expect(Buffer.compare(file, before)).not.toBe(0);
		const { frame: wanted, png } = SAMPLES.edited[name]!;
		[frame.x, frame.y, frame.width, frame.height].forEach((value, i) => expect(Math.abs(value - wanted[i]!)).toBeLessThanOrEqual(6));
		const [mine, stored] = [decodePng(file)!, decodePng(Buffer.from(png, 'base64'))!];
		if (mine.width === stored.width && mine.height === stored.height) expect(difference(mine.rgba, stored.rgba)).toBeLessThan(3);
		// PowerPoint takes the copy only when no checksum is wrong, that of the picture included.
		for (const check of checks) expect(check).toContain('shapeCheckSum=""');
	});
	it('draws the arrowhead that an edit gives to a line', () => {
		const plain = deck(), pointed = deck();
		for (const document of [plain, pointed]) find(document, 'glow').setPresetType('leftBracket');
		find(pointed, 'glow').setLine({ end: { type: 'triangle' } });
		expect(Buffer.compare(shown(plain, 'glow').file, shown(pointed, 'glow').file)).not.toBe(0);
	});
	it('keeps the frame that the caller gave', () => {
		const document = deck();
		const bounds = { ...find(document, 'mirror').bounds, width: 1000, height: 900 };
		find(document, 'mirror').bounds = bounds;
		expect(find(document, 'mirror').bounds).toEqual(bounds);
		const { width, height } = decodePng(shown(document, 'mirror').file)!;
		expect(Math.abs(width - 1000 * PIXELS)).toBeLessThan(2);
		expect(Math.abs(height - 900 * PIXELS)).toBeLessThan(2);
	});
	it('does not grow with every edit', () => {
		const document = deck();
		for (let i = 0; i < 4; i++) find(document, 'glow').setFill({ color: { rgb: `${i}${i}8040` } });
		const once = deck();
		find(once, 'glow').setFill({ color: { rgb: '338040' } });
		expect(document.getBytes().length).toBeLessThanOrEqual(once.getBytes().length + 1024);
	});
	it('draws nothing when only the place or the name changes', () => {
		const document = deck();
		const before = shown(document, 'glow').file;
		const shape = find(document, 'glow');
		shape.bounds = { ...shape.bounds, x: shape.bounds.x + 100 };
		shape.name = 'glow';
		expect(Buffer.compare(shown(document, 'glow').file, before)).toBe(0);
	});
	it('asks for the picture of a shape that it cannot draw', () => {
		const requests: PptFallbackRequest[] = [];
		const png = encodePng(3, 2, new Uint8Array(24).fill(90));
		const document = deck((request) => { requests.push(request); return png; });
		find(document, 'solid').setFill({ color: { rgb: '00FF00' } });
		expect(requests).toHaveLength(1);
		expect(requests[0]).toMatchObject({ name: 'solid', reason: 'Shape is drawn as a solid body' });
		expect(requests[0]!.xml).toContain('00FF00');
		expect(Buffer.compare(shown(document, 'solid').file, png)).toBe(0);
		const silent = deck(() => undefined);
		const before = shown(silent, 'solid').file;
		find(silent, 'solid').setFill({ color: { rgb: '00FF00' } });
		expect(Buffer.compare(shown(silent, 'solid').file, before)).toBe(0);
	});
});
