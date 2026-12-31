import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import {
	createPub,
	inspectLegacyPublisher,
	parsePub,
	pubDesignPictureNames,
	readPublisher98,
	replacePublisher98Text,
	PubDocument,
	PubPage,
	PubShape,
	PubTable,
	PubTableCell,
	PubText,
	PubTextStyle,
	UnsupportedOle2EditError,
	upgradePublisher98,
} from '../src/index.js';

const guide = readFileSync(new URL('../docs/formats/publisher.md', import.meta.url), 'utf8');
const pubBytes = new Uint8Array(readFileSync(new URL('./fixtures/pub/publication.pub', import.meta.url)));
const pub98Bytes = new Uint8Array(readFileSync(new URL('./fixtures/pub/publication-98.pub', import.meta.url)));
const pngBytes = new Uint8Array(
	Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64'),
);
const fileBytes = new TextEncoder().encode('Tent 120\r\n');

it('runs the examples of the Publisher guide', () => {
	const code = [...guide.matchAll(/```ts\r?\n([\s\S]*?)```/g)]
		.map((match) => match[1]!)
		.join('')
		.replace(/^import .*$/gm, '');
	const run = new Function(
		'inspectLegacyPublisher', 'parsePub', 'readPublisher98', 'replacePublisher98Text', 'UnsupportedOle2EditError', 'createPub', 'upgradePublisher98', 'pubDesignPictureNames', 'pubBytes', 'pub98Bytes', 'pngBytes', 'fileBytes',
		`${code}\nreturn { width, height, outline, firstCell, result, reason, inspection, olderText, olderFrames, changed, after: publication.serialize(), createdBytes, upgradedBytes, lost, parts, embedded, shown, rowHeights, site: site.serialize(), story: story.serialize(), letters: letters.serialize(), goods: goods.serialize(), gallery: gallery.serialize() };`,
	);
	const out = run(inspectLegacyPublisher, parsePub, readPublisher98, replacePublisher98Text, UnsupportedOle2EditError, createPub, upgradePublisher98, pubDesignPictureNames, pubBytes, pub98Bytes, pngBytes, fileBytes);
	expect([out.width, out.height]).toEqual([500, 700]);
	expect(out.outline).toHaveLength(3);
	expect(out.firstCell).not.toBe('');
	expect(out.reason).toMatch(/negative/);
	expect(out.inspection.version).toBeDefined();
	expect(out.olderText[0]).toMatch(/^Every page/);
	expect(out.olderFrames[0]).toMatchObject({ y: 660, width: 100, height: 20 });
	expect(readPublisher98(out.changed)!.stories[0]!.text).toBe('New footer');
	const saved = parsePub(out.result);
	const box = saved.pages[0]!.shapes[0]!;
	expect(box.text!.text).toBe('Summer sale\rStarts Monday');
	expect(box.text!.links).toMatchObject([{ text: 'Monday', url: 'https://example.com/' }]);
	expect(box.rotationDegrees).toBe(10);
	expect(saved.pages[3]!.shapes.map((shape) => shape.type)).toEqual(['textBox', 'shape', 'picture', 'table']);
	expect(saved.pages[3]!.shapes[3]!.table!.rowCount).toBe(3);
	expect(saved.documentProperties.builtIn.title).toBe('Summer sale');

	expect(parsePub(out.gallery).pages[0]!.shapes.map((shape) => [shape.designObject!.wizardId, shape.design])).toEqual([[68, 3], [77, 12], [103, 2]]);
	expect(parsePub(out.site).navigationSets).toMatchObject([{ name: 'main', design: 9, horizontal: true }]);
	const told = parsePub(out.story).pages[0]!.shapes[0]!;
	expect(told.text!.fields).toMatchObject([{ kind: 'phonetic', guide: { base: '\u6771\u4eac' } }]);
	expect(told.inlineShapes[0]).toMatchObject({ inline: { alignment: 'right' }, link: { url: 'https://example.com/map' } });

	const after = parsePub(out.after);
	expect(after.orientation).toBe('landscape');
	expect(after.colorScheme[1]).toBe('1F4E79');
	expect(after.textStyle('Quote')!.character).toMatchObject({ italic: true, fontSizePoints: 14 });
	const master = after.masterPages.find((page) => page.name === 'Chapter')!;
	expect(master.shapes[0]!.text!.fields).toMatchObject([{ kind: 'pageNumber' }]);
	expect(after.pages).toHaveLength(5);
	const page = after.pages[4]!;
	expect([after.pages[0]!.masterId, page.masterId]).toEqual([master.id, master.id]);
	expect(page.shapes[0]!.linkedShapeIds).toHaveLength(2);
	const table = page.shapes.find((shape) => shape.table)!.table!;
	expect(table.columnCount).toBe(3);
	expect(table.cell(0, 0).text.text).toBe('Item Price');
	expect(out.parts).toHaveLength(2);
	expect(out.embedded).toEqual(fileBytes);
	expect(page.shapes.find((shape) => shape.wordArt)!.wordArt).toMatchObject({ text: 'Big sale', style: 'wave1', bold: true });
	expect(page.shapes.find((shape) => shape.object)!.object).toMatchObject({ kind: 'embedded', file: { name: 'new prices.txt' } });
	expect(page.shapes.find((shape) => shape.presetType === 'freeform')!.path).toHaveLength(4);
	const badge = page.shapes.find((shape) => shape.shadow)!;
	expect(badge).toMatchObject({ adjustments: [8000], wrapDistances: { left: 6, top: 6, right: 6, bottom: 6 }, fill: { type: 'gradient' } });
	const photo = page.shapes.find((shape) => shape.pictureFormat?.colorMode === 'grayscale')!;
	expect(photo.crop.left).toBeCloseTo(0.1, 3);
	expect(photo.pictureFormat!.recolor!.color).toEqual({ rgb: '1F4E79' });
	expect(page.shapes.find((shape) => shape.glow)).toMatchObject({ glow: { radiusPoints: 8 }, softEdgePoints: 2, reflection: { distancePoints: 3 }, threeD: { depthPoints: 12 } });
	const flyer = page.shapes.find((shape) => shape.textFit === 'shrink')!;
	expect(flyer.text!.runs[0]!.effective.fontSizePoints).toBe(out.shown.fontSizePoints);
	expect(out.shown.fontSizePoints).toBeLessThan(24);
	expect(out.rowHeights).not.toHaveLength(0);
	expect(page.shapes.find((shape) => shape.html)!.html).toBe('<b>Closed today</b>');
	expect(page.formSettings).toMatchObject({ delivery: 'email', subject: 'Order' });
	expect(parsePub(out.letters).pages.map((item) => item.shapes.map((shape) => shape.text?.text ?? shape.type))).toEqual([['Dear Ann,', 'picture'], ['Dear Bo,', 'picture']]);
	expect(parsePub(out.goods).stories.map((story) => story.text)).toEqual(['Tent', 'Stove', 'Lamp']);
	expect(parsePub(out.createdBytes).pageSize).toEqual({ width: 500, height: 300 });
	expect(parsePub(out.upgradedBytes).pages[0]!.shapes[0]!.text!.text).toBe('Edited');
	expect(out.lost).toEqual([]);
});

it('names only members that exist', () => {
	const types = { publication: PubDocument, page: PubPage, shape: PubShape, text: PubText, table: PubTable, cell: PubTableCell, style: PubTextStyle };
	const missing = [...guide.matchAll(/`(publication|page|shape|text|table|cell|style)\.(\w+)/g)].filter(([, owner, name]) => {
		for (let type = types[owner as keyof typeof types].prototype; type; type = Object.getPrototypeOf(type)) if (Object.hasOwn(type, name!)) return false;
		return true;
	});
	expect(missing.map((match) => match[0])).toEqual([]);
});
