import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { createVsd, parseVsd, upgradeVsd, VsdPage, VsdShape, VsdDocument } from '../src/index.js';

const guide = readFileSync(new URL('../docs/formats/visio.md', import.meta.url), 'utf8');

it('runs the examples of the Visio guide', () => {
	const file = (name: string): Uint8Array =>
		new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}.vsd`, import.meta.url)));
	const code = [...guide.matchAll(/```ts\r?\n([\s\S]*?)```/g)]
		.map((match) => match[1]!)
		.join('')
		.replace(/^import .*$/gm, '')
		// The only TypeScript syntax in the examples.
		.replaceAll('transform!', 'transform');
	const run = new Function(
		'parseVsd',
		'createVsd',
		'upgradeVsd',
		'vsdBytes',
		'flowBytes',
		'oldBytes',
		`${code}\nreturn { drawing, flow, start, end, connector, plan, room, upgrade };`,
	);
	const result = run(
		parseVsd,
		createVsd,
		upgradeVsd,
		file('native-visio16-v11'),
		file('native-rich'),
		file('../vsd-legacy/v5_Connection_Types'),
	);
	const { drawing, flow, start, end, connector, plan, room, upgrade } = result;
	expect(parseVsd(plan.getBytes()).page(0).shape(room.id).text).toBe('Room\n');
	expect(plan.pages.map(({ name }: VsdPage) => name)).toEqual(['Plan', 'Back']);
	expect(upgrade.document.pages.at(-1).name).toBe('Notes');
	expect(upgrade.lost).toEqual(['printer settings']);
	expect(parseVsd(drawing.getBytes()).pages[0]!.shapes[0]!.text).toBe('World\n\n');
	const page = parseVsd(flow.getBytes()).pages.find((item) => item.name === 'Flow')!;
	expect(page.name).toBe('Flow');
	expect(page.connections).toEqual([
		{ connectorId: connector.id, end: 'begin', shapeId: start.id },
		{ connectorId: connector.id, end: 'end', shapeId: end.id },
	]);
	expect(page.shape(connector.id).endpoints).toEqual({ beginX: 3, beginY: 4, endX: 7, endY: 4 });
	expect(page.shape(start.id).properties[0]).toMatchObject({ name: 'Owner', value: 'Ana' });
});

it('names only members that exist', () => {
	const members = new Set(
		[VsdPage, VsdShape, VsdDocument].flatMap((type) => Object.getOwnPropertyNames(type.prototype)),
	);
	const names = [...guide.matchAll(/`(?:page|shape|doc|line)\.(\w+)/g)].map((match) => match[1]!);
	const calls = [...guide.matchAll(/`((?:set|add|delete|rename)[A-Z]\w+)/g)].map((match) => match[1]!);
	expect([...names, ...calls].filter((name) => !members.has(name))).toEqual([]);
});
