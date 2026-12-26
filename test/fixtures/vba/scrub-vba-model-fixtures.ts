/**
 * Takes the name of the user's home folder out of the documents that generate-vba-model-fixtures.ps1
 * made. Office notes there where it keeps the type library of the form controls. Every length stays.
 *
 *   bun test/fixtures/vba/scrub-vba-model-fixtures.ts
 */
import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { basename, join } from 'node:path';
import { constants, deflateSync, inflateSync } from 'node:zlib';
import { buildCompoundFile, listCompoundFile } from '../../../src/ole2-tree-write.js';
import { compressVbaContainer, decompressVbaContainer } from '../../../src/vba-compression.js';

const FOLDER = /(C:\\Users\\)([^\\\0]+)(?=\\)/gi;
const NEUTRAL = 'FIXTURE~1XXXXXXXXXXXXXXXXXXXXXXXXXXXXXX';
const replace = (text: string): string => text.replace(FOLDER, (_, start: string, name: string) => start + (name.length === 8 ? 'FIXTUR~1' : NEUTRAL.slice(0, name.length)));

function scrub(bytes: Uint8Array): Uint8Array {
	let buffer = Buffer.from(replace(Buffer.from(bytes).toString('latin1')), 'latin1');
	// Text of two bytes a character, at even and odd places.
	for (const start of [0, 1]) {
		const end = start + ((buffer.length - start) & ~1);
		buffer = Buffer.concat([buffer.subarray(0, start), Buffer.from(replace(buffer.subarray(start, end).toString('utf16le')), 'utf16le'), buffer.subarray(end)]);
	}
	return new Uint8Array(buffer);
}

function scrubFile(file: Uint8Array): Uint8Array {
	const { nodes, options } = listCompoundFile(file);
	return buildCompoundFile(
		nodes.map((node) => {
			if (!node.data) return node;
			const name = node.path.at(-1)!;
			if (name === 'dir') return { ...node, data: compressVbaContainer(scrub(decompressVbaContainer(node.data))) };
			return { ...node, data: name === 'PowerPoint Document' ? scrubSlides(node.data) : scrub(node.data) };
		}),
		options,
	);
}

/** The compressed compound files in a presentation (ExOleObjStg, instance 1) keep their size. */
function scrubSlides(input: Uint8Array): Uint8Array {
	const stream = scrub(input);
	const view = new DataView(stream.buffer);
	for (let at = 0; at + 8 <= stream.length; at += 8 + view.getUint32(at + 4, true)) {
		if (view.getUint16(at + 2, true) !== 0x1011 || view.getUint16(at, true) >> 4 !== 1) continue;
		const data = stream.subarray(at + 12, at + 8 + view.getUint32(at + 4, true));
		// PowerPoint leaves out the end of the compressed data.
		const file = new Uint8Array(inflateSync(data, { finishFlush: constants.Z_SYNC_FLUSH }));
		const next = scrubFile(file);
		if (Buffer.from(next).equals(file) || next.length !== file.length) continue;
		const packed = deflateSync(next, { level: 9 });
		if (packed.length > data.length) throw new Error('The scrubbed storage does not fit');
		data.fill(0);
		data.set(packed);
	}
	return stream;
}

const home = basename(homedir()).toLowerCase();
const short = `${home.slice(0, 6)}~`;
for (const name of readdirSync(import.meta.dirname).filter((item) => /^model-.*\.(?:xls|doc|ppt|vsd)$/.test(item))) {
	const path = join(import.meta.dirname, name);
	const bytes = scrubFile(new Uint8Array(readFileSync(path)));
	const text = Buffer.from(bytes).toString('latin1').toLowerCase().replaceAll('\0', '');
	if (text.includes(home) || text.includes(short)) throw new Error(`${name} still names the user`);
	writeFileSync(path, bytes);
	console.log(name, bytes.length);
}
