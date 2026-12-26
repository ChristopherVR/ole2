import { describe, expect, it } from 'vitest';
import { attribute, child, elements, escapeXml, parseXml, setAttribute, textOf, unescapeXml, writeXml, XmlError } from '../src/ppt/ooxml/xml.js';
import { ZipError, ZipPackage } from '../src/ppt/ooxml/zip.js';
import { editing, fixture } from './ppt-editing-helpers.js';
import { PptDocument } from '../src/ppt-document.js';

const encode = (text: string): Uint8Array => new TextEncoder().encode(text);
const decode = (bytes: Uint8Array | undefined): string => new TextDecoder().decode(bytes);
/** Bytes of a package that PowerPoint wrote. */
const native = (): Uint8Array => new PptDocument(fixture('ppt/ooxml-copies.ppt')).slides[0]!.shapes.find((shape) => shape.name === 'Picture')!.ooxmlCopy!.data;

describe('ZIP packages inside binary records', () => {
	it('keeps untouched parts byte for byte', () => {
		const bytes = native();
		expect(Buffer.compare(new ZipPackage(bytes).serialize(), bytes)).toBe(0);
		const edited = new ZipPackage(bytes);
		const names = edited.names;
		edited.set('drs/downrev.xml', encode('<a/>'));
		edited.set('new/part.bin', new Uint8Array(100000).fill(7));
		const again = new ZipPackage(edited.serialize());
		expect(again.names).toEqual([...names, 'new/part.bin']);
		expect(decode(again.read('drs/downrev.xml'))).toBe('<a/>');
		expect(again.read('new/part.bin')).toEqual(new Uint8Array(100000).fill(7));
		const original = new ZipPackage(bytes);
		for (const name of names.filter((item) => item !== 'drs/downrev.xml')) expect(again.read(name)).toEqual(original.read(name));
	});
	it('removes parts', () => {
		const edited = new ZipPackage(native());
		edited.set('drs/downrev.xml', null);
		expect(edited.read('drs/downrev.xml')).toBeUndefined();
		expect(new ZipPackage(edited.serialize()).has('drs/downrev.xml')).toBe(false);
	});
	it('refuses damaged packages without other errors', () => {
		const bytes = native();
		expect(() => new ZipPackage(new Uint8Array())).toThrow(ZipError);
		expect(() => new ZipPackage(encode('not a package at all, but long enough'))).toThrow(ZipError);
		for (let at = 0; at < bytes.length; at += 7) {
			const damaged = bytes.slice();
			damaged[at]! ^= 0xff;
			try {
				const read = new ZipPackage(damaged);
				for (const name of read.names) read.read(name);
			} catch (error) {
				expect(error).toBeInstanceOf(ZipError);
			}
			expect(() => new ZipPackage(bytes.subarray(0, at))).toThrow(ZipError);
		}
	});
	it('refuses entries that overlap or repeat', () => {
		const bytes = native();
		const view = new DataView(bytes.buffer, bytes.byteOffset);
		const end = bytes.length - 22;
		const first = view.getUint32(end + 16, true);
		const second = first + 46 + view.getUint16(first + 28, true) + view.getUint16(first + 30, true) + view.getUint16(first + 32, true);
		view.setUint32(second + 42, view.getUint32(first + 42, true), true);
		expect(() => new ZipPackage(bytes)).toThrow(/overlap/);
	});
});

describe('XML that keeps what it does not know', () => {
	const source = `<?xml version="1.0"?>\r\n<!-- note --><p:sp xmlns:p='urn:p'  a = "1"><x:y  z='a>b' ><![CDATA[<raw>]]>&#x41;&amp;</x:y><empty /><open></open>\n</p:sp>\n`;
	it('writes back the same text', () => {
		expect(writeXml(parseXml(source))).toBe(source);
	});
	it('changes only the attribute that is set', () => {
		const document = parseXml(source);
		setAttribute(document.root, 'a', 'x"<&');
		expect(attribute(document.root, 'a')).toBe('x"<&');
		expect(attribute(parseXml(writeXml(document)).root, 'a')).toBe('x"<&');
		setAttribute(document.root, 'a', undefined);
		expect(attribute(document.root, 'a')).toBeUndefined();
		expect(writeXml(document)).toContain(`<x:y  z='a>b' ><![CDATA[<raw>]]>&#x41;&amp;</x:y><empty /><open></open>`);
	});
	it('reads text and entities', () => {
		expect(textOf(child(parseXml('<a><b>1&lt;<c>2</c>&#51;</b></a>').root, 'b')!)).toBe('1<23');
		expect(unescapeXml(escapeXml('<a & "b">'))).toBe('<a & "b">');
		expect(elements(parseXml(source).root).map((item) => item.name)).toEqual(['x:y', 'empty', 'open']);
	});
	it.each(['', 'text', '<a>', '<a></b>', '<a/><b/>', '<a b></a>', '<a b=1/>', '<!DOCTYPE a><a/>', '<a><!-- </a>', '<a "></a>', '<a <b/></a>', '</a>', '<1/>', '<a'.repeat(3)])('refuses %j', (text) => {
		expect(() => parseXml(text)).toThrow(XmlError);
	});
	it('bounds the depth', () => {
		expect(() => parseXml('<a>'.repeat(1000) + '</a>'.repeat(1000))).toThrow(/nesting/);
	});
});

it('reports no copy where there is none', () => {
	expect(editing().slides[0]!.shapes.filter((shape) => !shape.mirrored).every((shape) => shape.ooxmlCopy === undefined)).toBe(true);
});
