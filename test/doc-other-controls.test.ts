import { describe, expect, it } from 'vitest';

import { createDoc, DocDocument } from '../src/index.js';

const PNG = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFElEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==', 'base64'));
const reopen = (d: DocDocument) => new DocDocument(d.getBytes());
/** Word 16 starts Windows Media Player from a file made this way with the state that the player wrote. */
const player = { classId: '{6BF52A52-394A-11D3-B153-00C04F79FAA6}', progId: 'WMPlayer.OCX.7', state: Uint8Array.of(1, 2, 3), preview: PNG, widthTwips: 2400, heightTwips: 1200 };

describe('ActiveX controls of other libraries', () => {
	it('adds, reads and changes one, and keeps the streams that are not named', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'Before after');
		d.addControl(7, { ...player, state: { Contents: player.state, Extra: Uint8Array.of(9) } });
		const form = d.addControl(0, { type: 'checkBox', caption: 'x' });
		d.addControl(d.paragraphs[0]!.cpEnd - 1, player);
		const [check, first, second] = reopen(d).objects;
		expect([check!.controlName, first!.controlName, second!.controlName]).toEqual(['CheckBox1', 'WMPlayer1', 'WMPlayer2']);
		expect(first!.controlState).toEqual({ classId: player.classId, streams: { Contents: Uint8Array.of(1, 2, 3), Extra: Uint8Array.of(9) } });
		expect(first!.control).toBeUndefined();
		expect(d.fields.map((f) => f.instruction.trim())).toEqual(['CONTROL Forms.CheckBox.1 \\s', 'CONTROL WMPlayer.OCX.7 \\s', 'CONTROL WMPlayer.OCX.7 \\s']);
		const own = d.objects[1]!;
		own.setControlState(Uint8Array.of(7, 7), { preview: PNG });
		d.compact();
		expect(reopen(d).objects[1]!.controlState!.streams).toEqual({ Contents: Uint8Array.of(7, 7), Extra: Uint8Array.of(9) });
		expect(Object.keys(form.controlState!.streams)).toEqual(['contents']);
		expect(() => form.setControlState(Uint8Array.of(1))).toThrow('forms-control');
	});

	it('refuses what cannot be such a control', () => {
		const d = createDoc();
		const before = d.getBytes();
		const add = (change: object) => () => d.addControl(0, { ...player, ...change } as never);
		expect(add({ classId: '6BF52A52' })).toThrow('invalid-class-id');
		expect(add({ progId: 'two words' })).toThrow('invalid-prog-id');
		expect(add({ progId: 'Forms.CheckBox.1' })).toThrow('forms-control');
		expect(add({ preview: undefined })).toThrow('control-needs-preview');
		expect(add({ state: {} })).toThrow('invalid-control-state');
		expect(add({ state: { 'a/b': PNG } })).toThrow('invalid-control-state');
		expect(add({ state: { '\u0003ObjInfo': PNG } })).toThrow('invalid-control-state');
		expect(add({ name: '1x' })).toThrow('invalid-control-name');
		expect(d.getBytes()).toEqual(before);
		const object = d.addObject(0, { data: PNG, fileName: 'a.png' } as never);
		expect(object.controlState).toBeUndefined();
		expect(() => object.setControlState(PNG)).toThrow('not-a-control');
	});
});
