import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
interface Reported {
	readonly name: string;
	readonly shadow: { visible: boolean; type: number; x: number; y: number; blur: number; transparency: number; color: number };
	readonly glow: { visible: boolean; radius: number; transparency: number };
	readonly softEdge: number;
	readonly reflection: { visible: boolean; blur: number; offset: number; size: number; transparency: number };
	readonly threeD?: { depth: number; material: number; light: number; rotationX: number; rotationY: number; contour: number; top: number[]; bottom: number[] };
	readonly recolored?: boolean;
	readonly keepsBlack?: boolean;
}
const expected = JSON.parse(new TextDecoder().decode(load('effects.expected.json'))) as Reported[];
/** Shadows that lie inside the shape, which Publisher reports as not visible. */
const INNER = [36];
const LIGHTS = ['topLeft', 'top', 'topRight', 'left', 'none', 'right', 'bottomLeft', 'bottom', 'bottomRight'];
const MATERIALS = ['matte', 'plastic', 'metal', 'wireframe'];
const BEVELS = ['none', 'relaxedInset', 'circle', 'slope', 'cross', 'angle'];

function matches(shapes: readonly PubShape[]): void {
	expect(shapes).toHaveLength(expected.length);
	expected.forEach((report, i) => {
		const shape = shapes[i]!;
		const { shadow, glow, reflection, threeD } = shape;
		if (report.shadow.visible || INNER.includes(report.shadow.type)) {
			expect(shadow!.type === 'inner').toBe(INNER.includes(report.shadow.type));
			expect(shadow!.opacity).toBeCloseTo(1 - report.shadow.transparency, 3);
			expect(shadow!.blurPoints ?? 0).toBeCloseTo(report.shadow.blur, 2);
			if (shadow!.type === 'offset') expect([shadow!.offsetX, shadow!.offsetY].map((side) => Math.round(side * 100))).toEqual([report.shadow.x, report.shadow.y].map((side) => Math.round(side * 100)));
		} else expect(shadow).toBeUndefined();
		expect(glow && [glow.radiusPoints, Math.round(glow.opacity * 1000)]).toEqual(report.glow.visible ? [report.glow.radius, Math.round((1 - report.glow.transparency) * 1000)] : undefined);
		expect(shape.softEdgePoints).toBe(report.softEdge || undefined);
		expect(reflection && [reflection.blurPoints, reflection.distancePoints, Math.round(reflection.size * 1000), Math.round(reflection.opacity * 1000)]).toEqual(
			report.reflection.visible ? [report.reflection.blur, report.reflection.offset, Math.round(report.reflection.size * 10), Math.round((1 - report.reflection.transparency) * 1000)] : undefined,
		);
		if (report.threeD) {
			const { depth, material, light, rotationX, rotationY, contour, top, bottom } = report.threeD;
			expect(threeD).toMatchObject({ depthPoints: depth, material: MATERIALS[material - 1], lightDirection: LIGHTS[light - 1], rotationX, rotationY });
			expect(threeD!.contour.widthPoints).toBe(contour);
			expect(threeD!.bevelTop).toEqual({ type: BEVELS[top[0]! - 1], heightPoints: top[1], widthPoints: top[2] });
			expect(threeD!.bevelBottom).toEqual({ type: BEVELS[bottom[0]! - 1], heightPoints: bottom[1], widthPoints: bottom[2] });
		} else expect(threeD).toBeUndefined();
		if (report.recolored !== undefined) expect(shape.pictureFormat.recolor).toEqual({ color: { scheme: 1, rgb: '5B9BD5' }, keepBlack: report.keepsBlack });
	});
}
const reopened = (document: PubDocument): PubDocument => parsePub(document.serialize());

describe('effects that Publisher saved', () => {
	it('read as Publisher reports them', () => matches(parsePub(load('effects.pub')).pages[0]!.shapes));
	it('stay as they are through an edit beside them', () => {
		const document = parsePub(load('effects.pub'));
		document.pages[0]!.addShape('ellipse', { x: 300, y: 600, width: 50, height: 50 }).delete();
		matches(reopened(document).pages[0]!.shapes);
	});
	it('can be written with the values that were read', () => {
		const source = parsePub(load('effects.pub')).pages[0]!.shapes;
		const document = createPub();
		const made = source.filter((shape) => shape.type !== 'picture').map((shape, i) => {
			const copy = document.pages[0]!.addShape('rectangle', { x: 20 + (i % 6) * 90, y: 20 + Math.floor(i / 6) * 90, width: 50, height: 40 });
			if (shape.shadow) copy.setShadow(shape.shadow);
			if (shape.glow) copy.setGlow(shape.glow);
			if (shape.softEdgePoints) copy.softEdgePoints = shape.softEdgePoints;
			if (shape.reflection) copy.setReflection(shape.reflection);
			if (shape.threeD) copy.setThreeD(shape.threeD);
			return shape;
		});
		reopened(document).pages[0]!.shapes.forEach((shape, i) => {
			const other = made[i]!;
			// A shadow without a colour takes that of the shape, which cannot be stated for a new one.
			if (other.shadow && !other.shadow.color) expect(shape.shadow).toMatchObject(other.shadow);
			else expect(shape.shadow).toEqual(other.shadow);
			for (const effect of ['glow', 'softEdgePoints', 'reflection', 'threeD'] as const) expect([i, effect, shape[effect]]).toEqual([i, effect, other[effect]]);
		});
	});
});

describe('effects of new shapes', () => {
	const shape = (document = createPub()): { document: PubDocument; shape: PubShape } => ({ document, shape: document.pages[0]!.addShape('rectangle', { x: 50, y: 50, width: 80, height: 60 }) });

	it('has the 43 ready-made shadows of Publisher', () => {
		const { document, shape: first } = shape();
		const reports = new Map(expected.map((report) => [report.shadow.type, report.shadow]));
		for (let preset = 1; preset <= 43; preset++) {
			first.setShadow({ preset });
			const saved = reopened(document).pages[0]!.shapes[0]!.shadow!;
			const report = reports.get(preset);
			if (!report) continue;
			expect([preset, Math.round(saved.opacity * 1000), Math.round((saved.blurPoints ?? 0) * 100)]).toEqual([preset, Math.round((1 - report.transparency) * 1000), Math.round(report.blur * 100)]);
		}
		expect(() => first.setShadow({ preset: 44 })).toThrow(UnsupportedOle2EditError);
	});
	it('changes one value at a time and takes the effect away again', () => {
		const { document, shape: one } = shape();
		one.setGlow({ color: { rgb: 'FF8800' }, radiusPoints: 12 });
		one.setGlow({ opacity: 0.5 });
		one.setReflection({ distancePoints: 3 });
		one.softEdgePoints = 4;
		one.setThreeD({ depthPoints: 20, bevelTop: { type: 'circle', widthPoints: 6, heightPoints: 6 } });
		one.setThreeD({ material: 'metal' });
		let saved = reopened(document).pages[0]!.shapes[0]!;
		expect(saved.glow).toEqual({ color: { rgb: 'FF8800' }, opacity: 0.5, radiusPoints: 12 });
		expect(saved.reflection!.distancePoints).toBe(3);
		expect(saved.softEdgePoints).toBe(4);
		expect(saved.threeD).toMatchObject({ depthPoints: 20, material: 'metal', bevelTop: { type: 'circle', widthPoints: 6, heightPoints: 6 } });
		one.setGlow(null);
		one.setReflection(null);
		one.softEdgePoints = undefined;
		one.setThreeD(null);
		saved = reopened(document).pages[0]!.shapes[0]!;
		expect([saved.glow, saved.reflection, saved.softEdgePoints, saved.threeD]).toEqual([undefined, undefined, undefined, undefined]);
	});
	it('recolours a picture and brings its colours back', () => {
		const document = parsePub(load('effects.pub'));
		const picture = document.pages[0]!.shapes.at(-1)!;
		picture.setPictureFormat({ recolor: { color: { rgb: '20A040' }, keepBlack: false } });
		expect(reopened(document).pages[0]!.shapes.at(-1)!.pictureFormat.recolor).toEqual({ color: { rgb: '20A040' }, keepBlack: false });
		picture.setPictureFormat({ recolor: null });
		expect(reopened(document).pages[0]!.shapes.at(-1)!.pictureFormat.recolor).toBeUndefined();
	});
	it('refuses values Publisher does not take', () => {
		const { document, shape: one } = shape();
		const text = document.pages[0]!.addTextBox({ x: 200, y: 50, width: 80, height: 60 });
		for (const change of [
			() => one.setGlow({ radiusPoints: -1 }),
			() => one.setGlow({ opacity: 2 }),
			() => one.setReflection({ size: 3 }),
			() => (one.softEdgePoints = Number.NaN),
			() => one.setThreeD({ material: 'glass' as 'metal' }),
			() => one.setThreeD({ bevelTop: { type: 'square' as 'circle' } }),
			() => one.setShadow({ opacity: -0.1 }),
			() => text.setThreeD({ depthPoints: 10 }),
		])
			expect(change).toThrow(UnsupportedOle2EditError);
	});
});
