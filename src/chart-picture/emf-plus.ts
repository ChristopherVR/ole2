/**
 * Plays EMF+ records ([MS-EMFPLUS] 2.3), which stand in comments of enhanced
 * metafiles. Excel draws them instead of the other records where a file has both.
 *
 * @module chart-picture/emf-plus
 */

import { joined, textWidth, type Point, type Stroke, type TextStyle } from './emf-canvas.js';
import { bezier, curveThrough, meanOf, PlusGap, PlusReader, rampAt, readObject, type PlusBrush, type PlusColor, type PlusFont, type PlusFormat, type PlusObject, type PlusPart, type PlusPen, type PlusRegion, type Ramp } from './emf-plus-objects.js';
import type { Budget } from './metafile-budget.js';
import { clipOf, type Clip, type ClipMode } from './metafile-clip.js';
import type { Drawing } from './metafile.js';
import { curve, IDENTITY, times, type Matrix, type Player } from './metafile-player.js';
import type { Frame } from './paint.js';

type Shade = readonly [red: number, green: number, blue: number, opacity: number];
interface PlusState {
	world: Matrix;
	/** Units of the page to the pixel. */
	page: number;
	/** What containers around the drawing do to it. */
	base: Matrix;
	clip: Clip;
}
const MODES: readonly ClipMode[] = ['replace', 'and', 'or', 'xor', 'exclude', 'complement'];
const MAX_SAMPLED = 160_000;
/** The colours along a ramp. */
const SHADES = new WeakMap<readonly Ramp[], Shade[]>();
const sizeOf = (parts: readonly PlusPart[]): number => parts.reduce((sum, { points }) => sum + points.length + 1, 0);
/** Dots of patterns to the point. */
const DOTS = 96 / 72;
const RADIANS = Math.PI / 180;
/** The width of the space before a text, in parts of its size. */
const LEAD = 1 / 6;

const inverse = ([a, b, c, d, e, f]: Matrix): Matrix | undefined => {
	const area = a * d - b * c;
	return Math.abs(area) < 1e-12 ? undefined : [d / area, -b / area, -c / area, a / area, (c * f - d * e) / area, (b * e - a * f) / area];
};
const placed = ([a, b, c, d, e, f]: Matrix, [x, y]: Point): Point => [x * a + y * c + e, x * b + y * d + f];
const shadeOf = ({ rgb, opacity }: PlusColor): Shade => [Number.parseInt(rgb.slice(0, 2), 16) / 255, Number.parseInt(rgb.slice(2, 4), 16) / 255, Number.parseInt(rgb.slice(4, 6), 16) / 255, opacity];
/** A place in a picture that repeats, or repeats mirrored; undefined outside of one that does not. */
function wrapped(value: number, mirrored: boolean): number {
	const part = value - Math.floor(value);
	return mirrored && Math.floor(value) % 2 ? 1 - part : part;
}

export class PlusPlayer {
	/** The other records count too: a program asked for the device in between. */
	plain = false;
	readonly #objects: (PlusObject | undefined)[] = [];
	/** The metafiles among the objects, each played once. */
	readonly #inner = new WeakMap<Uint8Array, { drawing: Drawing | undefined; drawn: boolean }>();
	readonly #saved = new Map<number, PlusState>();
	#state: PlusState = { world: IDENTITY, page: 1, base: IDENTITY, clip: undefined };
	#dpi = 96;
	#both = false;
	#part: { id: number; type: number; size: number; data: Uint8Array[]; known: number } | undefined;

	/** `read` plays a metafile inside this one. */
	constructor(readonly whole: Frame, readonly player: Player, readonly read: (data: Uint8Array, outer: Budget) => Drawing | undefined) {}

	/** Play the records of a comment. False when the file has other records that show what this one cannot. */
	comment(record: Uint8Array): boolean {
		if (record.length < 28 || String.fromCharCode(...record.subarray(12, 16)) !== 'EMF+') return true;
		const view = new DataView(record.buffer, record.byteOffset, record.byteLength);
		const end = Math.min(record.length, 12 + view.getUint32(8, true));
		for (let at = 16; at + 12 <= end; ) {
			const [type, flags, size, length] = [view.getUint16(at, true), view.getUint16(at + 2, true), view.getUint32(at + 4, true), view.getUint32(at + 8, true)];
			if (size < 12 || at + size > end || length > size - 12) break;
			this.plain = type === 0x4004;
			this.player.budget.spend('records', 1);
			try {
				this.#play(type, flags, new PlusReader(record.subarray(at + 12, at + 12 + length)));
			} catch (error) {
				if (!(error instanceof PlusGap)) throw error;
				if (this.#both) return false;
			}
			at += size;
		}
		return true;
	}

	#matrix(): Matrix {
		const { world, page, base } = this.#state;
		return times(times(world, [page, 0, 0, page, 0, 0]), base);
	}
	#unit(unit: number): number {
		return ({ 3: this.#dpi / 72, 4: this.#dpi, 5: this.#dpi / 300, 6: this.#dpi / 25.4 } as Record<number, number>)[unit] ?? 1;
	}
	#find<T extends PlusObject['type']>(id: number, type: T): Extract<PlusObject, { type: T }> {
		const found = this.#objects[id & 0xff];
		if (found?.type !== type) throw new PlusGap(type);
		return found as Extract<PlusObject, { type: T }>;
	}
	#brush(r: PlusReader, flags: number): PlusBrush {
		return flags & 0x8000 ? { kind: 'solid', color: r.color() } : this.#find(r.u32(), 'brush').value;
	}
	#points(r: PlusReader, count: number, flags: number): Point[] {
		return flags & 0x800 ? r.steps(count) : r.points(count, (flags & 0x4000) !== 0);
	}

	#play(type: number, flags: number, r: PlusReader): void {
		const id = flags & 0xff;
		const small = (flags & 0x4000) !== 0;
		const state = this.#state;
		const move = (matrix: Matrix): void => {
			state.world = flags & 0x2000 ? times(state.world, matrix) : times(matrix, state.world);
		};
		const boxed = ([x, y, w, h]: readonly [number, number, number, number]): PlusPart => ({ closed: true, points: [[x, y], [x + w, y], [x + w, y + h], [x, y + h]] });
		/** A part of an ellipse from degrees that run clockwise. */
		const round = ([x, y, w, h]: readonly [number, number, number, number], from = 0, sweep = 360): Point[] => {
			// Angles are those of the picture, not of a circle that is stretched.
			const real = (degrees: number): number => {
				const turns = Math.floor((degrees + 180) / 360);
				const angle = degrees * RADIANS;
				return Math.atan2(Math.sin(angle) * w, Math.cos(angle) * h) + turns * Math.PI * 2;
			};
			const start = real(from);
			return curve(x + w / 2, y + h / 2, w / 2, h / 2, start, Math.abs(sweep) >= 360 ? Math.PI * 2 : real(from + sweep) - start);
		};
		switch (type) {
			case 0x4001: {
				r.u32();
				r.u32();
				this.#dpi = Math.max(1, Math.min(10_000, r.u32())) || 96;
				this.#both = (flags & 1) !== 0;
				return;
			}
			case 0x4008: return this.#keep(flags, r);
			case 0x4009: {
				const { x, y, w, h } = this.whole;
				return this.#fill([boxed([x - w, y - h, w * 3, h * 3])], { kind: 'solid', color: r.color() }, false, IDENTITY);
			}
			case 0x400a: {
				const brush = this.#brush(r, flags);
				const count = r.count(r.u32(), small ? 8 : 16);
				for (let i = 0; i < count; i++) this.#fill([boxed(r.box(small))], brush);
				return;
			}
			case 0x400b: {
				const { value } = this.#find(id, 'pen');
				const count = r.count(r.u32(), small ? 8 : 16);
				for (let i = 0; i < count; i++) this.#stroke([boxed(r.box(small))], value);
				return;
			}
			case 0x400c: {
				const brush = this.#brush(r, flags);
				return this.#fill([{ closed: true, points: this.#points(r, r.u32(), flags) }], brush, (flags & 0x2000) !== 0);
			}
			case 0x400d: return this.#stroke([{ closed: (flags & 0x2000) !== 0, points: this.#points(r, r.u32(), flags) }], this.#find(id, 'pen').value);
			case 0x400e: {
				const brush = this.#brush(r, flags);
				return this.#fill([{ closed: true, points: round(r.box(small)) }], brush);
			}
			case 0x400f: return this.#stroke([{ closed: true, points: round(r.box(small)).slice(0, -1) }], this.#find(id, 'pen').value);
			case 0x4010:
			case 0x4011:
			case 0x4012: {
				const brush = type === 0x4010 ? this.#brush(r, flags) : undefined;
				const [from, sweep, box] = [r.f32(), r.f32(), r.box(small)];
				const arc = round(box, from, sweep);
				const pie: PlusPart = { closed: true, points: [[box[0] + box[2] / 2, box[1] + box[3] / 2], ...arc] };
				if (brush) return this.#fill([pie], brush);
				return this.#stroke([type === 0x4011 ? pie : { closed: false, points: arc }], this.#find(id, 'pen').value);
			}
			case 0x4013: {
				const brush = this.#brush(r, flags);
				const old = state.clip;
				state.clip = this.player.combined(old, this.#region(this.#find(id, 'region').value), 'and');
				const { x, y, w, h } = this.whole;
				this.#fill([boxed([x, y, w, h])], brush, false, IDENTITY);
				state.clip = old;
				return;
			}
			case 0x4014: {
				const brush = this.#brush(r, flags);
				return this.#fill(this.#find(id, 'path').value, brush);
			}
			case 0x4015: {
				const pen = this.#find(r.u32(), 'pen').value;
				return this.#stroke(this.#find(id, 'path').value, pen);
			}
			case 0x4016: {
				const [brush, tension] = [this.#brush(r, flags), r.f32()];
				return this.#fill([{ closed: true, points: curveThrough(this.#points(r, r.u32(), flags), tension, true) }], brush, (flags & 0x2000) !== 0);
			}
			case 0x4017: {
				const tension = r.f32();
				return this.#stroke([{ closed: true, points: curveThrough(this.#points(r, r.u32(), flags), tension, true).slice(0, -1) }], this.#find(id, 'pen').value);
			}
			case 0x4018: {
				const [tension, offset, count] = [r.f32(), r.u32(), r.u32()];
				const line = curveThrough(this.#points(r, r.u32(), flags), tension, false);
				return this.#stroke([{ closed: false, points: line.slice(offset * 14, (offset + count) * 14 + 1) }], this.#find(id, 'pen').value);
			}
			case 0x4019: {
				const points = this.#points(r, r.u32(), flags);
				const line = points.slice(0, 1);
				for (let i = 0; i + 3 < points.length; i += 3) line.push(...bezier(points[i]!, points[i + 1]!, points[i + 2]!, points[i + 3]!));
				return this.#stroke([{ closed: false, points: line }], this.#find(id, 'pen').value);
			}
			case 0x401a:
			case 0x401b: {
				r.u32();
				r.i32();
				const source = r.box();
				let corners: Point[];
				if (type === 0x401a) {
					const [x, y, w, h] = r.box(small);
					corners = [[x, y], [x + w, y], [x, y + h]];
				} else corners = this.#points(r, r.u32(), flags).slice(0, 3);
				return this.#image(id, source, corners);
			}
			case 0x401c: {
				const brush = this.#brush(r, flags);
				const format = this.#objects[r.u32() & 0xff];
				const length = r.u32();
				const box = r.box();
				const text = new TextDecoder('utf-16le').decode(r.bytes(length * 2));
				return this.#string(text, box, this.#find(id, 'font').value, brush, format?.type === 'format' ? format.value : undefined);
			}
			case 0x4036: {
				const brush = this.#brush(r, flags);
				const [options, own, count] = [r.u32(), r.u32(), r.u32()];
				const codes = Array.from({ length: r.count(count, 2) }, () => r.u16());
				if (count % 2 && r.left % 8) r.u16();
				const places = r.points(options & 4 ? 1 : count, false);
				const matrix = own ? r.matrix() : IDENTITY;
				// Numbers of glyphs say nothing without the font.
				if (!(options & 1) || options & 2) throw new PlusGap('glyphs');
				const font = this.#find(id, 'font').value;
				const old = state.world;
				state.world = times(matrix, old);
				if (options & 4) this.#text(String.fromCharCode(...codes), places[0]!, font, brush);
				else codes.forEach((code, i) => this.#text(String.fromCharCode(code), places[i]!, font, brush));
				state.world = old;
				return;
			}
			case 0x4025: this.#saved.set(r.u32(), { ...state }); return;
			case 0x4026:
			case 0x4029: {
				const old = this.#saved.get(r.u32());
				if (old) this.#state = { ...old };
				return;
			}
			case 0x4027:
			case 0x4028: {
				const [to, from] = type === 0x4027 ? [r.box(), r.box()] : [undefined, undefined];
				this.#saved.set(r.u32(), { ...state });
				const page = this.#unit(id);
				const inner: Matrix = to && from ? times([page, 0, 0, page, 0, 0], [to[2] / (from[2] * page || 1), 0, 0, to[3] / (from[3] * page || 1), to[0] - (from[0] * to[2]) / (from[2] || 1), to[1] - (from[1] * to[3]) / (from[3] || 1)]) : IDENTITY;
				state.base = times(inner, this.#matrix());
				[state.world, state.page] = [IDENTITY, 1];
				return;
			}
			case 0x402a: state.world = r.matrix(); return;
			case 0x402b: state.world = IDENTITY; return;
			case 0x402c: return move(r.matrix());
			case 0x402d: return move([1, 0, 0, 1, r.f32(), r.f32()]);
			case 0x402e: return move([r.f32(), 0, 0, r.f32(), 0, 0]);
			case 0x402f: {
				const angle = r.f32() * RADIANS;
				return move([Math.cos(angle), Math.sin(angle), -Math.sin(angle), Math.cos(angle), 0, 0]);
			}
			case 0x4030: state.page = r.f32() * this.#unit(id); return;
			case 0x4031: state.clip = undefined; return;
			case 0x4032:
			case 0x4033:
			case 0x4034: {
				const mode = MODES[(flags >> 8) & 15] ?? 'replace';
				const region: PlusRegion = type === 0x4032 ? { kind: 'shape', parts: [boxed(r.box())] } : type === 0x4033 ? { kind: 'shape', parts: this.#find(id, 'path').value } : this.#find(id, 'region').value;
				state.clip = this.player.combined(state.clip, this.#region(region), mode);
				return;
			}
			case 0x4035: {
				const [from, to] = [placed(this.#matrix(), [0, 0]), placed(this.#matrix(), [r.f32(), r.f32()])];
				state.clip = this.player.movedClip(state.clip, to[0] - from[0], to[1] - from[1]);
				return;
			}
			default:
				if (type === 0x4037 || type > 0x403a) throw new PlusGap('record');
		}
	}
	#keep(flags: number, r: PlusReader): void {
		const [id, type] = [flags & 0xff, (flags >> 8) & 0x7f];
		let data = r.data;
		if (flags & 0x8000) {
			const size = r.u32();
			if (this.#part?.id !== id || this.#part.type !== type || this.#part.size !== size) this.#part = { id, type, size, data: [], known: 0 };
			this.#part.data.push(r.data.subarray(4));
			const known = (this.#part.known += r.data.length - 4);
			if (known < size) return;
			data = new Uint8Array(known);
			let at = 0;
			for (const piece of this.#part.data) {
				data.set(piece, at);
				at += piece.length;
			}
		}
		this.#part = undefined;
		this.#objects[id] = undefined;
		this.#objects[id] = readObject(type, data, (pixels) => this.player.budget.spend('pixels', pixels));
	}

	#region(region: PlusRegion): Clip {
		if (region.kind === 'pair') return this.player.combined(this.#region(region.a), this.#region(region.b), region.mode);
		if (region.kind !== 'shape') return region.kind === 'all' ? undefined : [];
		this.player.count(sizeOf(region.parts));
		const m = this.#matrix();
		const parts = region.parts.filter(({ points }) => points.length > 2).map(({ points }) => points.map((point) => placed(m, point)));
		return clipOf(parts.length ? joined(parts) : []);
	}
	#fill(parts: readonly PlusPart[], brush: PlusBrush, winding = false, m = this.#matrix()): void {
		this.player.count(sizeOf(parts));
		const known = parts.filter(({ points }) => points.length > 2);
		if (!known.length) return;
		const area = joined(known.map(({ points }) => points.map((point) => placed(m, point))));
		const mean = meanOf(brush);
		if (brush.kind === 'solid' && !mean.opacity) return;
		this.player.note(area, mean.rgb);
		const { clip } = this.#state;
		const { rgb, opacity } = mean;
		const colors = brush.kind === 'solid' ? undefined : this.#colors(brush);
		// How much there is to look at for each pixel.
		const each = brush.kind === 'path' ? brush.edge.length + brush.factors.length + (brush.ramp?.length ?? 0) : 1;
		const plain = brush.kind === 'hatch' && brush.fore.opacity === 1 && brush.back.opacity === 1 ? { rows: brush.rows, rgb: brush.fore.rgb, back: brush.back.rgb } : undefined;
		this.player.step((canvas, to, _scale, from) => {
			const points = area.map(to);
			const paint = (): void => {
				if (plain) canvas.polygon(points, plain);
				else if (!colors || !canvas.sampled(points, (x, y, step) => colors(from([x, y]), [x, y], step), MAX_SAMPLED, each)) canvas.polygon(points, opacity < 0.996 ? { base: rgb, opacity } : rgb);
			};
			if (winding) canvas.winding(paint);
			else paint();
		}, { clip, points: area.length });
	}
	/** The colour of a brush at a place of the device. */
	#colors(brush: Exclude<PlusBrush, { kind: 'solid' }>): (at: Point, shown: Point, step: number) => Shade {
		if (brush.kind === 'hatch') {
			const [fore, back] = [shadeOf(brush.fore), shadeOf(brush.back)];
			// Dots have the size of those of the device the picture ends on.
			const dot = (x: number, y: number): Shade => ((brush.rows[((Math.floor(y * DOTS) % 8) + 8) % 8]! >> (7 - (((Math.floor(x * DOTS) % 8) + 8) % 8))) & 1 ? fore : back);
			return (_at, [x, y], step) => {
				const count = Math.max(1, Math.min(4, Math.ceil(step * DOTS * 2)));
				if (count === 1) return dot(x, y);
				let [share, dots] = [0, 0];
				for (; dots < count * count; dots++) if (dot(x + (((dots % count) + 0.5) / count - 0.5) * step, y + ((Math.floor(dots / count) + 0.5) / count - 0.5) * step) === fore) share++;
				share /= dots;
				const opacity = fore[3] * share + back[3] * (1 - share);
				const part = (i: 0 | 1 | 2): number => (opacity ? (fore[i] * fore[3] * share + back[i] * back[3] * (1 - share)) / opacity : 0);
				return [part(0), part(1), part(2), opacity];
			};
		}
		const back = inverse(times(brush.matrix, this.#matrix()));
		const none: Shade = [0, 0, 0, 0];
		if (!back) return () => none;
		if (brush.kind === 'texture') {
			const { image: { width, height, rgba }, wrap } = brush;
			return (at) => {
				const [x, y] = placed(back, at);
				const [u, v] = [x / width, y / height];
				if (wrap === 4 && (u < 0 || v < 0 || u >= 1 || v >= 1)) return none;
				const from = (Math.min(height - 1, Math.floor(wrapped(v, wrap === 2 || wrap === 3) * height)) * width + Math.min(width - 1, Math.floor(wrapped(u, wrap === 1 || wrap === 3) * width))) * 4;
				return [rgba[from]! / 255, rgba[from + 1]! / 255, rgba[from + 2]! / 255, rgba[from + 3]! / 255];
			};
		}
		if (brush.kind === 'linear') {
			const { box, wrap, ramp } = brush;
			let known = SHADES.get(ramp)!;
			if (!known) SHADES.set(ramp, (known = Array.from({ length: 257 }, (_, i) => shadeOf(rampAt(ramp, i / 256)))));
			return (at) => known[Math.round(wrapped((placed(back, at)[0] - box[0]) / (box[2] || 1), wrap === 1 || wrap === 3) * 256)]!;
		}
		const { center, edge, around, middle, ramp, factors } = brush;
		return (at) => {
			const [x, y] = placed(back, at);
			const [dx, dy] = [x - center[0], y - center[1]];
			// How far out the place lies on the way from the centre to the edge.
			for (let i = 0; i < edge.length; i++) {
				const [a, b] = [edge[i]!, edge[(i + 1) % edge.length]!];
				const [ex, ey] = [b[0] - a[0], b[1] - a[1]];
				const cross = dx * ey - dy * ex;
				if (Math.abs(cross) < 1e-12) continue;
				const [ax, ay] = [a[0] - center[0], a[1] - center[1]];
				const [reach, along] = [(ax * ey - ay * ex) / cross, (ax * dy - ay * dx) / cross];
				if (reach <= 0 || along < 0 || along > 1) continue;
				if (reach < 0.999) return none;
				const inward = 1 - 1 / reach;
				if (ramp) return shadeOf(rampAt(ramp, inward));
				const [from, to] = [around[Math.min(i, around.length - 1)]!, around[Math.min((i + 1) % edge.length, around.length - 1)]!];
				const rim = rampAt([{ at: 0, color: from }, { at: 1, color: to }], along);
				const next = factors.findIndex(([place]) => place >= inward);
				const share = next > 0 ? factors[next - 1]![1] + ((factors[next]![1] - factors[next - 1]![1]) * (inward - factors[next - 1]![0])) / (factors[next]![0] - factors[next - 1]![0] || 1) : factors.length ? factors[Math.max(0, next)]![1] : inward;
				return shadeOf(rampAt([{ at: 0, color: rim }, { at: 1, color: middle }], share));
			}
			return dx || dy ? none : shadeOf(middle);
		};
	}
	#stroke(parts: readonly PlusPart[], pen: PlusPen): void {
		const m = this.#matrix();
		const { rgb, opacity } = meanOf(pen.brush);
		if (!opacity) return;
		const { page } = this.#state;
		const world = Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]));
		// The unit of a pen follows the drawing only when it is that of the drawing.
		const width = Math.max(1, pen.width * (pen.unit ? this.#unit(pen.unit) * (world / page) : world));
		const { clip } = this.#state;
		this.player.count(sizeOf(parts));
		for (const { points, closed } of parts) {
			if (points.length < 2) continue;
			const line = points.map((point) => placed(m, point));
			const heads = closed ? [] : [headOf(line, width, pen.caps[0]), headOf([...line].reverse(), width, pen.caps[1])].flatMap((head) => head ?? []);
			// Lines end where their arrowheads begin.
			const shorter = heads.reduce((own, { end, base }) => {
				const at = own[0]![0] === end[0] && own[0]![1] === end[1] ? 0 : own.length - 1;
				return own.map((point, i) => (i === at ? base : point));
			}, line);
			this.player.step((canvas, to, scale) => {
				const own = Math.max(0.25, width * scale);
				const stroke: Stroke = { rgb, width: own, ...(pen.round ? {} : { sharp: true }), ...(opacity < 0.996 ? { opacity } : {}), ...(pen.dash ? { dash: pen.dash.map((length) => Math.max(0.05, length) * own) } : {}) };
				if (closed && line.length > 2) canvas.polygon(line.map(to), undefined, stroke);
				else canvas.polyline(shorter.map(to), stroke);
				for (const { shape } of heads) canvas.polygon(shape.map(to), opacity < 0.996 ? { base: rgb, opacity } : rgb);
			}, { clip, points: line.length + (pen.dash?.length ?? 0) });
		}
	}
	#image(id: number, [sx, sy, sw, sh]: readonly [number, number, number, number], corners: readonly Point[]): void {
		const image = this.#find(id, 'image').value;
		if (corners.length < 3) return;
		const m = this.#matrix();
		const [a, b, d] = corners.map((corner) => placed(m, corner)) as [Point, Point, Point];
		const { clip } = this.#state;
		if ('pixels' in image) {
			const old = this.player.state.clip;
			this.player.state.clip = clip;
			this.player.quad(image.pixels, [sx, sy, sw, sh], [a, b, d]);
			this.player.state.clip = old;
			return;
		}
		if (Math.abs(b[1] - a[1]) > 0.01 || Math.abs(d[0] - a[0]) > 0.01 || b[0] <= a[0] || d[1] <= a[1]) throw new PlusGap('turned metafile');
		let found = this.#inner.get(image.metafile);
		if (!found) this.#inner.set(image.metafile, (found = { drawing: this.read(image.metafile, this.player.budget), drawn: false }));
		const inner = found.drawing;
		if (!inner) throw new PlusGap('metafile');
		// Reading it has counted it once.
		if (!found.drawn) this.player.budget.refund(inner.cost);
		found.drawn = true;
		const { steps, points, pixels } = inner.cost;
		this.player.step((canvas, to) => {
			const [[left, top], [right], [, bottom]] = [to(a), to(b), to(d)];
			if ('clipped' in canvas) inner.draw(canvas as Parameters<typeof inner.draw>[0], { x: left, y: top, w: right - left, h: bottom - top });
		}, { clip, steps: steps + 1, points, pixels });
	}
	#string(text: string, [x, y, w, h]: readonly [number, number, number, number], font: PlusFont, brush: PlusBrush, format: PlusFormat | undefined): void {
		const size = this.#size(font);
		const { align = 0, lineAlign = 0, lead = LEAD, noWrap = false } = format ?? {};
		const margin = lead * size;
		const measure = (part: string): number => textWidth(part, size, font.bold, font.face);
		const lines = text.replaceAll('\r\n', '\n').split('\n').flatMap((line) => {
			if (noWrap || !(w > 0)) return [line];
			const out: string[] = [];
			let [own, wide] = ['', 0];
			for (const word of line.split(/(?<= )/)) {
				const letters = word.trimEnd();
				if (own && letters && wide + measure(letters) > w - margin * 2) {
					out.push(own.trimEnd());
					[own, wide] = ['', 0];
				}
				own += word;
				wide += measure(word);
			}
			return [...out, own];
		});
		const height = size * LINE;
		const start = y + (h > 0 || lineAlign ? ((h - height * lines.length) * lineAlign) / 2 : 0);
		lines.forEach((line, i) => {
			const left = align === 0 ? x + margin : align === 1 ? x + (w - measure(line)) / 2 : x + w - margin - measure(line);
			this.#text(line, [left, start + i * height + size * ASCENT], font, brush);
		});
	}
	/** The size of a font in units of the drawing. */
	#size({ size, unit }: PlusFont): number {
		return unit === 0 ? size : (size * this.#unit(unit)) / this.#state.page;
	}
	/** One line of text from the start of its baseline. */
	#text(text: string, at: Point, font: PlusFont, brush: PlusBrush): void {
		if (!text.trim()) return;
		const m = this.#matrix();
		const [across, down] = [Math.hypot(m[0], m[1]), Math.hypot(m[2], m[3])];
		this.player.count(text.length);
		const start = placed(m, at);
		const own = this.#size(font);
		const size = own * down;
		const wide = textWidth(text, own, font.bold, font.face) * across;
		const angle = (-Math.atan2(m[1], m[0])) / RADIANS;
		const { rgb, opacity } = meanOf(brush);
		if (!opacity) return;
		const style: Omit<TextStyle, 'size'> = {
			bold: font.bold, italic: font.italic, underline: font.underline, strikethrough: font.strikethrough, face: font.face || 'Arial', rgb,
			...(opacity < 0.996 ? { effects: { transparency: 1 - opacity } } : {}), ...(Math.abs(angle) > 0.05 ? { angle } : {}),
		};
		this.player.step((canvas, to, scale) => canvas.text(text, ...to(start), { ...style, size: Math.max(0.5, size * scale), width: wide * scale }), { clip: this.#state.clip, points: text.length });
	}
}
/** Height of a line and of what is above its baseline, in parts of the size. */
const LINE = 1.149;
const ASCENT = 0.905;

/** The shape at the end of a line: a triangle, a square, a disc, a diamond or an arrow. */
function headOf(line: readonly Point[], width: number, cap: number): { shape: Point[]; end: Point; base: Point }[] | undefined {
	const [end, next] = [line[0]!, line[1]!];
	const length = Math.hypot(next[0] - end[0], next[1] - end[1]);
	if (!length || !cap || cap === 2) return undefined;
	const [dx, dy] = [(next[0] - end[0]) / length, (next[1] - end[1]) / length];
	/** A point so many widths along the line and beside it. */
	const at = (along: number, beside: number): Point => [end[0] + (dx * along - dy * beside) * width, end[1] + (dy * along + dx * beside) * width];
	const shapes: Readonly<Record<number, Point[]>> = {
		1: [at(-0.5, -0.5), at(-0.5, 0.5), at(0, 0.5), at(0, -0.5)],
		3: [at(-0.5, 0), at(0, 0.5), at(0, -0.5)],
		0x11: [at(-0.75, -0.75), at(-0.75, 0.75), at(0.75, 0.75), at(0.75, -0.75)],
		0x12: Array.from({ length: 24 }, (_, i) => at(Math.cos((i * Math.PI) / 12), Math.sin((i * Math.PI) / 12))),
		0x13: [at(-1, 0), at(0, 1), at(1, 0), at(0, -1)],
		0x14: [at(0, 0), at(Math.sqrt(3), 1), at(Math.sqrt(3), -1)],
	};
	const shape = shapes[cap];
	return shape && [{ shape, end, base: cap === 0x14 ? at(Math.min(1.5, length / width), 0) : end }];
}
