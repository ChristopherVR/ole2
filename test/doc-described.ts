/** What a document holds, in terms that do not differ from save to save. */
import { splitPrls } from '../src/doc-edit-prl.js';
import { openEditSource, readBlock } from '../src/doc-edit-source.js';

/** Numbers of saves, places in the Data stream and other values that differ each time. */
const VARIABLE = new Set([0x6815, 0x6816, 0x6467, 0x6817, 0x7479, 0xc66c, 0x2a86, 0x6a03, 0x646b]);
const FONTS = new Set([0x4a4f, 0x4a50, 0x4a51, 0x4a5e]);
const hex = (b: Uint8Array) => [...b].map((x) => x.toString(16).padStart(2, '0')).join('');
const sorted = (o: object) => Object.fromEntries(Object.entries(o).sort((a, b) => (a[0] < b[0] ? -1 : 1)));

/** Everything the paragraphs of a document hold, by the names of styles, fonts and lists. */
export function described(bytes: Uint8Array) {
	const src = openEditSource(bytes), { styles, fonts, lists } = src.formatting;
	const look = (grpprl: Uint8Array) => splitPrls(grpprl).filter((p) => !VARIABLE.has(p.opcode)).map(({ opcode, bytes: b }) => {
		const value = b[2]! | ((b[3] ?? 0) << 8), code = opcode.toString(16);
		if (FONTS.has(opcode)) return `${code}=${fonts[value]?.name}`;
		if (opcode === 0x4a30) return `${code}=${styles[value]?.name}`;
		return opcode === 0x460b ? `${code}=${lists.overrides[value - 1]?.lsid ?? 0}` : `${code}=${hex(b.subarray(2))}`;
	}).sort().join(' ');
	const paragraphs = src.paragraphs.map((p) => {
		const block = readBlock(src, p.cpStart, p.cpEnd), own = block.paragraphs[0]!, runs: string[] = [];
		let at = 0, last = '';
		for (const r of block.runs) {
			const now = look(r.grpprl), text = block.text.slice(at, at + r.length);
			if (at && now === last) runs[runs.length - 1] += text;
			else runs.push(`{${now}} ${text}`);
			last = now;
			at += r.length;
		}
		return { style: styles[p.style]?.name, look: look((own.expanded ?? own).grpprl), runs };
	});
	return {
		paragraphs,
		styles: styles.flatMap((s) => (s ? [{
			name: s.name, basedOn: styles[s.basedOn ?? -1]?.name, next: styles[s.next ?? -1]?.name, link: styles[s.link ?? -1]?.name,
			paragraph: sorted({ ...s.paragraph, ilfo: s.paragraph.ilfo && lists.overrides[s.paragraph.ilfo - 1]?.lsid }),
			character: sorted({ ...s.character, fontIds: sorted(Object.fromEntries(Object.entries(s.character.fontIds ?? {}).map(([k, v]) => [k, fonts[v as number]?.name]))) }),
		}] : [])).sort((a, b) => (a.name < b.name ? -1 : 1)),
		lists: lists.definitions.map((l) => ({ lsid: l.lsid, levels: l.levels.map((x) => ({ text: x.text, paragraph: x.paragraph })) })),
		pictures: src.objects.inlinePictures.map((p) => [p.widthTwips, p.heightTwips]),
		bookmarks: src.bookmarks.map((b) => [b.name, src.ctx.text.slice(b.cpStart, b.cpEnd)]).sort(),
	};
}

const plain = (text: string) => text.replaceAll('\r', '|');

/** Notes, comments, drawings, objects and sections of a document, by their places and contents. */
export function describedParts(bytes: Uint8Array) {
	const { ctx, structure, objects, fields } = openEditSource(bytes);
	const starts = ctx.plc(11, 0)?.cps, headers = ctx.extents.headers.start;
	const slot = (i: number) => (starts ? plain(ctx.text.slice(headers + starts[i]!, headers + starts[i + 1]!)) : '');
	const boxes = new Map(structure.textboxes.map((b) => [`${b.story}/${b.shapeId}`, plain(b.range.text)]));
	const shapes = objects.floatingShapes.map((s) => [
		s.story, s.cp - ctx.extents[s.story as 'main'].start, s.shapeType, s.isPicture, s.leftTwips, s.topTwips, s.widthTwips, s.heightTwips, s.fill?.colorRgb,
		s.members.map((m) => [m.shapeType, (m.textboxId ?? 0) > 0]), boxes.get(`${s.story === 'main' ? 'textboxes' : 'headerTextboxes'}/${s.spid}`), objects.floatingShapes.findIndex((x) => x.spid === s.nextShapeId),
	]);
	return {
		notes: [...structure.footnotes, ...structure.endnotes].map((n) => [n.refCp, n.autoNumbered, plain(n.range.text)]),
		comments: structure.comments.map((c) => [c.refCp, c.author, c.initials, c.date !== undefined, c.scope?.cpStart, c.scope?.cpEnd, c.parent, plain(c.range.text)]),
		shapes, texts: [...boxes.values()].sort(),
		blips: objects.blips.map((b) => b.uid).sort(),
		objects: objects.oleObjects.map((o) => [o.cp, o.progId, o.clsid, o.preview !== undefined]),
		sections: structure.sections.map((s) => [
			s.start, s.end, s.breakType, s.orientation, s.marginLeftTwips, s.columnCount, s.titlePage, Array.from({ length: 6 }, (_, i) => slot(6 + s.index * 6 + i)),
		]),
		fields: fields.filter((f) => f.story !== 'main').map((f) => [f.story, f.instruction, f.result]),
	};
}
