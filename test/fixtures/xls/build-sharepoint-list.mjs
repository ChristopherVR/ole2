/**
 * A list of a SharePoint server, put together from MS-XLS: `Feature11` with 2.5.266, columns with
 * 2.5.133 and 2.5.129, and the stream `List Data` (2.1.7.8). No public file with such a list was
 * found and there was no server to make one, so this is what the specification says.
 *
 *     node build-sharepoint-list.mjs <path to the built library> <output file>
 */
import { writeFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { deflateRawSync } from 'node:zlib';

const [library, output] = process.argv.slice(2);
const load = (name) => import(pathToFileURL(resolve(library, `${name}.js`)));
const { buildCompoundFile, createXls } = await load('index');
const { readCompoundFileStream } = await load('ole2-stream-edit');

const LIST = '{11111111-2222-3333-4444-555555555555}';
const VIEW = '{66666666-7777-8888-9999-AAAAAAAAAAAA}';
const ITEMS = [[1, 'Apples', 5], [2, 'Pears', 7], [3, 'Plums', 9]];
const xml = `<LIST Version="1.0"><LISTNAME>${LIST}</LISTNAME><VIEWGUID>${VIEW}</VIEWGUID><LISTWEB>http://sharepoint.example/sites/team/_vti_bin</LISTWEB><ROOTFOLDER>/sites/team/Lists/Stock</ROOTFOLDER><LISTSCHEMA><List DefaultViewUrl="/sites/team/Lists/Stock/AllItems.aspx" ID="${LIST}" Title="Stock" Name="${LIST}" xmlns="http://schemas.microsoft.com/sharepoint/soap/"><Fields><Field Name="ID" Type="Counter" ReadOnly="TRUE" DisplayName="ID"/><Field Name="Title" Type="Text" DisplayName="Item" MaxLength="255"/><Field Name="Amount" Type="Number" DisplayName="Amount"/></Fields></List></LISTSCHEMA><LISTDATA><rs:data ItemCount="3" xmlns:rs="urn:schemas-microsoft-com:rowset" xmlns:z="#RowsetSchema">${ITEMS.map(([id, title, amount]) => `<z:row ows_ID="${id}" ows_Title="${title}" ows_Amount="${amount}"/>`).join('')}</rs:data></LISTDATA><UPDATE></UPDATE><LISTDATAFTR></LISTDATAFTR></LIST>`;

const parts = [];
const u8 = (value) => parts.push(Buffer.from([value]));
const u16 = (...values) => values.forEach((value) => parts.push(Buffer.from(Uint16Array.of(value).buffer)));
const u32 = (...values) => values.forEach((value) => parts.push(Buffer.from(Uint32Array.of(value).buffer)));
const text = (value) => {
	u16(value.length);
	u8(0);
	parts.push(Buffer.from(value, 'latin1'));
};

const document = createXls({ sheets: ['Stock', 'Other'] });
const [sheet] = document.sheets;
sheet.setCells([['ID', 'Item', 'Amount'], ...ITEMS].flatMap((row, i) => row.map((value, j) => ({ row: i + 1, col: j + 1, value }))));
const range = { firstRow: 1, lastRow: 4, firstCol: 1, lastCol: 3 };
sheet.addList({ name: 'Stock1', range });
const stream = Buffer.from(readCompoundFileStream(document.serialize(), ['Workbook']));
const data = deflateRawSync(Buffer.from(xml, 'utf16le'));

const area = () => u16(range.firstRow, range.lastRow, range.firstCol, range.lastCol);
u16(0x0872, 1); area(); u16(5); u8(0); u32(0); u16(1); u32(0); u16(0); area();
// lt, idList, header, totals, next column, size, build, flags: filters, compressed data, provider,
// deleted and changed rows, refused cells
u32(1, 1, 1, 0, 4, 64, 0x77a1, 0xdf0800 | 0x06 | 0x2000 | 0x4000 | 0x20 | 0x8000 | 0x200000);
u32(0, data.length, xml.length, 0, 0, 0, 0, 0);
text('Stock1'); u16(3); text('Microsoft Enhanced RSA and AES Cryptographic Provider'); text('1');
for (const [id, type, name, caption] of [[1, 10, 'ID', 'ID'], [2, 1, 'Title', 'Item'], [3, 2, 'Amount', 'Amount']]) {
	u32(id, type, 0, 0, 0, 0xffffffff, 1, 0, 0xffffffff); text(name); text(caption);
	u32(0); u16(0xffff); // no filter
	const preset = name === 'Title';
	u32(1033, 0, 0, name === 'ID' ? 0x01 : preset ? 0x110 : 0);
	if (preset) text('none');
	u32(0);
}
u16(1); u32(2); u16(1); u32(3); u16(1); u32(3, 3);

// Put the record in place of the ordinary list. Records with positions of rows are optional.
const records = [];
for (let at = 0; at < stream.length; at += 4 + stream.readUInt16LE(at + 2))
	records.push({ from: at, op: stream.readUInt16LE(at), data: stream.subarray(at + 4, at + 4 + stream.readUInt16LE(at + 2)) });
const kept = records.filter(({ op }) => op !== 0x020b && op !== 0x00d7);
kept.find(({ op }) => op === 0x0872).data = Buffer.concat(parts);
let place = 0;
for (const record of kept) { record.to = place; place += 4 + record.data.length; }
for (const { op, data } of kept) if (op === 0x0085) data.writeUInt32LE(kept.find(({ from }) => from === data.readUInt32LE(0)).to, 0);
const workbook = Buffer.concat(kept.flatMap(({ op, data }) => [Buffer.from(Uint16Array.of(op, data.length).buffer), data]));
writeFileSync(output, buildCompoundFile([{ path: ['Workbook'], data: workbook }, { path: ['List Data'], data }]));
