import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { listCompoundFile, parseXls, readXlsMacros, VbaError } from '../src/index.js';
import { buildCompoundFile } from '../src/ole2-tree-write.js';
import { assemble, vba3Directory, vba3Module, Vba3Names, type Vba3TestLine, type Vba3Token } from './helpers/vba3-assembler.js';

const sample = (): Uint8Array => new Uint8Array(readFileSync(new URL('./fixtures/xls/excel5-macros.ole', import.meta.url)));
const workbook = (): Uint8Array => new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-biff5.xls', import.meta.url)));
const f64 = (value: number): number[] => [...new Uint8Array(new Float64Array([value]).buffer)];
const i64 = (value: bigint): number[] => [...new Uint8Array(new BigInt64Array([value]).buffer)];

function project(lines: readonly Vba3TestLine[], options: { data?: number[]; types?: string[]; names?: Vba3Names; module?: string; references?: string[]; codePage?: number } = {}): Uint8Array {
	const names = options.names ?? new Vba3Names();
	const module = vba3Module(lines, names, options.data, options.types?.map((name) => names.id(name)));
	const dir = vba3Directory([{ stream: '1a', name: options.module ?? 'Module1' }], names, options);
	return buildCompoundFile([{ path: ['_VBA_PROJECT'] }, { path: ['_VBA_PROJECT', 'dir'], data: dir }, { path: ['_VBA_PROJECT', '1a'], data: module }]);
}
const read = (...code: Vba3Token[]): { source: string; issues: readonly { kind: string }[] } => {
	const module = readXlsMacros(project([{ code }], { data: [12, 0, 0, 0] }))!.modules[0]!;
	return { source: module.source.replace(/\r\n$/, ''), issues: module.issues };
};
const L = (name: string): Vba3Token => ['Load', name];

/** The workbook of the repository with its last tab as the module of a macro project. */
function withMacros(macros: Uint8Array, change: (tab: Uint8Array) => void = () => {}): Uint8Array {
	const nodes = listCompoundFile(workbook()).nodes.map((node) => ({ ...node, data: node.data?.slice() }));
	const stream = nodes.find(({ path }) => path[0] === 'Book')!.data!;
	const view = new DataView(stream.buffer);
	let bound: Uint8Array | undefined;
	for (let at = 0; at + 4 <= stream.length && view.getUint16(at, true); at += 4 + view.getUint16(at + 2, true)) {
		const data = stream.subarray(at + 4, at + 4 + view.getUint16(at + 2, true));
		if (view.getUint16(at, true) === 0x0085) bound = data;
	}
	bound![5] = 6;
	bound![4] = 0;
	change(bound!);
	return buildCompoundFile([...nodes.filter(({ data, path }) => data || path.length > 0), ...listCompoundFile(macros).nodes.map((node) => ({ path: node.path, data: node.data }))]);
}

describe('macros of Excel 5.0/95', () => {
	it('reads the module of a workbook that Excel saved', () => {
		const macros = readXlsMacros(sample())!;
		expect(macros).toMatchObject({ codePage: 1252, lcid: 0x409 });
		expect(macros.references).toHaveLength(4);
		const [module, ...more] = macros.modules;
		expect(more).toEqual([]);
		expect(module).toMatchObject({ name: 'Module1', issues: [] });
		expect(module!.source.match(/^Sub Macro\d\(\)\r$/gm)).toHaveLength(4);
		// Continued lines, named arguments and the indents of the author.
		expect(module!.source).toContain('  Selection.PasteSpecial Paste:=xlValues, Operation:=xlNone, SkipBlanks:= _\r\n        False, Transpose:=False\r\n    Range("M14").Select\r\n');
		expect(readXlsMacros(workbook())).toBeUndefined();
	});

	it.each<[string, Vba3Token[]]>([
		['x = -(a + 1) * 2 ^ b Mod c', [L('a'), ['Number', 1], ['+'], ['Paren'], ['Neg'], ['Number', 2], ['*'], L('b'), ['^'], L('c'), ['Mod'], ['Store', 'x']]],
		['If Not (btn Is Nothing) Then', [L('btn'), ['Nothing'], ['Is'], ['Paren'], ['Not'], ['IfBlock']]],
		['If a Then b = 1 Else c = 2', [L('a'), ['If'], ['Then_'], ['Number', 1], ['Store', 'b'], ['Else'], ['Then_'], ['Number', 2], ['Store', 'c'], ['EndIf']]],
		['s$ = "a ""b"""', [['Text', 'a "b"'], ['Store/8', 's']]],
		['v = Array(&HFF&, &H10, 70000, 5&, 1.5, 2#)', [['HexLong', 0xff], ['Hex', 16], ['NumberLong', 70000], ['NumberLong', 5], ['Double', f64(1.5)], ['Double', f64(2)], ['Call', 'Array', 6], ['Store', 'v']]],
		['v = 4294967296@ + 0.25@', [['Currency', i64(42949672960000n)], ['Currency', i64(2500n)], ['+'], ['Store', 'v']]],
		['Set r = Application.Sheets(1).Range("A1")', [['SetStatement'], ['Text', 'A1'], ['Number', 1], L('Application'), ['CallMember', 'Sheets', 1], ['CallMember', 'Range', 1], ['Set', 'r']]],
		['.Value = .Cells(1, 2).Value', [['Number', 1], ['Number', 2], ['WithCall', 'Cells', 2], ['Member', 'Value'], ['StoreWith', 'Value']]],
		['MsgBox "a", , "b"', [['Text', 'a'], ['Omitted'], ['Text', 'b'], ['Do_/16', 'MsgBox', 3]]],
		['Call Go(1)', [['Number', 1], ['Do_', 'Go', 1]]],
		['Application.Goto Reference:="A"', [['Text', 'A'], ['Named', 'Reference'], L('Application'), ['DoMember/16', 'Goto', 1]]],
		['x = [E6] + 1', [['Load/32', 'E6'], ['Number', 1], ['+'], ['Store', 'x']]],
		['For i = 1 To 9 Step 2', [L('i'), ['Number', 1], ['Number', 9], ['Number', 2], ['ForStep']]],
		['Case 1 To 5, 7, Is < 0', [['Number', 1], ['Number', 5], ['CaseTo'], ['Number', 7], ['Case'], ['Number', 0], ['Case<'], ['CaseDone']]],
		['On Error Resume Next: x = 1', [['OnError/1', 0xffff], ['Colon', 0], ['Number', 1], ['Store', 'x']]],
		['On Error GoTo Bad', [['OnError', 'Bad']]],
		['Open f For Binary As #1', [L('f'), ['Number', 1], ['Sharp'], ['Default'], ['Open', 32]]],
		['Print #1, a; b', [['Number', 1], ['Sharp'], ['PrintChannel'], L('a'), ['PrintItemSemicolon'], L('b'), ['PrintItemLine']]],
		['Put n, p, data', [L('n'), L('p'), L('data'), ['Put']]],
		['d = CLng(Int(x))', [L('x'), ['Int'], ['Convert/3'], ['Store', 'd']]],
		['n = FreeFile', [['Default'], ['FreeFile'], ['Store', 'n']]],
		['c = Mid$(s, 2)', [L('s'), ['Number', 2], ['Default'], ['Mid/8'], ['Store', 'c']]],
		['Option Explicit', [['Option/4']]],
		['ReDim Preserve a(1 To 5, n)', [['Number', 1], ['Number', 5], ['OptionBase'], L('n'), ['Redim/16', 'a', 2, 0]]],
		["x = 1  ' note", [['Number', 1], ['Store', 'x'], ['Comment', 7, ' note']]],
	])('writes %s', (source, code) => {
		expect(read(...code)).toEqual({ source, issues: [] });
	});

	it.each<[string, Vba3Token[]]>([
		['x = a \\ 2', [L('a'), ['Number', 2], ['\\'], ['Store', 'x']]],
		['Line Input #1, s', [['Number', 1], ['Sharp'], L('s'), ['LineInput']]],
		['n = InStr(1, s, "a")', [['Number', 1], L('s'), ['Text', 'a'], ['InStr3'], ['Store', 'n']]],
		['On n GoTo a, b', [L('n'), ['OnGoTo', [0, 0, 20, 0]]]],
		['Erase a, b', [L('a'), L('b'), ['Erase', 2]]],
		['d = #1/31/1995 6:30:00 PM#', [['Date', f64(34730.7708333333)], ['Store', 'd']]],
		['x = 0.5!', [['Single', 0x3f000000], ['Store', 'x']]],
		['Name a As b', [L('a'), L('b'), ['Name']]],
	])('marks %s as not confirmed by a sample', (source, code) => {
		const names = new Vba3Names();
		for (const name of ['a', 'n', 'b']) names.id(name);
		const module = readXlsMacros(project([{ code }], { names }))!.modules[0]!;
		expect(module.source).toBe(`${source}\r\n`);
		expect(module.issues).toMatchObject([{ line: 1, kind: 'unconfirmed' }]);
	});

	it('leaves a note for a line that it cannot read', () => {
		for (const code of [[['Scale', 0]], [['+']], [L('a')], [['Option/9']], [['Special/7'], ['Store', 'a']]] as Vba3Token[][]) {
			const { source, issues } = read(...code);
			expect(source).toBe('<<line not read>>');
			expect(issues).toMatchObject([{ line: 1, kind: 'unread' }]);
		}
	});

	it('puts breaks where the author had them', () => {
		// Three tokens, then column 8; the comment stands at column 12 of the last line.
		const code: Vba3Token[] = [['Continue', [3, 0, 8, 0]], L('a'), ['Number', 1], ['+'], ['Store', 'x'], ['Comment', 14, 'c']];
		expect(readXlsMacros(project([{ indent: 4, code }]))!.modules[0]!.source).toBe("    x = a _\r\n        + 1   'c\r\n");
		const comment: Vba3Token[] = [['Continue', [1, 0, 0xfd, 0xff]], ['Comment', 0, 'ab  cd']];
		expect(readXlsMacros(project([{ code: comment }]))!.modules[0]!.source).toBe("'ab _\r\n cd\r\n");
	});

	it('writes declarations', () => {
		const names = new Vba3Names();
		const id = (name: string): [number, number] => [names.id(name) & 0xff, names.id(name) >> 8];
		const none = [0xff, 0xff];
		const variable = (flags: number, name: string, type: number[]): number[] => [flags & 0xff, flags >> 8, ...none, ...id(name), ...none, ...type, ...none];
		const long = variable(0x0220, 'n', [3, 0]);
		const array = variable(0x20, 'a', [12, 0]);
		const parameter = [...variable(0x0220, 'p', [8, 0]).slice(0, 10), 4, 0, ...none, 0, 0];
		const at = 12 + 12 + 8;
		const procedure = [0x20, 0, ...none, ...id('Twice'), ...new Array<number>(8).fill(0), at, 0, 0x87, 0x80, 8, 0, 0, 0, 0, 0, 0, 0, ...none];
		// The type of the array is at 24 minus its own start: a dynamic array of Double.
		array[8] = 24;
		const data = [...long, ...array, 0x1b, 1, 0, 0, 5, 0, 0, 0, ...parameter, ...procedure];
		const macros = readXlsMacros(project([
			{ code: [['Dim'], ['Variable/1', 0], ['Variable/1', 12]] },
			{ code: [['Dim/9'], ['Number', 5], ['Variable/2', 0]] },
			{ code: [['Procedure/2', at + 16]] },
			{},
			{ indent: 4, code: [['ExitFunction']] },
		], { data, names }))!;
		expect(macros.modules[0]!.issues).toEqual([]);
		expect(macros.modules[0]!.source.split('\r\n')).toEqual([
			'Dim n As Long, a() As Double', 'Public Const n As Long = 5', 'Private Function Twice(ByVal p As String) As String', '', '    Exit Function', '',
		]);
	});

	it('decodes text with the code page of the project', () => {
		const names = new Vba3Names();
		const module = readXlsMacros(project([{ code: [['Text', [0xc4, 0xe0]], ['Store', 'x']] }], { names, codePage: 1251 }))!.modules[0]!;
		expect(module.source).toBe('x = "Да"\r\n');
	});

	it('refuses damaged projects with a clear error and never hangs', () => {
		const nodes = listCompoundFile(sample()).nodes;
		let seed = 7;
		const random = (limit: number): number => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % limit;
		let refused = 0;
		for (let round = 0; round < 600; round++) {
			const damaged = nodes.map((node) => ({ ...node, data: node.data?.slice() }));
			const { data } = damaged[1 + (round % 2)]!;
			for (let i = 0; i < 1 + (round % 4); i++) data![random(data!.length)] = random(256);
			if (round % 5 === 0) damaged[1 + (round % 2)]!.data = data!.slice(0, random(data!.length));
			try {
				readXlsMacros(buildCompoundFile(damaged.map(({ path, data: bytes }) => ({ path, data: bytes }))));
			} catch (error) {
				expect(error).toBeInstanceOf(VbaError);
				refused++;
			}
		}
		expect(refused).toBeGreaterThan(50);
	});
});

describe('upgrading a workbook with macros of Excel 5.0/95', () => {
	it('moves the modules into a project and removes their tabs', () => {
		const document = parseXls(withMacros(sample()));
		const nodes = [...document.sheets];
		const names = nodes.map(({ name }) => name);
		// They can be read before, too.
		expect(document.vba.modules).toMatchObject([{ name: 'Module1', kind: 'procedural' }]);
		const code = document.vba.code('Module1');
		expect(() => document.vba.setCode('Module1', '')).toThrow('biff5-read-only');
		expect(document.upgradeToBiff8()).toEqual([]);
		expect(document.sheets.map(({ name }) => name)).toEqual(names.slice(0, -1));
		expect(document.sheets[0]).toBe(nodes[0]);
		const next = parseXls(document.serialize());
		expect(next.vba.modules.map(({ name, kind }) => `${kind} ${name}`)).toEqual(['document ThisWorkbook', ...next.sheets.map((_, index) => `document Sheet${index + 1}`), 'procedural Module1']);
		expect(next.vba.code('Module1')).toBe(code);
		next.vba.setCode('Module1', 'Sub A()\nEnd Sub');
		next.sheets[0]!.setCell(0, 0, 1);
	});

	it('gives modules names of the later version and reports what is different', () => {
		const references = ['*\\G{00020813-0000-0000-C000-000000000046}#1.0#9#XL5EN32.OLB#', '*\\CC:\\SOLVER.XLA', '*\\G{11111111-0000-0000-C000-000000000046}#1.0#0#x.tlb#Other'];
		const document = parseXls(withMacros(project([{ code: [['Do_/16', 'Go', 0]] }, { code: [['Scale', 1]] }, { code: [['DoEvents']] }], { module: '1 A-b', references })));
		expect(document.upgradeToBiff8()).toEqual(['macro lines, marked where they were', 'certainty about some macro lines', 'names of macro modules', 'references of macros to other workbooks']);
		expect(document.vba.code('M1_A_b')).toBe('Go\r\n<<line not read>>\r\nDoEvents\r\n');
		expect(document.vba.read()!.references.map((item) => ('libid' in item ? item.libid.slice(3, 12) : item.kind))).toEqual(['{00020430', '{2DF8D04C', '{11111111']);
	});

	it('keeps macros that a password protects only with the password', () => {
		// The last substream gets PROTECT and the hash of "secret" in place of two unused records.
		const locked = (hidden = false): Uint8Array => {
			const file = withMacros(sample(), (tab) => {
				tab[4] = hidden ? 1 : 0;
			});
			const nodes = listCompoundFile(file).nodes;
			const book = nodes.find(({ path }) => path[0] === 'Book')!;
			const stream = book.data!;
			const view = new DataView(stream.buffer, stream.byteOffset);
			let last = 0;
			for (let at = 0; at + 4 <= stream.length && view.getUint16(at, true); at += 4 + view.getUint16(at + 2, true)) if (view.getUint16(at, true) === 0x0809) last = at + 4 + view.getUint16(at + 2, true);
			// The hash that Excel's own algorithm gives for the password.
			book.data = Uint8Array.from([...stream.subarray(0, last), 0x12, 0, 2, 0, 1, 0, 0x13, 0, 2, 0, 0xa7, 0xda, ...stream.subarray(last)]);
			return buildCompoundFile(nodes);
		};
		const document = parseXls(locked());
		expect(document.vba.protection).toEqual({ passwordProtected: true, lockedForViewing: false, unlocked: false });
		expect(document.vba.unlock('wrong')).toBe(false);
		expect(() => document.upgradeToBiff8({ macroPassword: 'wrong' })).toThrow('wrong-password');
		expect(document.upgradeToBiff8()).toEqual(['contents of module sheets', 'macros, which a password protects']);
		expect(document.vba.exists).toBe(false);

		// The code of a visible module can be read, that of a hidden one only with the password.
		expect(parseXls(locked()).vba.code('Module1')).toContain('Macro1');
		const open = parseXls(locked(true));
		expect(() => open.vba.code('Module1')).toThrow('vba-project-locked');
		expect(open.vba.unlock('secret')).toBe(true);
		expect(open.upgradeToBiff8({ macroPassword: 'secret' })).toEqual([]);
		const next = parseXls(open.serialize());
		expect(next.vba.protection).toMatchObject({ passwordProtected: true, lockedForViewing: true });
		expect(next.vba.unlock('wrong')).toBe(false);
		expect(next.vba.unlock('secret')).toBe(true);
	});

	it('keeps the workbook when the macros are damaged', () => {
		const document = parseXls(withMacros(buildCompoundFile([{ path: ['_VBA_PROJECT'] }, { path: ['_VBA_PROJECT', 'dir'], data: Uint8Array.of(1, 2, 3) }])));
		expect(() => document.vba.modules).toThrow('vba-malformed-project');
		expect(document.upgradeToBiff8()).toEqual(['contents of module sheets', 'macros']);
		expect(document.sheets.length).toBeGreaterThan(1);
	});

	it('assembles what it reads', () => {
		expect(assemble([['Number', 5], ['Text', 'abc']], new Vba3Names())).toHaveLength(12);
	});
});
