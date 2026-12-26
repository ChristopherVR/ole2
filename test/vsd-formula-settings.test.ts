import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument, type VsdTextMeasureRequest } from '../src/index.js';

const read = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url)));
const rich = read('native-rich.vsd');
const { formulas, texts } = JSON.parse(new TextDecoder().decode(read('system-formulas.json'))) as {
	formulas: [string, string | number | boolean][];
	texts: [string, string | number | boolean][];
};
/** Settings of the computer on which Visio calculated the samples. */
const locale = {
	shortDate: 'yyyy-MM-dd',
	longDate: 'dddd, MMMM d, yyyy',
	time: 'h:mm:ss tt',
	dateSeparator: '-',
	currency: { code: 'USD', symbol: '$' },
};

function setup() {
	const doc = new VsdDocument(new Uint8Array(rich));
	const page = doc.addPage({ name: 'Settings' });
	const box = page.addShape({ kind: 'rectangle', pinX: 2, pinY: 1.5, width: 2, height: 1, text: 'Hi\n' });
	box.setUserRow('T', {});
	return { doc, page, box };
}

const expectResult = (box: ReturnType<typeof setup>['box'], expected: unknown, label: string): void => {
	const { error, value } = box.cell('User.T');
	if (typeof expected === 'number' && error === undefined) expect(value, label).toBeCloseTo(expected, 9);
	else expect(error ?? value, label).toBe(expected);
};

describe('VSD formulas that depend on the system', () => {
	it('writes dates and money in the formats of the system', { timeout: 30_000 }, () => {
		const { doc, box } = setup();
		doc.formulaSettings = { locale };
		for (const [formula, expected] of formulas) {
			box.setFormula('User.T', formula);
			expectResult(box, expected, formula);
		}
	});

	it('refuses them while the formats are not given', () => {
		const { box } = setup();
		for (const formula of ['DATE(2020,1,2)&""', 'CY(5)', 'CY(5,"EUR")&""', 'FORMAT(CY(5,"EUR"),"0.00 u")']) {
			expect(() => box.setFormula('User.T', formula), formula).toThrow('locale-dependent-formula');
		}
		expect(() => box.setFormula('User.T', 'FORMAT(DATE(2020,1,2),"ddddd")')).toThrow('unsupported-formula-picture');
	});

	it('calculates the text of a shape', { timeout: 30_000 }, () => {
		const { doc, box } = setup();
		doc.formulaSettings = { locale };
		box.transform = { ...box.transform!, width: 3 };
		box.setUserRow('A', {});
		box.setFormula('User.A', '7');
		const refused: string[] = [];
		for (const [text, expected] of texts) {
			if (text === 'Sheet.1!Width') continue;
			box.text = text && `${text}\n`;
			try {
				box.setFormula('User.T', 'EVALTEXT(TheText)');
			} catch (error) {
				// Visio may read a unit in these that this package does not know.
				expect((error as Error).message, text).toContain('unsupported-formula-number');
				refused.push(text);
				continue;
			}
			expectResult(box, expected, text);
		}
		expect(refused).toEqual(['1,5', '1 2', '7 apples', '12 mm x', '1;2', '10 px', '3 sq. ft.']);
		box.setFormula('User.T', 'EVALTEXT("1+1")');
		expect(box.cell('User.T').value).toBe(0);
	});
});

describe('VSD formulas that measure text', () => {
	it('asks the caller and adds the margins', () => {
		const { doc, page, box } = setup();
		const requests: VsdTextMeasureRequest[] = [];
		doc.formulaSettings = {
			measureText: (request) => {
				requests.push(request);
				return { width: request.text.length * 0.1, height: 0.2 };
			},
		};
		box.text = 'Hello\n';
		box.setFormula('User.T', 'LEN(SHAPETEXT(TheText))');
		expect(box.cell('User.T').value).toBe(5);
		// Four points on every side.
		box.setFormula('Width', 'TEXTWIDTH(TheText)');
		expect(box.transform!.width).toBeCloseTo(0.5 + 8 / 72, 9);
		box.setFormula('Height', 'TEXTHEIGHT(TheText,Width)');
		expect(box.transform!.height).toBeCloseTo(0.2 + 8 / 72, 9);
		expect(requests.at(-1)!.width).toBeCloseTo(0.5, 9);
		expect(requests[0]).toMatchObject({ text: 'Hello', width: undefined });
		expect(requests[0]!.characterRuns[0]!.size).toBeGreaterThan(0);
		box.text = 'Hello again\n';
		expect(box.transform!.width).toBeCloseTo(1.1 + 8 / 72, 9);
		const saved = new VsdDocument(doc.getBytes()).page(page.id).shape(box.id);
		expect(saved.cell('Width')).toMatchObject({ formula: 'TEXTWIDTH(TheText)' });
		expect(saved.transform!.localPinX).toBeCloseTo((1.1 + 8 / 72) / 2, 9);
		doc.formulaSettings = { measureText: () => ({ width: NaN, height: 1 }) };
		expect(() => { box.text = 'x\n'; }).toThrow('Unsupported');
		doc.formulaSettings = {};
		expect(() => box.setFormula('Height', 'TEXTWIDTH(TheText)')).toThrow('unsupported-formula-function');
	});

	// Results of Visio 16 for `Hello world this is some text` with margins of 0.1, 0.2, 0.3 and 0.45 inch.
	it('takes the margins of vertical text as Visio does', () => {
		const { doc, box } = setup();
		const lines = new Map([
			[undefined, [1.954411, 0.200056]],
			[1.25, [1.243142, 0.400062]],
			[0.25, [0.284558, 2.000111]],
			[0, [0.133191, 5.800227]],
		] as const);
		doc.formulaSettings = {
			measureText: ({ width, vertical }) => {
				expect(vertical).toBe(true);
				const [across, down] = lines.get(width as 0)!;
				return { width: across, height: down };
			},
		};
		box.text = 'Hello world this is some text\n';
		box.setTextBlock({ vertical: true, leftMargin: 0.1, rightMargin: 0.2, topMargin: 0.3, bottomMargin: 0.45 });
		for (const [formula, expected] of [
			['TEXTWIDTH(TheText)', 2.2544109629140627],
			['TEXTWIDTH(TheText,2)', 1.5431415842519534],
			['TEXTWIDTH(TheText,1)', 0.5845577524648438],
			['TEXTWIDTH(TheText,0.5)', 0.4331905649648438],
			['TEXTHEIGHT(TheText,2)', 1.15006220703125],
			['TEXTHEIGHT(TheText,1)', 2.7501110351562503],
			['TEXTHEIGHT(TheText,0)', 6.550227001953119],
		] as const) {
			box.setFormula('User.T', formula);
			expect(box.cell('User.T').value, formula).toBeCloseTo(expected, 5);
		}
	});

	it('knows the answers of USE and USERUI', () => {
		const { box } = setup();
		for (const [formula, expected] of [
			['USE("Dots")', 254],
			['USERUI(0,1,2)', 1],
			['USERUI(1.9,1,2)', 2],
			['USERUI(3,1,2)', 1],
			['USERUI(1,"a","b")', 'b'],
			['USERUI(0,1,1/0)', '#DIV/0!'],
		] as const) {
			box.setFormula('User.T', formula);
			expectResult(box, expected, formula);
		}
	});
});
