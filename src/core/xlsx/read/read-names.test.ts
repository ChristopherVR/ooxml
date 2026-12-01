import { describe, expect, it } from 'vitest';
import type { DrawingObject, FormControlObject, Worksheet } from '../model';
import { createWorksheet } from '../workbook';
import { parseXml } from '../../xml/index';
import { parseChart } from './chart';
import { attachFormControls, vmlCaption } from './form-control';
import { SourceIndex } from './package';

// Names read from a chart, a form control part or its VML caption are looked
// up in tables of real names; a name that is only a member of Object.prototype is unknown.
const PROTOTYPE_NAMES = ['constructor', '__proto__', 'toString', 'hasOwnProperty', 'valueOf'];

const anchor = { from: { row: 0, col: 0, rowOffset: 0, colOffset: 0 } } as never;

const chartXml = (scheme: string): string =>
	`<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:schemeClr val="${scheme}"/></a:solidFill></c:spPr><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;

describe('chart series scheme colour names', () => {
	it('still maps a real slot to a theme index', () => {
		expect(
			parseChart(chartXml('accent1'), anchor, 'xl/charts/chart1.xml').series[0]?.color,
		).toEqual({
			theme: 4,
		});
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads the scheme colour ${name} like an unknown slot`, () => {
			const series = parseChart(chartXml(name), anchor, 'xl/charts/chart1.xml').series[0];
			const unknown = parseChart(chartXml('notASlot'), anchor, 'xl/charts/chart1.xml').series[0];
			expect(series?.color).toEqual(unknown?.color);
			expect(series?.color).toBeUndefined();
		});
	}
});

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const enc = (text: string) => new TextEncoder().encode(text);

const controlOf = (objectType: string): FormControlObject => {
	const parts = new Map<string, Uint8Array>([
		[
			'xl/worksheets/_rels/sheet1.xml.rels',
			enc(
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/></Relationships>`,
			),
		],
		[
			'xl/ctrlProps/ctrlProp1.xml',
			enc(`<formControlPr xmlns="${NS_MAIN}" objectType="${objectType}"/>`),
		],
	]);
	const root = parseXml(
		`<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><controls><control shapeId="1025" r:id="rId9"/></controls></worksheet>`,
	).documentElement;
	const control = {
		kind: 'formControl',
		shapeId: 1025,
		controlType: 'other',
		anchor,
	} as unknown as FormControlObject;
	const sheet = { ...createWorksheet('S', 1), drawings: [control as DrawingObject] } as Worksheet;
	attachFormControls(new SourceIndex(parts), 'xl/worksheets/sheet1.xml', root, sheet, undefined);
	return control;
};

describe('form control names', () => {
	it('still maps a real objectType', () => {
		expect(controlOf('Checkbox').controlType).toBe('checkbox');
	});

	for (const name of PROTOTYPE_NAMES) {
		it(`reads objectType ${name} like an unknown type`, () => {
			expect(controlOf(name).controlType).toBe('other');
		});

		it(`keeps the VML caption entity &${name}; as written`, () => {
			const vml = `<v:shape id="_x0000_s1025"><v:textbox>a &${name}; b</v:textbox></v:shape>`;
			expect(vmlCaption(vml, 1025)).toBe(`a &${name}; b`);
		});
	}
});
