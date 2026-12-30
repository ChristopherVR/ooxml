import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import { formatNumberPicture } from './formula-extra-functions';
import { parseVsdx } from './parser';
import { fixture, shape } from './test-fixtures';
import { formatVisioValue } from './value-format';

const native = () =>
	readFileSync(new URL('./__fixtures__/own-field-value-native.vsdx', import.meta.url));
const texts = async (bytes: Uint8Array) =>
	Object.fromEntries(
		(await parseVsdx(bytes)).pages[0]!.shapes.map((item) => [item.name, item.text.plainText]),
	);
/** What Visio shows, with a point for decimals and US unit labels. The stencil's text is 3000 mm. */
const VISIO = {
	back: '',
	metres: '1m',
	decimals: '1.70',
	millimetres: '1500 mm.',
	points: '160 pt.',
	percent: '25 %',
	share: '57.9%',
	degrees: '45 deg.',
	'feet and inches': '5 ft 7 in',
	thousands: '70,000',
	capitals: 'ROOM',
	'unknown code': '40463',
	'code with unit': '1.5 m',
	'text under a number': '',
	// Without a value of its own it keeps the text that Visio saved.
	'same as the stencil': '3000 mm',
	'drawing units': '38.1 mm.',
};
const own = (value: string, unit: string | undefined, picture: string, page?: string) =>
	formatVisioValue({ value, ...(unit ? { unit } : {}) }, picture, { lengthUnit: page });

describe('fields with a value of their own and the text of the master', () => {
	it("shows the shape's own value, as Visio does", async () => {
		expect(await texts(native())).toEqual(VISIO);
	});
	it('keeps it through an unrelated edit', async () => {
		const page = (await parseVsdx(native())).pages[0]!;
		const saved = await editVsdx(native(), [
			{ type: 'rename-page', pageId: page.id, name: 'Values' },
		]);
		expect(await texts(saved.bytes)).toEqual(VISIO);
	});
	it.each([
		['1.7 m', '66.92913385826772', 'M', 'esc(3)', '2 m'],
		['1.7 m', '66.92913385826772', 'M', 'esc(10)', '5\' 6.929"'],
		['1.7 m', '66.92913385826772', 'M', 'esc(13)', '5\' 6 8/9"'],
		['0.5792', '0.5792', undefined, 'esc(12)', '33.19 deg.'],
		['25%', '0.25', 'PER', 'esc(5)', '25.0%'],
		['45 deg', '0.7853981633974483', 'DA', '<,deg>0.0 u', '45.0 deg.'],
		['half a metre', '19.68503937007864', 'M', '0u', '1m'],
		['28.08 deg', '0.4900492730623635', 'DA', '###.0', '28.1'],
		['a text', 'n/a', 'STR', 'esc(3)', 'n/a'],
		['a number as text', '58,333', 'STR', 'esc(2)', '58'],
		['a length as text', '96.00in.', 'STR', 'esc(18)', '96 in.'],
		['an unreadable value', 'abc', undefined, '0.0', '0.0'],
	])('writes %s with its picture', (_, value, unit, picture, text) => {
		expect(own(value, unit, picture)).toBe(text);
	});
	it('writes a value without a format with its unit, as Shape Data does', () => {
		expect(formatVisioValue({ value: '59.05511811023622', unit: 'MM' })).toBe('1500 mm.');
		expect(formatVisioValue({ value: '0.25', unit: 'PER' })).toBe('25%');
		expect(formatVisioValue({ value: '3.14159' })).toBe('3.1416');
		expect(formatVisioValue({ value: 'hello', unit: 'STR' })).toBe('hello');
		expect(formatVisioValue({ value: '1', unit: 'BOOL' })).toBe('TRUE');
		expect(formatVisioValue({ value: '2010-10-12T00:00:00', unit: 'DATE' })).toBe('10/12/2010');
	});
	it.each([
		// As Visio on a PC with the settings of Austria.
		['2.0000EUR', 'esc(0)', 'de-AT', '€ 2,00'],
		['1234.5670EUR', 'esc(3)', 'de-AT', '€ 1.234,57'],
		['-5.5000EUR', '@', 'de-AT', '-€ 5,50'],
		['1234.5670USD', 'esc(0)', 'de-AT', '1.234,57 USD'],
		['2.0000JPY', 'esc(0)', 'de-AT', '2 JPY'],
		['2.0000EUR', '0.00', 'de-AT', '2,00'],
		['2.0000EUR', '0.00 u', 'de-AT', '2,00 €'],
		['2.0000USD', '0.00 u', 'de-AT', '2,00 usd'],
		['2.0000USD', '0.00 U', 'de-AT', '2,00 USD'],
		['2.0000EUR', '<,$>U #,##0.00', 'de-AT', '€ 2,00'],
		['2.0000USD', '<,$>U #,##0.00', 'de-AT', 'USD 2,00'],
		['2.0000EUR', 'esc(0)', 'en-US', '2.00 EUR'],
		['1234.5000USD', 'esc(0)', 'en-US', '$1,234.50'],
	])('writes the amount %s with %s for %s', (value, picture, locale, text) => {
		expect(formatVisioValue({ value, unit: 'CY' }, picture, { locale })).toBe(text);
	});
	it('writes numbers and short dates in the language of the reader', async () => {
		const text = (value: string, unit: string, picture: string, locale: string) =>
			formatVisioValue({ value, unit }, picture, { locale });
		expect(text('66.92913385826772', 'M', '0.00 u', 'de-DE')).toBe('1,70 m');
		expect(text('48602.36220472441', 'MM', '#,##0.0 u', 'de-DE')).toBe('1.234.500,0 mm');
		expect(text('66.92913385826772', 'M', 'esc(10)', 'de-DE')).toBe('5\' 6,929"');
		expect(text('2010-10-12T00:00:00', 'DATE', 'esc(0)', 'de-DE')).toBe('12.10.2010');
		expect(text('2010-10-12T00:00:00', 'DATE', 'esc(0)', 'en-GB')).toBe('12/10/2010');
		expect(text('Room 1.5', 'STR', 'esc(0)', 'de-DE')).toBe('Room 1.5');
		const page = (await parseVsdx(native(), { locale: 'de-DE' })).pages[0]!;
		expect(page.shapes.map((item) => item.text.plainText)).toEqual(
			// As the Visio picture of this drawing, which was recorded with a decimal comma.
			[
				...['', '1m', '1,70', '1500 mm', '160 pt', '25 %', '57,9%', '45 deg', '5 ft 7 in'],
				...['70.000', 'ROOM', '40463', '1,5 m', '', '3000 mm', '38,1 mm'],
			],
		);
	});
	it('shows lengths in drawing units in the unit of the page', () => {
		expect(own('60', 'DL', 'esc(5)', 'MM')).toBe('1524.0 mm.');
		expect(own('60', 'DL', 'esc(5)', 'FT')).toBe('5.0 ft.');
		expect(own('60.745', 'DL', 'esc(8)', 'F_I')).toBe('5 0.745');
		expect(own('60', 'DL', 'esc(5)')).toBe('60.0 in.');
	});
	it('keeps the saved text of a shape with its own text when the picture is not known', async () => {
		const bytes = await fixture({
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape(
						'1',
						`<Section N="Field"><Row IX="0"><Cell N="Value" V="160"/><Cell N="Format" V="&lt;,$&gt;U #,##0.0" U="STR"/></Row></Section><Text><fld IX="0">€ 160,0</fld></Text>`,
					)}</Shapes>`,
				},
			],
		});
		expect((await parseVsdx(bytes)).pages[0]!.shapes[0]!.text.plainText).toBe('€ 160,0');
	});
	it('keeps the language of a saved text that still has the same number', async () => {
		const text = async (saved: string) => {
			const bytes = await fixture({
				pages: [
					{
						id: '0',
						contents: `<Shapes>${shape(
							'1',
							`<Section N="Field"><Row IX="0"><Cell N="Value" V="59.05511811023622" U="MM"/><Cell N="Format" V="0 u" U="STR"/></Row></Section><Text><fld IX="0">${saved}</fld></Text>`,
						)}</Shapes>`,
					},
				],
			});
			return (await parseVsdx(bytes)).pages[0]!.shapes[0]!.text.plainText;
		};
		expect(await text('1500 мм')).toBe('1500 мм');
		// An edit changed the value: the text is out of date.
		expect(await text('1200 мм')).toBe('1500 mm.');
	});

	/** One field per row: what the shape's rows and the master's say, and the text saved in the drawing. */
	const field = (cells: string, picture: string, index = 0) =>
		`<Row IX="${index}"><Cell N="Value" ${cells}/><Cell N="Format" V="${picture.replaceAll('<', '&lt;')}" U="STR"/></Row>`;
	const fields = (...rows: string[]) => `<Section N="Field">${rows.join('')}</Section>`;
	const shown = async (contents: string, master?: string, locale?: string) => {
		const bytes = await fixture({
			...(master ? { masters: [{ id: '2', shapes: shape('5', master) }] } : {}),
			pages: [
				{
					id: '0',
					contents: `<Shapes>${shape('1', contents, master ? 'Master="2"' : '')}</Shapes>`,
				},
			],
		});
		const drawing = await parseVsdx(bytes, locale ? { locale } : {});
		return drawing.pages[0]!.shapes[0]!.text.plainText;
	};
	it.each([
		['another sign', 'V="-12.5"', '0.00', '12.50', '-12.50'],
		['another place of the decimal point', 'V="12.3"', '0.0', '1.23', '12.3'],
		['a unit that is no longer written', 'V="59.05511811023622" U="MM"', '0', '1500 мм', '1500'],
		['another word', 'V="1" U="BOOL"', '@', 'FALSE', 'TRUE'],
		['the same number in another language', 'V="-1234.5"', '#,##0.0', '-1.234,5', '-1.234,5'],
	])('compares the saved text with the value: %s', async (_, cells, picture, saved, text) => {
		const own = `${fields(field(cells, picture))}<Text><fld IX="0">${saved}</fld></Text>`;
		expect(await shown(own)).toBe(text);
	});
	it.each([
		['V="59.05511811023622" U="MM" F="1500 mm"', '0 u', '1500 mm.'],
		['V="59.05511811023622" U="MM" F="1500 mm"', '0 U', '1500 mm.'],
		['V="59.05511811023622" F="1500 mm"', '0 u', '59 in.'],
		['V="1" F="20+3"', '0.0', '23.0'],
		['V="1" U="MM" F="20+3"', '0 u', '23'],
		['V="0.5" U="DA" F="45 deg"', '0 u', '45 deg.'],
		['V="60" U="DL" F="60 in"', '0 u', '60 in.'],
	])('writes the result of a formula in the unit of the cell: %s', async (cells, picture, text) => {
		const master = `${fields(field('V="118.1102362204724" U="MM"', '0 u'))}<Text><fld IX="0">3000 mm</fld></Text>`;
		expect(await shown(fields(field(cells, picture)), master)).toBe(text);
	});
	it('writes the result of a formula also with an unknown code', async () => {
		const master = `${fields(field('V="118.1102362204724" U="MM"', '0 u'))}<Text><fld IX="0">3000 mm</fld></Text>`;
		const row = `<Row IX="0"><Cell N="Value" V="1" F="20+3"/><Cell N="Format" V="esc(999)" U="STR" F="FIELDPICTURE(999)"/></Row>`;
		expect(await shown(fields(row), master)).toBe('23');
	});
	it('opens a drawing whose picture has more decimals than a number can have', async () => {
		const picture = `<,FEET/INCH>0.${'0'.repeat(101)} u`;
		const row = field('V="36"', picture);
		expect(await shown(`${fields(row)}<Text><fld IX="0">3 ft 0 in</fld></Text>`)).toBe('3 ft 0 in');
		const master = `${fields(field('V="12"', '0'))}<Text><fld IX="0">12</fld></Text>`;
		expect(await shown(fields(row), master)).toBe('36');
	});
	it("keeps the master's text for the fields that the shape has no value for", async () => {
		const master = `${fields(field('V="20"', '0'), field('V="59.05511811023622" U="MM"', '0u', 1))}<Text><fld IX="0">20</fld> | <fld IX="1">1500мм</fld></Text>`;
		expect(await shown(fields('<Row IX="0"><Cell N="Value" V="34"/></Row>'), master)).toBe(
			'34 | 1500мм',
		);
	});
	it('writes such a field again when its number is another one in the shape', async () => {
		// The page of the master is in millimetres, the one of the shape in inches.
		const code = '<Cell N="Format" V="esc(0)" U="STR" F="FIELDPICTURE(0)"/>';
		const master = `${fields(field('V="20"', '0'), `<Row IX="1"><Cell N="Value" V="0.125" U="DL"/>${code}</Row>`)}<Text><fld IX="0">20</fld> | <fld IX="1">3,175</fld></Text>`;
		expect(await shown(fields('<Row IX="0"><Cell N="Value" V="34"/></Row>'), master)).toBe(
			'34 | 0.125',
		);
		// A row with only a picture of its own.
		const length = `${fields(field('V="35.43307086614173" U="M"', '0u'))}<Text><fld IX="0">1m</fld></Text>`;
		const picture = '<Row IX="0"><Cell N="Format" V="0.00" U="STR" F="Inh"/></Row>';
		expect(await shown(fields(picture), length)).toBe('0.90');
	});
	it.each([
		['V="40463.5"', undefined, '10/12/2010'],
		['V="40463.5"', 'de-DE', '12.10.2010'],
		['V="2010-10-12T12:00:00" U="DATE"', 'de-DE', '12.10.2010'],
		['V="40463.999999"', 'de-DE', '13.10.2010'],
	])('writes the short date of %s for %s', async (cells, locale, text) => {
		const master = `${fields(field('V="40000"', 'ddddd'))}<Text><fld IX="0">7/6/2009</fld></Text>`;
		expect(await shown(fields(field(cells, 'ddddd')), master, locale)).toBe(text);
	});
	it('writes FORMAT pictures as before', () => {
		const number = (value: number) => ({ value, unit: 'scalar' as const });
		expect(formatNumberPicture(number(1.25), '0.#0')).toBe('1.25');
		expect(formatNumberPicture(number(1.5), '0.#0')).toBe('1.5');
		expect(formatNumberPicture(number(1.5), '0.')).toBe('2');
		expect(() => formatNumberPicture(number(Number.POSITIVE_INFINITY), '0')).toThrow(/FORMAT/);
	});
});
