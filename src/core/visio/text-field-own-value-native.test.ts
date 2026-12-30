import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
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
	formatVisioValue({ value, ...(unit ? { unit } : {}) }, picture, page);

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
});
