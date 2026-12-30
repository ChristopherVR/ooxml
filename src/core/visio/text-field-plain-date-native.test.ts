import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { editVsdx } from './edit';
import { parseVsdx } from './parser';
import { fixture, shape } from './test-fixtures';

const native = () =>
	readFileSync(new URL('./__fixtures__/field-plain-date-native.vsdx', import.meta.url));
const texts = async (bytes: Uint8Array) =>
	Object.fromEntries(
		(await parseVsdx(bytes)).pages[0]!.shapes.map((item) => [item.name, item.text.plainText]),
	);
/** What Visio shows. The master's own text, which every instance inherits, is 11/16/2009. */
const VISIO = {
	back: '',
	date: '10/12/2010',
	'month name': '12-Oct-10',
	time: '2:00 PM',
	'date and time': '2011-11-01 23:59',
	'no date': '',
};

const row = (index: number, language: string) =>
	`<Row IX="${index}"><Cell N="LangID" V="${language}"/></Row>`;
/** The text of a shape whose only field has this value; `before` is a run in its own language. */
const field = async (value: string, picture: string, language: string, before?: string) => {
	const bytes = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape(
					'1',
					`<Section N="Field"><Row IX="0"><Cell N="Value" V="${value}"/><Cell N="Format" V="${picture}" U="STR"/></Row></Section><Section N="Character">${row(0, before ?? language)}${row(1, language)}</Section><Text>${before === undefined ? '' : 'On '}<cp IX="1"/><fld IX="0">stored</fld></Text>`,
				)}</Shapes>`,
			},
		],
	});
	return (await parseVsdx(bytes)).pages[0]!.shapes[0]!.text.plainText;
};

describe('dates saved as plain numbers', () => {
	it("shows each instance's own date, as Visio does", async () => {
		expect(await texts(native())).toEqual(VISIO);
	});
	it('keeps them through an unrelated edit', async () => {
		const page = (await parseVsdx(native())).pages[0]!;
		const saved = await editVsdx(native(), [
			{ type: 'rename-page', pageId: page.id, name: 'Milestones' },
		]);
		expect(await texts(saved.bytes)).toEqual(VISIO);
	});
	it('rounds to the second', async () => {
		expect(await field('40463.4999999', '{{H:mm:ss}}', 'en-US')).toBe('12:00:00');
		expect(await field('40463.49999', '{{H:mm:ss}}', 'en-US')).toBe('11:59:59');
	});
	it('shows nothing outside the range of dates', async () => {
		expect(await field('-0.5', '{{M/d/yyyy}}', 'en-US')).toBe('');
		expect(await field('802074', '{{M/d/yyyy}}', 'en-US')).toBe('12/31/4095');
		expect(await field('802075', '{{M/d/yyyy}}', 'en-US')).toBe('');
		expect(await field('2958465', '{{M/d/yyyy}}', 'en-US')).toBe('');
		expect(await field('0', '{{M/d/yyyy}}', 'en-US')).toBe('12/30/1899');
	});
	it('keeps the stored text for names in another language', async () => {
		expect(await field('40463', '{{d MMMM yyyy}}', 'de-DE')).toBe('stored');
		expect(await field('40463', '{{dd.MM.yyyy}}', 'de-DE')).toBe('12.10.2010');
	});
	it.each(['1033', '2057', 'en-GB'])(
		'writes English names for the language %s',
		async (language) => {
			expect(await field('40463.5631', '{{dddd d MMMM yyyy h:mm tt}}', language)).toBe(
				'Tuesday 12 October 2010 1:30 PM',
			);
		},
	);
	it("takes the language of the field's own run", async () => {
		expect(await field('40463', '{{d MMMM yyyy}}', 'en-US', 'de-DE')).toBe('On 12 October 2010');
		expect(await field('40463', '{{d MMMM yyyy}}', '1031', '1033')).toBe('On stored');
	});
	it.each([
		'{{M/d/yyyy}} {{h:mm}}',
		'{{ddddd}}',
		'{{MMMMM}}',
		'{{h:mm t}}',
		'{{y}}',
		'{{h:mm AM/PM}}',
		'{{d &quot;de&quot; M}}',
	])(
		'keeps the stored text for the picture %s, which Visio reads in its own way',
		async (picture) => {
			expect(await field('40463.5631', picture, 'en-US')).toBe('stored');
		},
	);
	it('leaves plain numbers without a date picture alone', async () => {
		expect(await field('40463', '0', 'en-US')).toBe('40463');
	});
});
