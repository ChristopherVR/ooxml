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
const field = async (
	value: string,
	picture: string,
	language: string,
	unit = '',
	before?: string,
	stored = 'stored',
	formula = '',
) => {
	const bytes = await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape(
					'1',
					`<Section N="Field"><Row IX="0"><Cell N="Value" V="${value}"${unit && ` U="${unit}"`}${formula && ` F="${formula}"`}/><Cell N="Format" V="${picture}" U="STR"/></Row></Section><Section N="Character">${row(0, before ?? language)}${row(1, language)}</Section><Text>${before === undefined ? '' : 'On '}<cp IX="1"/><fld IX="0">${stored}</fld></Text>`,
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
	// Recorded with Visio 16, which wrote these in 31 languages.
	it.each([
		['ru-RU', "{{d MMMM yyyy 'г.'}}", '12 октября 2010 г.'],
		['1049', '{{dddd, dd MMMM}}', 'вторник, 12 октября'],
		['pl-PL', '{{d MMMM yyyy}}', '12 października 2010'],
		['pl-PL', '{{MMMM yyyy}}', 'październik 2010'],
		['de-DE', '{{dddd, d. MMMM yyyy}}', 'Dienstag, 12. Oktober 2010'],
		['fr-FR', '{{d MMMM yyyy}}', '12 octobre 2010'],
		['de-DE', '{{dd.MM.yyyy}}', '12.10.2010'],
	])('writes names in the language of the text: %s %s', async (language, picture, shown) => {
		expect(await field('40463', picture.replaceAll("'", '&apos;'), language)).toBe(shown);
		expect(
			await field('2010-10-12T00:00:00', picture.replaceAll("'", '&apos;'), language, 'DATE'),
		).toBe(shown);
	});
	it.each([
		// Visio's own short names and signs for the half of the day, and its capital month.
		['de-DE', '{{d MMM yyyy}}'],
		['ru-RU', '{{ddd d}}'],
		['fr-FR', '{{d MMMM h:mm tt}}'],
		['ru-RU', '{{MMMM yyyy}}'],
		// The second form of the month, which Visio takes before a day too.
		['ru-RU', '{{MMMM d}}'],
		['el-GR', '{{MMMM yyyy}}'],
		['zh-TW', '{{d MMMM}}'],
	])(
		'keeps the stored text for names that are not known here: %s %s',
		async (language, picture) => {
			expect(await field('40463', picture, language)).toBe('stored');
		},
	);
	it.each([
		['de-DE', '{{d MMM yyyy}}', '12 Okt 2010'],
		['fr-FR', '{{d MMM yyyy}}', '12 oct. 2010'],
		['ru-RU', '{{MMMM yyyy}}', '\u041e\u043a\u0442\u044f\u0431\u0440\u044c 2010'],
	])('keeps them for a date with its unit too: %s %s', async (language, picture, saved) => {
		const shown = (value: string, text = saved, formula = '') =>
			field(value, picture, language, 'DATE', undefined, text, formula);
		expect(await shown('2010-10-12T00:00:00')).toBe(saved);
		// Not the text of another date, nor one a formula gives now.
		expect(await shown('2011-11-15T00:00:00')).toMatch(/Nov\w* 2011$/);
		expect(await shown('2010-10-12T00:00:00', saved, 'NOW()')).toMatch(/^(?!.*2010).*\d{4}$/);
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
		expect(await field('40463', '{{d MMMM yyyy}}', 'en-US', '', 'de-DE')).toBe(
			'On 12 October 2010',
		);
		expect(await field('40463', '{{d MMMM yyyy}}', '1031', '', '1033')).toBe('On 12 Oktober 2010');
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
