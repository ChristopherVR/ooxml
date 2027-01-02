// Which formulas of a copied workbook lead out of it, and where they can stand.
import { describe, expect, it } from 'vitest';
import { fetches, withoutFetching } from './workbook-formulas';

const escaped = (text: string) =>
	text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');
const without = (xml: string) => withoutFetching(`<r xmlns:x="urn:x">${xml}</r>`, () => {});
const cell = (formula: string) => `<c r="A1"><f>${escaped(formula)}</f><v>7</v></c>`;

const LEADS_OUT = [
	"zzapp|'topic'!item",
	"'zzapp'|'topic'!item",
	"'zzapp|topic'!item",
	"1+SUM(zzapp \n|\t'topic' ! item)",
	'zzapp|topic!item',
	`"a|b"&zzapp|'it''s'!'item'`,
	"'https://host/[a]Sheet1'!A1",
	"'https://host/a'!Name",
	"SUM(A1,'\\\\server\\share\\[a]Sheet1'!A1)",
	"'C:\\dir\\[a]Sheet1'!A1",
	'C:\\dir\\a!Name',
	"'[a]My Sheet'!A1",
	'[a]Sheet1!A1',
	'[1]Sheet1!A1+1',
	'SUM([1]Sheet1:Sheet2!A1)',
	'[1]!Name',
	'Book1.xlsx!Name',
	"'My Book.xlsm'!Name",
	'T1[a]+[a]Sheet1!A1',
	"'a\"b'!A1+zz|t!i",
	'"no end',
	"'no end",
	'T1[no end',
	'1'.repeat(70_000),
];
const STAYS = [
	'"a|b"',
	'HYPERLINK("https://host/[a]x","C:\\x")&"it\'s ""x|y"""',
	'IF(A1="IMAGE (1)","[1]Sheet1!A1","\\\\a\\b")',
	"'My Sheet'!A1/'it''s'!B2",
	"'Jan:Mar'!A1+Jan:Mar!B2",
	'SUM(T1[a|b],T1[[#This Row],[https://x]],T1[[#All],[a]:[b]])',
	"T1[it''s]+T1['[a']]&T1[[a] ]",
	'[@Total]*2',
	'[0]!Name',
	"'[0]Sheet1'!A1",
	'#REF!*{1,2;3,4}',
	'A1#+\\name',
];

describe('a formula', () => {
	it.each(LEADS_OUT)('leads out of its workbook: %s', (formula) => {
		expect(fetches(formula)).toBe(true);
		expect(without(cell(formula))).toBe('<r xmlns:x="urn:x"><c r="A1"><v>7</v></c></r>');
	});

	it.each(STAYS)('stays in its workbook: %s', (formula) => {
		expect(fetches(formula)).toBe(false);
		expect(without(cell(formula))).toContain(cell(formula));
	});

	it('names fields of any name in a pivot table', () => {
		expect(fetches("Region['East West']*'Sales / [x|y]'", true)).toBe(false);
		expect(fetches('WEBSERVICE("https://host/")', true)).toBe(true);
		expect(fetches("zz|'t'!i", true)).toBe(true);
	});
});

describe('a formula that leads out', () => {
	const DDE = 'zz|t!i';
	it.each([
		['a name', `<definedName name="n">${DDE}</definedName>`],
		['a validation', `<dataValidation><formula1>1</formula1><formula2>${DDE}</formula2>`],
		['a newer validation', `<x:formula1><x:f>${DDE}</x:f></x:formula1>`],
		['a format', `<cfRule><formula>${DDE}</formula></cfRule>`],
		['a series of a chart', `<x:numRef><x:f>${DDE}</x:f></x:numRef>`],
		['the name of a newer chart', `<x:nf>${DDE}</x:nf>`],
		['the cells of a filtered series', `<x:sqref>${DDE}</x:sqref>`],
		['a column of a table', `<calculatedColumnFormula>${DDE}</calculatedColumnFormula>`],
		['the totals of a table', `<totalsRowFormula>${DDE}</totalsRowFormula>`],
		['the text of a shape', `<x:sp macro="" textlink="${DDE}"/>`],
		['a click on a shape', `<x:sp macro="[1]!Run"/>`],
		['a field of a pivot table', `<cacheField formula='${DDE}'/>`],
		['a cell with an element in it', `<c><f>zz<x:a/>|t!i</f></c>`],
		['a program of a link', `<ddeLink ddeService="zz" ddeTopic="t"/>`],
		['an object of a link', `<x:oleLink progId="zz"/>`],
		['the list of links', `<externalReferences/>`],
	])('is refused in %s', (_name, xml) => {
		const open = /^<dataValidation>/.test(xml) ? `${xml}</dataValidation>` : xml;
		expect(without(open)).toBeUndefined();
	});

	it.each([
		['numbers', '<f>zz&#124;t!i</f>'],
		['a comment', '<f>zz<!-- -->|t!i</f>'],
		['a section', '<f><![CDATA[zz|t!i]]></f>'],
		['an instruction', '<f>zz<?a b?>|t!i</f>'],
		['a quote in a tag', '<f ca=">&quot;">zz|t!i</f>'],
		['an array', '<f t="array" ref="A1:A2">zz|t!i</f>'],
	])('goes from a cell, also with %s', (_name, formula) => {
		expect(without(`<c>${formula}<v>7</v></c>`)).toContain('<c><v>7</v></c>');
	});

	it('is not looked for in the text of a cell', () => {
		const text = '<si><t>formula="zz|t!i" textlink="[1]S!A1"</t></si>';
		expect(without(text)).toContain(text);
	});
});

it('reads a sheet in linear time', () => {
	const start = performance.now();
	for (const part of ['<f ', '<f "', '<f>', "<f x='", '<formula', ' macro="', '&', "'", '[a'])
		try {
			without(`<f>${part.repeat(50_000)}</f>`);
		} catch {
			// Not markup.
		}
	expect(performance.now() - start).toBeLessThan(4000);
});
