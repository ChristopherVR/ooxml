import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { loadOdt } from './odt';

const NS = 'urn:oasis:names:tc:opendocument:xmlns:';
const odt = (body: string) =>
	zipSync({
		mimetype: [strToU8('application/vnd.oasis.opendocument.text'), { level: 0 }],
		'content.xml': strToU8(
			`<office:document-content xmlns:office="${NS}office:1.0" xmlns:text="${NS}text:1.0" xmlns:table="${NS}table:1.0" xmlns:draw="${NS}drawing:1.0" xmlns:svg="${NS}svg-compatible:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"><office:body><office:text>${body}</office:text></office:body></office:document-content>`,
		),
	});
const spaces = (count: number, times = 1) =>
	`<text:p>a${`<text:s text:c="${count}"/>`.repeat(times)}b</text:p>`;

it('keeps the spaces a paragraph asks for', async () => {
	const { model } = await loadOdt(odt(spaces(20)));
	const [block] = model.blocks;
	expect(block!.type === 'paragraph' && block!.runs.map(({ text }) => text).join('')).toBe(
		`a${' '.repeat(20)}b`,
	);
});

it('refuses a file whose space elements expand to millions', async () => {
	await expect(loadOdt(odt(spaces(65_536, 210)))).rejects.toThrow('too many spaces');
	await expect(loadOdt(odt(spaces(65_537)))).rejects.toThrow('space count');
});

const repeated = (cell: string, times: number) =>
	`<table:table><table:table-row><table:table-cell table:number-columns-repeated="${times}"><text:p>${cell}</text:p></table:table-cell></table:table-row></table:table>`;
const long = 'x'.repeat(1_000_000);

it.each([
	['a field', `<text:title>${long}</text:title>`],
	['a comment', `<office:annotation><text:p>${long}</text:p></office:annotation>`],
	[
		'the author of a comment',
		`<office:annotation><dc:creator>${long}</dc:creator></office:annotation>`,
	],
])('counts the text of %s each time that a cell repeats it', async (_name, cell) => {
	await expect(loadOdt(odt(repeated(cell, 40)))).rejects.toThrow('too much text');
});

it('counts the empty elements within a field each time that a cell repeats it', async () => {
	const field = `<text:title>${'<text:span/>'.repeat(10_000)}</text:title>`;
	await expect(loadOdt(odt(repeated(field, 40)))).rejects.toThrow('too many converted elements');
});

it('keeps the text of a field and of a comment', async () => {
	const { model } = await loadOdt(
		odt(
			'<text:p><text:title>The <text:span>title</text:span></text:title><office:annotation><dc:creator> Ann </dc:creator><text:p>A</text:p><text:p>B</text:p></office:annotation></text:p>',
		),
	);
	const [block] = model.blocks;
	expect(block!.type === 'paragraph' && block!.runs.map(({ text }) => text).join('')).toBe(
		'The title',
	);
	expect(model.comments).toMatchObject([{ author: 'Ann', text: 'A\nB' }]);
});
