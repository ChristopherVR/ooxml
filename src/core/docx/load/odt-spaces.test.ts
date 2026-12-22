import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { loadOdt } from './odt';

const NS = 'urn:oasis:names:tc:opendocument:xmlns:';
const odt = (body: string, styles = '') =>
	zipSync({
		mimetype: [strToU8('application/vnd.oasis.opendocument.text'), { level: 0 }],
		'content.xml': strToU8(
			`<office:document-content xmlns:office="${NS}office:1.0" xmlns:text="${NS}text:1.0" xmlns:table="${NS}table:1.0" xmlns:draw="${NS}drawing:1.0" xmlns:svg="${NS}svg-compatible:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:style="${NS}style:1.0" xmlns:fo="${NS}xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`,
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

const textStyle = (properties: string) =>
	`<style:style style:name="T" style:family="text"><style:text-properties ${properties}/></style:style>`;
const firstRuns = async (body: string, styles = '') => {
	const { model } = await loadOdt(odt(body, styles));
	const [block] = model.blocks;
	if (block?.type !== 'paragraph') throw new Error('no paragraph');
	return { model, runs: block.runs };
};

it.each([
	['fo:font-family', 'fontFamily'],
	['style:font-name', 'fontFamily'],
	['style:font-name-asian', 'fontFamilyEastAsia'],
	['style:font-name-complex', 'fontFamilyComplexScript'],
] as const)('ignores a %s of more than 255 characters', async (attribute, key) => {
	const body = '<text:p><text:span text:style-name="T">a</text:span></text:p>';
	for (const [length, kept] of [
		[255, true],
		[256, false],
	] as const) {
		const name = 'f'.repeat(length);
		const { runs } = await firstRuns(body, textStyle(`${attribute}="${name}"`));
		expect(runs[0]!.text).toBe('a');
		expect(runs[0]![key]).toBe(kept ? name : undefined);
	}
});

it('opens a cell with a font name of a million characters that repeats', async () => {
	const { model } = await loadOdt(
		odt(
			repeated('<text:span text:style-name="T">a</text:span>', 5_000),
			textStyle(`fo:font-family="${long}"`),
		),
	);
	expect(JSON.stringify(model).length).toBeLessThan(10_000_000);
});

it('leaves out a link address of more than 4096 characters and says so', async () => {
	const link = (length: number) =>
		`<text:p><text:a xlink:href="${'https://e.test/'.padEnd(length, 'x')}">a</text:a></text:p>`;
	const kept = await firstRuns(link(4096));
	expect(kept.runs[0]!.link?.href).toHaveLength(4096);
	expect(kept.model.warnings).not.toContainEqual(expect.stringContaining('too long'));
	const dropped = await firstRuns(link(4097));
	expect(dropped.runs[0]).toMatchObject({ text: 'a' });
	expect(dropped.runs[0]!.link).toBeUndefined();
	expect(dropped.model.warnings).toContain('A link address that is too long was left out.');
});

it('counts a link address with each run that carries it', async () => {
	const pieces = 'a<text:tab/>'.repeat(5_000);
	const address = 'https://e.test/'.padEnd(4096, 'x');
	await expect(
		loadOdt(odt(`<text:p><text:a xlink:href="${address}">${pieces}</text:a></text:p>`)),
	).rejects.toThrow('too much text');
});

it('leaves out list labels of more than 255 characters', async () => {
	const list = (label: string) =>
		loadOdt(
			odt(
				'<text:list text:style-name="L"><text:list-item><text:p>a</text:p></text:list-item></text:list>',
				`<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-prefix="${label}" style:num-suffix="${label}"/><text:list-level-style-bullet text:level="2" text:bullet-char="${label}"/></text:list-style>`,
			),
		);
	const labels = async (label: string) => {
		const { model } = await list(label);
		const [definition] = Object.values(model.numberingCatalog!.abstractNums);
		return [definition!.levels[0]!.lvlText, definition!.levels[1]!.lvlText];
	};
	expect(await labels('-')).toEqual(['-%1-', '-']);
	expect(await labels('x'.repeat(256))).toEqual(['%1', '\u2022']);
});
