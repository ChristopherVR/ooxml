import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { documentParagraphs } from '../cell-blocks';
import type { Block } from '../model';
import { loadDocx } from '../parse';
import { mergeFields } from './index';
import { code, complex, paragraph, run, template } from './test-fixture';

const field = (instruction: string) => complex(code(` ${instruction} `), 'x');
const texts = (blocks: readonly Block[]) =>
	documentParagraphs(blocks).map((item) => item.runs.map((r) => r.text).join(''));
const cell = (inner: string) => `<w:tc><w:tcPr/>${inner}</w:tc>`;
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
const table = (...rows: string[]) =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
const documentXml = async (bytes: Uint8Array) =>
	(await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');

const PNG_BASE64 =
	'iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAIAAAA2iEnWAAAAEElEQVR4nGP4z8AARAwoFABE0AX7pM/egAAAAABJRU5ErkJggg==';
const PNG = Uint8Array.from(atob(PNG_BASE64), (char) => char.charCodeAt(0));

const ORDERS = {
	Orders: [
		{ values: { No: '1' }, regions: { Lines: [{ Item: 'Pen' }, { Item: 'Ink' }] } },
		{ values: { No: '2' }, regions: { Lines: [] } },
		{ values: { No: '3' }, regions: { Lines: [{ Item: 'Cup' }] } },
	],
};

describe('regions inside regions', () => {
	it('repeats the rows of a child region for each row of its parent', async () => {
		const loaded = await template(
			table(
				row(cell(paragraph(field('MERGEFIELD TableStart:Orders') + field('MERGEFIELD No')))),
				row(
					cell(
						paragraph(
							field('MERGEFIELD TableStart:Lines') +
								field('MERGEFIELD No') +
								run('-') +
								field('MERGEFIELD Item') +
								field('MERGEFIELD TableEnd:Lines'),
						),
					),
				),
				row(cell(paragraph(run('end') + field('MERGEFIELD TableEnd:Orders')))),
			) + paragraph(run('after')),
		);
		const { model, regions } = await mergeFields(
			loaded.model,
			{ values: {}, regions: ORDERS },
			{ unlink: true },
		);
		const expected = ['1', '1-Pen', '1-Ink', 'end', '2', 'end', '3', '3-Cup', 'end', 'after'];
		expect(texts(model.blocks)).toEqual(expected);
		expect(regions.map(({ name, rows }) => [name, rows])).toEqual([
			['Orders', 3],
			['Lines', 2],
			['Lines', 0],
			['Lines', 1],
		]);
		const reopened = await loadDocx(await loaded.save(model));
		expect(texts(reopened.model.blocks)).toEqual(expected);
	});

	it('repeats the paragraphs of a child region for each row of its parent', async () => {
		const loaded = await template(
			[
				field('MERGEFIELD TableStart:Orders'),
				run('Order ') + field('MERGEFIELD No'),
				field('MERGEFIELD TableStart:Lines') +
					field('MERGEFIELD Item') +
					field('MERGEFIELD TableEnd:Lines'),
				field('MERGEFIELD TableEnd:Orders'),
			]
				.map(paragraph)
				.join(''),
		);
		const { model } = await mergeFields(
			loaded.model,
			{ values: {}, regions: ORDERS },
			{ unlink: true },
		);
		expect(texts(model.blocks).filter(Boolean)).toEqual([
			'Order 1',
			'Pen',
			'Ink',
			'Order 2',
			'Order 3',
			'Cup',
		]);
	});
});

describe('pictures as values', () => {
	it('writes a picture value once, at the size asked for, and reopens it', async () => {
		const loaded = await template(
			paragraph(field('MERGEFIELD Logo')) + paragraph(field('MERGEFIELD Logo')),
		);
		const { model } = await mergeFields(
			loaded.model,
			{ values: { Logo: { bytes: PNG, widthPx: 20, altText: 'Logo' } } },
			{ unlink: true },
		);
		const bytes = await loaded.save(model);
		const names = Object.keys((await JSZip.loadAsync(bytes)).files);
		expect(names.filter((name) => /^word\/media\/./.test(name))).toHaveLength(1);
		const reopened = await loadDocx(bytes);
		const images = documentParagraphs(reopened.model.blocks).flatMap((item) =>
			item.runs.flatMap((r) => r.image ?? []),
		);
		expect(images).toHaveLength(2);
		expect(images[0]).toMatchObject({ altText: 'Logo' });
		expect(images[0]!.widthPx).toBeCloseTo(20, 1);
		expect(images[0]!.heightPx).toBeCloseTo(30, 1);
	});

	it('takes PNG and JPEG data URLs in HTML and refuses every other source', async () => {
		const loaded = await template(paragraph(field('MERGEFIELD Body')));
		const { model, htmlIssues } = await mergeFields(
			loaded.model,
			{
				values: {
					Body: `<p><img src="data:image/png;base64,${PNG_BASE64}" width="8"><img src="https://example.com/a.png"><img src="file:///c:/a.png"><img src="data:image/svg+xml;base64,AAAA"></p>`,
				},
				html: ['Body'],
			},
			{ unlink: true },
		);
		const images = documentParagraphs(model.blocks).flatMap((item) =>
			item.runs.flatMap((r) => r.image ?? []),
		);
		expect(images).toMatchObject([{ widthPx: 8, heightPx: 12, contentType: 'image/png' }]);
		expect(new Set(htmlIssues)).toEqual(new Set(['image-refused']));
	});

	it('rejects bytes that are no picture', async () => {
		const loaded = await template(paragraph(field('MERGEFIELD Logo')));
		await expect(
			mergeFields(loaded.model, { values: { Logo: { bytes: new Uint8Array([1, 2]) } } }),
		).rejects.toThrow(TypeError);
	});
});

describe('lockResults', () => {
	it.each([
		['complex', field('MERGEFIELD Name'), /<w:fldChar[^>]*w:fldLock="(?:1|true)"/],
		[
			'simple',
			`<w:fldSimple w:instr=" MERGEFIELD Name ">${run('x')}</w:fldSimple>`,
			/<w:fldSimple[^>]*w:fldLock="(?:1|true)"/,
		],
	])('locks a kept %s field, so Update Field leaves its result', async (_kind, inner, lock) => {
		const loaded = await template(paragraph(inner));
		const { model } = await mergeFields(
			loaded.model,
			{ values: { Name: 'Ada' } },
			{ lockResults: true },
		);
		const bytes = await loaded.save(model);
		expect(await documentXml(bytes)).toMatch(lock);
		expect(texts((await loadDocx(bytes)).model.blocks)).toEqual(['Ada']);
	});
});
