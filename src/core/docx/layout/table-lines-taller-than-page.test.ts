// Lines taller than a page in tables, with and without footnotes. The pages are those of Word 16:
// at the top of a page every cell keeps its first line, however tall, and goes on with the rest on
// the next one. A table never leaves pages behind on which nothing is placed.
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { noteReference, withFootnotes } from '../test-support/footnotes-fixture';
import { withHeaderPicture } from '../test-support/header-picture-fixture';
import { courier, drawnLines } from '../test-support/word-tables';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';

const START = '<w:vMerge w:val="restart"/>';
const ON = '<w:vMerge/>';
const p = (text = '', more = '', pPr = '') =>
	`<w:p><w:pPr>${pPr}</w:pPr>${text && `<w:r><w:t>${text}</w:t></w:r>`}${more}</w:p>`;
/** A paragraph of one line of `points`. */
const tall = (points = 1000) =>
	p('tall', '', `<w:spacing w:line="${points * 20}" w:lineRule="exact"/>`);
const texts = (name: string, count: number) =>
	Array.from({ length: count }, (_, index) => `${name}${index + 1}`);
const lines = (name: string, count: number) =>
	texts(name, count)
		.map((text) => p(text))
		.join('');
const cell = (body: string, merge = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${merge}</w:tcPr>${body || p()}</w:tc>`;
const table = (...rows: string[][]) =>
	`<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(rows[0]!.length)}</w:tblGrid>${rows.map((cells) => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>${p('after')}`;

const plain = [cell(p('x')), cell(p('q'))];
const noted = [cell(p('x', noteReference())), cell(p('q'))];
const big = tall() + p('t2') + p('t3');

/** The texts of each page, in the order of the alphabet. */
async function pagesOf(bytes: Uint8Array): Promise<string[][]> {
	const layout = layoutDocumentModel((await loadDocx(bytes)).model, courier);
	return drawnLines(layout).map((page) => page.map(([text]) => text).sort());
}
const pack = async (body: string, sectPr?: string) =>
	withFootnotes(await packProbe(body, sectPr, 15, false));

describe('a line taller than the page in a table', () => {
	it.each([640, 700, 1000])('ends below a footnote and beside a merge: %s pt', async (points) => {
		const body = table(
			noted,
			[cell(p('m'), START), cell(tall(points))],
			[cell('', ON), cell(p('d'))],
		);
		const pages = await pagesOf(await pack(body));
		expect(pages).toHaveLength(3);
		expect(pages.flat().sort()).toEqual(['after', 'd', 'm', 'q', 'tall', 'x1']);
		expect(pages[2]).toEqual(['after', 'd']);
	});

	it.each<[string, string[][], string[][]]>([
		[
			'beside long text',
			[noted, [cell(lines('d', 60)), cell(big)]],
			[
				['q', 'x1'],
				[...texts('d', 52), 'tall'],
				[...texts('d', 60).slice(52), 'after', 't2', 't3'],
			],
		],
		[
			'without a footnote',
			[plain, [cell(p('d')), cell(big)]],
			[
				['q', 'x'],
				['d', 'tall'],
				['after', 't2', 't3'],
			],
		],
		[
			'in the first row',
			[[cell(big), cell(p('d'))]],
			[
				['d', 'tall'],
				['after', 't2', 't3'],
			],
		],
		[
			'twice in a cell',
			[noted, [cell(tall() + tall() + p('t2')), cell(lines('d', 60))]],
			[
				['q', 'x1'],
				[...texts('d', 52), 'tall'],
				[...texts('d', 60).slice(52), 'tall'],
				['after', 't2'],
			],
		],
		[
			'in a merge that ends there',
			[noted, [cell(big, START), cell(p('b'))], [cell('', ON), cell(p('d'))]],
			[
				['b', 'q', 'x1'],
				['d', 'tall'],
				['after', 't2', 't3'],
			],
		],
		[
			'in a merge beside the footnote',
			[
				[cell(tall(), START), cell(p('x', noteReference()))],
				[cell('', ON), cell(p('d'))],
			],
			[['x1'], ['d', 'tall'], ['after']],
		],
	])('keeps the rest of its cell for the next page: %s', async (_name, rows, expected) => {
		const pages = await pagesOf(await pack(table(...rows)));
		expect(pages).toEqual(expected.map((page) => [...page].sort()));
	});

	it('keeps space after with the last line above a footnote', async () => {
		const spaced = p('', '', '<w:spacing w:before="173" w:after="259"/>');
		const body = table([cell(p()), cell(spaced + tall() + p('r', noteReference()))]);
		// Word: the empty paragraph, the tall line and the reference each have a page.
		expect(await pagesOf(await pack(body))).toEqual([[], ['tall'], ['after', 'r1']]);
	});
});

// Text of ordinary size: the last line above the note has space after it, which the cut left out.
it.each([
	[60, 2],
	[110, 3],
])('ends a merge of %s lines beside a nested table with a footnote', async (count, expected) => {
	const words = `<w:r><w:t xml:space="preserve">${'aaaaa '.repeat(3)}</w:t></w:r>`;
	const note = `<w:p>${words}${noteReference()}${words}</w:p>`;
	const spaced = p('aaaaa', '', '<w:spacing w:before="200" w:after="200"/>');
	const turned = '<w:tc><w:tcPr><w:textDirection w:val="btLr"/></w:tcPr><w:p/></w:tc>';
	const nested = `<w:tbl><w:tblPr><w:tblCellMar><w:left w:w="150" w:type="dxa"/><w:right w:w="150" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="500"/><w:gridCol w:w="500"/></w:tblGrid><w:tr><w:tc>${note}${spaced}${p('aaaaa').repeat(3)}</w:tc>${turned}</w:tr></w:tbl>`;
	const body = table(
		[cell(p() + nested + p()), cell(lines('m', count), START)],
		[cell(''), cell('', ON)],
	).replace('<w:gridCol w:w="2000"/></w:tblGrid>', '<w:gridCol w:w="900"/></w:tblGrid>');
	const pages = await pagesOf(await pack(body));
	expect(pages).toHaveLength(expected);
	expect(pages.flat().filter((text) => text.startsWith('m'))).toHaveLength(count);
});

describe('a merged cell below a picture that leaves no room', () => {
	const columns =
		'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:equalWidth="0"><w:col w:w="5000" w:space="360"/><w:col w:w="4000"/></w:cols></w:sectPr>';

	it.each([1, 30])('keeps its %s lines in columns of different widths', async (count) => {
		const body = table(
			[cell(lines('m', count), START), cell(p('b'))],
			[cell('', ON), cell(p('c'))],
			[cell('', ON), cell(p('d'))],
		);
		const bytes = await withHeaderPicture(await packProbe(body, columns, 15, false), 690);
		const pages = await pagesOf(bytes);
		expect(pages.flat().sort()).toEqual([...texts('m', count), 'after', 'b', 'c', 'd'].sort());
	});

	// Word has no empty page before the table and below it.
	it('has one line on a page, as Word has', async () => {
		const body = table([cell(lines('d', 30)), cell(p('e'))]);
		const bytes = await withHeaderPicture(await packProbe(body, undefined, 15, false), 690);
		const pages = (await pagesOf(bytes)).filter((page) => page.length);
		expect(pages.slice(0, 3)).toEqual([['d1', 'e'], ['d2'], ['d3']]);
		expect(pages).toHaveLength(31);
	});
});
