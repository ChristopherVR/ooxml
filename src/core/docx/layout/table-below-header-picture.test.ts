// A picture in the header that text clears leaves a table less than a whole page each time, so
// "the top of the page" never comes: rows have to make progress below it, or the table never ends.
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { withHeaderPicture } from '../test-support/header-picture-fixture';
import { courier, drawnLines } from '../test-support/word-tables';
import { packProbe } from '../word-spacing-docs';
import { layoutDocumentModel } from './layout';

const START = '<w:vMerge w:val="restart"/>';
const ON = '<w:vMerge/>';
const texts = (name: string, count: number) =>
	Array.from({ length: count }, (_, index) => `${name}${index + 1}`);
const lines = (name: string, count: number) =>
	texts(name, count)
		.map((text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`)
		.join('');
const cell = (body: string, merge = '', width = 2000) =>
	`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${merge}</w:tcPr>${body || '<w:p/>'}</w:tc>`;
const table = (rows: string[][], width = 2000) =>
	`<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${width}"/>`.repeat(rows[0]!.length)}</w:tblGrid>${rows.map((cells) => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>`;

/** Two merges that end in different rows, each longer than a page. */
const merges = (width?: number) =>
	table(
		[
			[
				cell(lines('a', 130), START, width),
				cell(lines('b', 130), START, width),
				cell(lines('c', 1)),
			],
			[cell('', ON, width), cell('', ON, width), cell(lines('d', 1))],
			[cell('', ON, width), cell(lines('e', 1), '', width), cell(lines('f', 1))],
		],
		width,
	);

async function layOut(bytes: Uint8Array) {
	const layout = layoutDocumentModel((await loadDocx(bytes)).model, courier);
	const drawn = drawnLines(layout).flat();
	return { layout, drawn, names: drawn.map(([text]) => text) };
}

describe('a table below a picture in the header', () => {
	it.each([158, 300, 450])('carries merged text over pages below %s pt', async (height) => {
		const body = merges() + lines('after', 1);
		const { drawn, names } = await layOut(
			await withHeaderPicture(await packProbe(body, undefined, 15, false), height),
		);
		for (const text of [...texts('a', 130), ...texts('b', 130), 'd1', 'e1', 'f1', 'after1'])
			expect(names.filter((name) => name === text)).toEqual([text]);
		expect(Math.max(...drawn.map(([, , y]) => y))).toBeLessThan(720);
	});

	it('places a line that is taller than the room on every page', async () => {
		const big =
			'<w:p><w:pPr><w:spacing w:line="12000" w:lineRule="exact"/></w:pPr><w:r><w:t>big</w:t></w:r></w:p>';
		const body = table([[cell(big)]]) + lines('after', 1);
		const { layout, names } = await layOut(
			await withHeaderPicture(await packProbe(body, undefined, 15, false), 300),
		);
		expect(names).toEqual(['big', 'after1']);
		expect(layout.pages.length).toBeLessThan(6);
	});
});

describe('a table over columns of different widths', () => {
	it('keeps the text of its merges', async () => {
		const section =
			'<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="2" w:equalWidth="0"><w:col w:w="5000" w:space="360"/><w:col w:w="4000"/></w:cols></w:sectPr>';
		const { names } = await layOut(await packProbe(merges(1200), section, 15, false));
		for (const text of [...texts('a', 130), ...texts('b', 130)])
			expect(names.filter((name) => name === text)).toEqual([text]);
	});
});
