import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import type { TextMeasurer } from '../layout/index';
import { pageLines } from '../pdf-import/lines';
import { exportDocxPdf } from './index';
import { anchoredPicture, picturePackage } from '../test-support/picture-package';

const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};

const fixturePage =
	'<w:pgSz w:w="7500" w:h="3750"/>' +
	'<w:pgMar w:top="300" w:right="300" w:bottom="300" w:left="300" w:header="0" w:footer="0" w:gutter="0"/>';
const exactParagraphStart =
	'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:lineRule="exact" w:line="300"/></w:pPr>';

const numbered = (label: string, count: number) =>
	Array.from({ length: count }, (_, index) => label + ' ' + (index + 1));

it('matches Word on all seven pages after a late wrap cycle (#847)', async () => {
	const fixture = new URL(
		'../layout/fixtures/word-layout-reports/issue-847-float-wrap-cycle.docx',
		import.meta.url,
	);
	const { model, media } = await loadDocx(new Uint8Array(readFileSync(fixture)));
	if (!media) throw new Error('fixture must contain its embedded picture');
	const { bytes } = await exportDocxPdf(model, { media, taggedPdf: false });
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(7);
	const pages = await Promise.all(
		Array.from({ length: pdf.pageCount }, (_, index) => pdf.page(index)),
	);
	expect(
		pages.map((page) => ({
			pictures: page.images.length,
			lines: pageLines(page.index, page.spans).lines.map((line) => line.text.trim()),
		})),
	).toEqual([
		{ pictures: 1, lines: numbered('Intro', 3) },
		{
			pictures: 0,
			lines: [...numbered('Summary', 3), ...numbered('Body', 5), ...numbered('Transition', 2)],
		},
		{ pictures: 1, lines: numbered('First screenshot', 5) },
		{ pictures: 1, lines: ['Second screenshot 1', ...numbered('Steps', 3)] },
		{ pictures: 1, lines: ['Steps 4', 'Steps 5', 'Steps 6', ...numbered('Third screenshot', 2)] },
		{ pictures: 1, lines: numbered('Alternating screenshot', 5) },
		{ pictures: 0, lines: ['Alternating screenshot 6'] },
	]);
	// Word 16 puts the two overflowing images against the bottom of the 187.5 pt page.
	expect(pages[3]?.images[0]?.y).toBeCloseTo(82.5, 0);
	expect(pages[5]?.images[0]?.y).toBeCloseTo(100.5, 0);
});

it('wraps the full exact line box at an in-bounds picture edge (#847)', async () => {
	const picture = anchoredPicture({
		id: 1,
		h: ['column', 0],
		v: ['page', 89.25],
		cx: 100 * 9525,
		cy: 84 * 9525,
		wrap: '<wp:wrapTopAndBottom/>',
	});
	const text = numbered('First screenshot', 5)
		.map((line, index) => '<w:t>' + (index === 0 ? line.slice(1) : line) + '</w:t>')
		.join('<w:br/>');
	const bytes = await picturePackage(
		exactParagraphStart + '<w:r><w:t>F</w:t></w:r>' + picture + '<w:r>' + text + '</w:r></w:p>',
		fixturePage,
	);
	const { model, media } = await loadDocx(bytes);
	if (!media) throw new Error('fixture must contain its embedded picture');
	const result = await exportDocxPdf(model, {
		measurer: { ...measurer, lineHeightOf: () => 16 },
		media,
		taggedPdf: false,
	});
	const pdf = await openPdf(result.bytes);
	expect(pdf.pageCount).toBe(1);
	const page = await pdf.page(0);
	const { lines } = pageLines(page.index, page.spans);
	expect(lines.map((line) => line.text.trim())).toEqual(numbered('First screenshot', 5));
	expect(page.images).toHaveLength(1);
	// Desktop Word moves the fifth line below the picture, 92.25 pt after the fourth.
	expect(Math.abs(lines[4]!.baseline - lines[3]!.baseline)).toBeCloseTo(92.25, 0);
});

it.each([
	{ leadLines: 3, expectedPages: 1 },
	{ leadLines: 5, expectedPages: 2 },
])(
	'keeps preceding text in place with $leadLines lines before a clamped picture',
	async ({ leadLines, expectedPages }) => {
		const picture = anchoredPicture({
			id: 1,
			h: ['column', 0],
			v: ['page', 135.75],
			cx: 100 * 9525,
			cy: 140 * 9525,
			wrap: '<wp:wrapTopAndBottom/>',
		});
		const lead = numbered('Lead', leadLines);
		const leadingText = lead.map((line) => '<w:t>' + line + '</w:t>').join('<w:br/>');
		const { model, media } = await loadDocx(
			await picturePackage(
				exactParagraphStart +
					'<w:r>' +
					leadingText +
					'</w:r></w:p>' +
					exactParagraphStart +
					'<w:r><w:t>S</w:t></w:r>' +
					picture +
					'<w:r><w:t>econd screenshot 1</w:t></w:r></w:p>',
				fixturePage,
			),
		);
		if (!media) throw new Error('fixture must contain its embedded picture');
		const { bytes } = await exportDocxPdf(model, { media, taggedPdf: false });
		const pdf = await openPdf(bytes);
		expect(pdf.pageCount).toBe(expectedPages);
		const first = await pdf.page(0);
		const textOf = (page: typeof first) =>
			pageLines(page.index, page.spans).lines.map((line) => line.text.trim());
		if (expectedPages === 1) {
			expect(textOf(first)).toEqual([...lead, 'Second screenshot 1']);
			expect(first.images[0]?.y).toBeCloseTo(82.5, 0);
		} else {
			expect(textOf(first)).toEqual(lead);
			expect(first.images).toHaveLength(0);
			const second = await pdf.page(1);
			expect(textOf(second)).toEqual(['Second screenshot 1']);
			expect(second.images[0]?.y).toBeCloseTo(82.5, 0);
		}
	},
);
