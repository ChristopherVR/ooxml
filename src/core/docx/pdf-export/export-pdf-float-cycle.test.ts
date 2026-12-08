import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import type { TextMeasurer } from '../layout/index';
import { pageLines } from '../pdf-import/lines';
import { exportDocxPdf } from './index';

const measurer: TextMeasurer = {
	widthOf: (text) => text.length * 10,
	lineHeightOf: () => 20,
};

const numbered = (label: string, count: number) =>
	Array.from({ length: count }, (_, index) => label + ' ' + (index + 1));

it('keeps text and pictures on the right pages after a late wrap cycle (#847)', async () => {
	const fixture = new URL(
		'../layout/fixtures/word-layout-reports/issue-847-float-wrap-cycle.docx',
		import.meta.url,
	);
	const { model, media } = await loadDocx(new Uint8Array(readFileSync(fixture)));
	if (!media) throw new Error('fixture must contain its embedded picture');
	const { bytes } = await exportDocxPdf(model, { measurer, media, taggedPdf: false });
	const pdf = await openPdf(bytes);
	expect(pdf.pageCount).toBe(6);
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
		{ pictures: 1, lines: [...numbered('Second screenshot', 1), ...numbered('Steps', 6)] },
		{ pictures: 1, lines: numbered('Third screenshot', 2) },
		{ pictures: 1, lines: numbered('Alternating screenshot', 6) },
	]);
});
