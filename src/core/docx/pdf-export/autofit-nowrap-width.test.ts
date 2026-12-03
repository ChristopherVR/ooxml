import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout/index';
import { exportDocxPdf } from './index';

it.each([
	['nowrap-fixed-width-cell-shrunk', 100, 211.25],
	['wrap-fixed-width-cell-control', 88.8, 200],
] as const)(
	'reserves the measured AutoFit cell widths for %s (#654)',
	async (name, secondWidth, tableWidth) => {
		const bytes = await readFile(
			new URL(`./__fixtures__/word-issues/${name}.docx`, import.meta.url),
		);
		const { model } = await loadDocx(bytes);
		// The first cell is a string of Calibri digits. A digit advances 1038/2048 em.
		const measurer = createFakeMeasurer({ charWidthFactor: 1038 / 2048 });
		const pdf = await openPdf((await exportDocxPdf(model, { measurer })).bytes);
		const page = await pdf.page(0);
		const edges = page.rules
			.filter((rule) => rule.y1 - rule.y0 > 10 && rule.x1 - rule.x0 < 2)
			.map((rule) => (rule.x0 + rule.x1) / 2)
			.sort((a, b) => a - b);
		const [left, middle, right] = edges;
		if (edges.length !== 3 || left === undefined || middle === undefined || right === undefined)
			throw new Error('Expected the three vertical table borders in the PDF');
		expect(Math.abs(right - middle - secondWidth)).toBeLessThan(0.2);
		expect(Math.abs(right - left - tableWidth)).toBeLessThan(0.2);
		expect((left + right) / 2).toBeCloseTo(page.width / 2, 1);
	},
);
