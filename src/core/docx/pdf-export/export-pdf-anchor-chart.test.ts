import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { loadDocx } from '../index';
import { createFakeMeasurer } from '../layout';
import { exportDocxPdf } from './index';

const FORMAT = {
	'Box A': [122.5, 100.5],
	'Side B': [23.8, 125.7],
};

const cases = [
	{
		file: 'issue-809-text-box-column',
		word: {
			...FORMAT,
			'Box C': [122.2, 200.5],
			'Side C': [33.6, 213],
			'Box D': [122.2, 286.5],
			'Side D': [29.2, 283.7],
			'After chart': [56.7, 331.2],
		},
	},
	{
		file: 'issue-809-text-box-anchor-in-gap',
		word: {
			...FORMAT,
			'Box C': [122.2, 137.3],
			'Side C': [33.6, 149.8],
			'Box D': [122.2, 248.6],
			'Side D': [29.2, 245.7],
			'After chart': [56.7, 293.2],
		},
	},
];

it.each(cases)(
	'places chart text and the trailing paragraph as Word does ($file)',
	async ({ file, word }) => {
		const { model } = await loadDocx(
			await readFile(
				new URL(`../layout/fixtures/word-layout-reports/${file}.docx`, import.meta.url),
			),
		);
		const { bytes, report } = await exportDocxPdf(model, { measurer: createFakeMeasurer() });
		expect(report.pages).toBe(1);
		const page = await (await openPdf(bytes)).page(0);
		// The native Word 16.0.20625 PDF supplies each label's origin in points.
		// The exporter can divide "After chart" into separate glyph runs, but not separate lines.
		const labels = new Map<number, { x: number; text: string }>();
		for (const span of page.spans) {
			const y = Math.round(span.y * 10) / 10;
			const existing = labels.get(y);
			if (existing) existing.text += span.text;
			else labels.set(y, { x: span.x, text: span.text });
		}
		for (const [text, [expectedX, expectedY]] of Object.entries(word)) {
			const match = [...labels].find(([, line]) => line.text.trim() === text);
			expect(match, text).toBeDefined();
			const [y, { x }] = match!;
			expect(Math.abs(x - expectedX!), text + ' x').toBeLessThan(0.55);
			expect(Math.abs(y - expectedY!), text + ' y').toBeLessThan(0.55);
		}
	},
);
