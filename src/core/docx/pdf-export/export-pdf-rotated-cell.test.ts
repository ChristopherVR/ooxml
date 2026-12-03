// @vitest-environment node
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf/index';
import { createDocument, twips } from '../index';
import { exportDocxPdf } from './index';

it('draws bottom-to-top text in one line in a nonsplitting row with a minimum height', async () => {
	const model = createDocument();
	model.blocks = [
		{
			id: 'table',
			type: 'table',
			layout: 'fixed',
			grid: [twips(402)],
			widthTwips: twips(402),
			rowProperties: [{ heightTwips: twips(2207), heightRule: 'atLeast', cantSplit: true }],
			rows: [
				[
					{
						textDirection: 'btLr',
						verticalAlign: 'bottom',
						paragraphs: [{ id: 'vertical', type: 'paragraph', runs: [{ text: 'AAA' }] }],
					},
				],
			],
		},
	];
	const { bytes } = await exportDocxPdf(model);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map((span) => span.text)).toEqual(['AAA', ' ']);
	for (const span of page.spans) expect(span.angle).toBeCloseTo(Math.PI / 2);
});
