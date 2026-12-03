// @vitest-environment node
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf/index';
import { createDocument, signedTwips } from '../index';
import { exportDocxPdf } from './index';

it('keeps consecutive spaces within a line across DOCX run boundaries', async () => {
	const model = createDocument();
	model.blocks = [
		{
			id: 'spaces',
			type: 'paragraph',
			runs: [{ text: 'TEST ' }, { text: '   ' }, { text: '   T' }],
		},
	];
	const { bytes } = await exportDocxPdf(model);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map((span) => span.text).join('')).toBe('TEST       T ');
});

it('copies a leaderless tab as separation between two values on the same line', async () => {
	const model = createDocument();
	model.blocks = [
		{
			id: 'tab',
			type: 'paragraph',
			tabStops: [{ posTwips: signedTwips(1440), align: 'left' }],
			runs: [{ text: 'Heading\t12' }],
		},
	];
	const { bytes } = await exportDocxPdf(model);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map((span) => span.text).join('')).toBe('Heading 12 ');
});

it('keeps spaces around a dot leader in extracted text', async () => {
	const model = createDocument();
	model.blocks = [
		{
			id: 'leader',
			type: 'paragraph',
			tabStops: [{ posTwips: signedTwips(2200), align: 'right', leader: 'dot' }],
			runs: [{ text: 'Subch\t12', fontFamily: 'Times New Roman' }],
		},
	];
	const { bytes } = await exportDocxPdf(model);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map((span) => span.text).join('')).toMatch(/^Subch +\.{4,} +12 $/u);
});
