import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { PptxHandler } from '../index';
import { exportPptxPdf } from './index';

it('writes native point sizes for PowerPoint titles and subtitles parsed in CSS pixels', async () => {
	const deck = new Uint8Array(
		await readFile(
			new URL('../__tests__/fixtures/corpus/smartart-chart-table-mix.pptx', import.meta.url),
		),
	);
	const presentation = await new PptxHandler().load(deck.buffer);
	const { bytes } = await exportPptxPdf(presentation, { slides: [0] });
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text, fontSize }) => [text.trim(), Math.round(fontSize)])).toEqual([
		['SmartArt, Chart & Table', 60],
		['Corpus Deck', 60],
		['Real PowerPoint COM-authored fixture', 24],
	]);
});
