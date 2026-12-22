import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import type { ExportDeckSvgResult, ExportSlideSvgResult } from '../tools/export-tools';
import { pptxTools } from '../catalogue';

const read = (name: string) =>
	new Uint8Array(readFileSync(new URL(`../../__tests__/fixtures/${name}`, import.meta.url)));

async function call<T>(name: string, bytes: Uint8Array, params: object): Promise<T> {
	const tool = pptxTools.find((candidate) => candidate.name === name);
	if (tool?.kind !== 'read') throw new Error(`${name} is not a read tool`);
	return (await tool.run(bytes, params)) as T;
}

it('export_to_svg draws with the deck and says which slides it exported', async () => {
	const { svgStrings, slideIndices, slideCount, warnings } = await call<ExportDeckSvgResult>(
		'export_to_svg',
		read('corpus/smartart-chart-table-mix.pptx'),
		{ slideIndices: [5] },
	);
	expect([slideCount, slideIndices, warnings]).toEqual([1, [5], []]);
	// The table style's header fill.
	expect(svgStrings[0]).toContain('#156082');
});

it('export_slide_svg embeds pictures only when asked, and names the ones it left out', async () => {
	const deck = read('e2e/image-alpha-effects.pptx');
	const plain = await call<ExportSlideSvgResult & Pick<ExportDeckSvgResult, 'warnings'>>(
		'export_slide_svg',
		deck,
		{ slideIndex: 0 },
	);
	expect(plain.svg).not.toContain('<image');
	expect(plain.warnings).toContainEqual({
		message: 'A placeholder stands in for an object (picture).',
		kind: 'missing',
		slides: [1],
	});
	const full = await call<ExportSlideSvgResult>('export_slide_svg', deck, {
		slideIndex: 0,
		includePictures: true,
	});
	expect(full.svg).toMatch(/<image[^>]* href="data:image\//u);
	await expect(call('export_slide_svg', deck, { slideIndex: 99 })).rejects.toThrow(/slide/iu);
});
