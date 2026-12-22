import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';

/** The editor keeps a deleted slide in its custom shows and sections, for an undo. */
async function open() {
	const made = await PresentationBuilder.create();
	for (const text of ['One', 'Two', 'Three'])
		made.data.slides.push(made.createSlide('Blank').addText(text).build());
	const bytes = await made.handler.save(made.data.slides);
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes.slice().buffer as ArrayBuffer);
	const customShows = [{ id: '0', name: 'Show', slideRIds: slides.map(({ rId }) => rId) }];
	const sections = [
		{ id: '{6B1E1E9A-0B6C-4B0D-9D3E-0C2A54B7A001}', name: 'All', slideIds: ['256', '257', '258'] },
	];
	const save = async (deck: PptxSlide[]) =>
		references(await handler.save(deck, { customShows, sections }));
	return { handler, slides, save };
}

async function references(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file('ppt/presentation.xml')!.async('string');
	const rels = await zip.file('ppt/_rels/presentation.xml.rels')!.async('string');
	const attributes = (source: string, pattern: RegExp) =>
		[...source.matchAll(pattern)].map(([, value]) => value!);
	const show = /<p:custShow\b[\s\S]*<\/p:custShow>/u.exec(xml)?.[0] ?? '';
	const list = /<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/u.exec(xml)![0];
	return {
		show: attributes(show, /<p:sld\b[^>]*r:id="([^"]+)"/gu),
		section: attributes(xml, /<p14:sldId\b[^>]*id="([^"]+)"/gu),
		slides: attributes(list, /\sid="(\d+)"/gu),
		relationships: attributes(rels, /\bId="([^"]+)"/gu),
	};
}

describe('references to a deleted slide', () => {
	it('stay out of the file on every later save', async () => {
		const { slides, save } = await open();
		const rest = [slides[0]!, slides[2]!];
		for (const round of [1, 2, 3]) {
			const saved = await save(rest);
			expect(saved.show, `save ${round}`).toEqual([slides[0]!.rId, slides[2]!.rId]);
			expect(saved.section, `save ${round}`).toEqual(saved.slides);
			expect(saved.relationships).toEqual(expect.arrayContaining(saved.show));
		}
	});

	it('are dropped from a file that has them already', async () => {
		const { handler, slides } = await open();
		const customShows = [{ id: '0', name: 'Show', slideRIds: slides.map(({ rId }) => rId) }];
		const sections = [
			{
				id: '{6B1E1E9A-0B6C-4B0D-9D3E-0C2A54B7A001}',
				name: 'All',
				slideIds: ['256', '257', '258'],
			},
		];
		const zip = await JSZip.loadAsync(await handler.save(slides, { customShows, sections }));
		const xml = await zip.file('ppt/presentation.xml')!.async('string');
		const broken = xml
			.replace('<p:sldLst>', '<p:sldLst><p:sld r:id="rId999"/>')
			.replace('<p14:sldIdLst>', '<p14:sldIdLst><p14:sldId id="999"/>');
		expect(broken).toMatch(/rId999[\s\S]*"999"/u);
		zip.file('ppt/presentation.xml', broken);
		const reader = new PptxHandler();
		const loaded = await reader.load(await zip.generateAsync({ type: 'arraybuffer' }));
		const saved = await references(await reader.save(loaded.slides));
		expect(saved.show).toEqual(slides.map(({ rId }) => rId));
		expect(saved.section).toEqual(['256', '257', '258']);
	});
});
