import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';
import { cloneSlide } from '../../core/utils/clone-utils';
import { shareModel } from '../../core/utils/shared-model';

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
	return { made, handler, slides, save };
}

async function texts(bytes: Uint8Array): Promise<string[]> {
	const { slides } = await new PptxHandler().load(bytes.slice().buffer as ArrayBuffer);
	return slides.map(({ elements }) =>
		elements.map((element) => ('text' in element ? (element.text ?? '') : '')).join(''),
	);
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
		targets: attributes(rels, /\bTarget="(slides\/[^"]+)"/gu),
		texts: await texts(bytes),
		slideRIds: attributes(list, /r:id="([^"]+)"/gu),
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

	it('come back when the deletion is undone after a save', async () => {
		const { slides, save } = await open();
		const before = await save(slides);
		const deleted = { ...slides[2]! };
		await save(slides.slice(0, 2));
		await save(slides.slice(0, 2));
		const undone = await save([...slides.slice(0, 2), deleted]);
		expect(undone.show).toEqual(before.show);
		expect(undone.slides).toEqual(before.slides);
		expect(undone.section).toEqual(before.section);
	});

	it('never name a slide that was added after the deletion', async () => {
		const { made, slides, save } = await open();
		const deleted = { ...slides[2]! };
		await save(slides.slice(0, 2));
		const added = { ...made.createSlide('Blank').addText('New').build(), id: 'new-slide', rId: '' };
		const after = await save([...slides.slice(0, 2), added]);
		expect(after.show).toEqual(slides.slice(0, 2).map(({ rId }) => rId));
		expect(after.section).toEqual(['256', '257']);
		const undone = await save([...slides.slice(0, 2), added, deleted]);
		expect(undone.show).toEqual(slides.map(({ rId }) => rId));
		expect(new Set(undone.slides).size).toBe(4);
		expect(new Set(undone.slideRIds).size).toBe(4);
		// The new slide did not take the part of the deleted one.
		expect(new Set(undone.targets).size).toBe(4);
		expect(undone.texts).toEqual(['One', 'Two', 'New', 'Three']);
	});

	it('never writes two slides to one part', async () => {
		const { slides, save } = await open();
		const twin = { ...slides[1]! };
		const saved = await save([...slides, twin, slides[0]!]);
		expect(new Set(saved.targets).size).toBe(5);
		expect(new Set(saved.slideRIds).size).toBe(5);
		expect(saved.texts).toEqual(['One', 'Two', 'Three', 'Two', 'One']);
	});

	it('keeps both slides when a shared deck brings one back', async () => {
		const { made, handler, slides } = await open();
		const save = async (deck: PptxSlide[]) =>
			references(await handler.save(deck.map((slide) => shareModel(cloneSlide(slide)))));
		await save(slides);
		await save(slides.slice(0, 2));
		const added = { ...made.createSlide('Blank').addText('New').build(), id: 'room', rId: '' };
		await save([...slides.slice(0, 2), added]);
		const undone = await save([...slides, added]);
		expect(new Set(undone.targets).size).toBe(4);
		expect(undone.texts).toEqual(['One', 'Two', 'Three', 'New']);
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
