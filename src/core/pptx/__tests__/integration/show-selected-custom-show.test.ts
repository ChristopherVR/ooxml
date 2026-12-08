import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';

async function createNamedShowDeck(mode: 'customShow' | 'all') {
	const created = await PresentationBuilder.create();
	for (const text of ['Morning slide', 'Afternoon slide']) {
		created.data.slides.push(created.createSlide('Blank').addText(text).build());
	}
	const firstBytes = await created.handler.save(created.data.slides);
	const zip = await JSZip.loadAsync(firstBytes);
	const presentation = await zip.file('ppt/presentation.xml')!.async('string');
	const relationshipIds = [
		...presentation.matchAll(/<p:sldId\s+id="[^"]+"\s+r:id="([^"]+)"/gu),
	].map((entry) => entry[1]!);
	expect(relationshipIds).toHaveLength(2);
	const nativeShape = await created.handler.save(created.data.slides, {
		customShows: [
			{ id: '0', name: 'Morning', slideRIds: [relationshipIds[0]!] },
			{ id: '1', name: 'Afternoon', slideRIds: [relationshipIds[1]!] },
		],
		presentationProperties: {
			showSlidesMode: mode,
			...(mode === 'customShow' ? { showSlidesCustomShowId: '0' } : {}),
			showWithNarration: false,
		},
	});
	const reader = new PptxHandler();
	const loaded = await reader.load(Uint8Array.from(nativeShape).buffer);
	return { reader, loaded };
}

describe('Set Up Slide Show named collection', () => {
	it.each([
		[{ showSlidesCustomShowId: '1' }, '1'],
		[{ showSlidesMode: 'customShow', showSlidesCustomShowId: '1' }, '1'],
		[{ showSlidesMode: 'customShow' }, '0'],
	] as const)(
		'applies the custom show edit %j without losing the named lists',
		async (edit, id) => {
			const { reader, loaded } = await createNamedShowDeck('customShow');
			expect(loaded.presentationProperties?.showSlidesCustomShowId).toBe('0');
			const saved = await reader.save(loaded.slides, { presentationProperties: edit });
			const reopened = await new PptxHandler().load(Uint8Array.from(saved).buffer);
			expect(reopened.presentationProperties).toMatchObject({
				showSlidesMode: 'customShow',
				showSlidesCustomShowId: id,
				showWithNarration: false,
			});
			expect(reopened.customShows).toEqual(loaded.customShows);
		},
	);

	it('keeps All Slides unless a caller explicitly changes the show mode', async () => {
		const { reader, loaded } = await createNamedShowDeck('all');
		const saved = await reader.save(loaded.slides, {
			presentationProperties: { showSlidesCustomShowId: '1' },
		});
		const reopened = await new PptxHandler().load(Uint8Array.from(saved).buffer);
		expect(reopened.presentationProperties?.showSlidesMode).toBe('all');
		expect(reopened.presentationProperties?.showSlidesCustomShowId).toBeUndefined();
		expect(reopened.customShows).toEqual(loaded.customShows);
	});
});
