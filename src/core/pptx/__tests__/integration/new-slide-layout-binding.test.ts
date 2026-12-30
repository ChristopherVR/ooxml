/**
 * A slide made in this session, given a layout before its first save: the package must bind it to
 * that layout. The `.rels` part does not exist until the save writes it, so a default of
 * `slideLayout1.xml` left there would make PowerPoint resolve every placeholder against the
 * wrong layout.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';
import type { PptxSlide } from '../../core/types';
import { validatePptx } from '../../core/utils/pptx-validator-checks';
import { buildTwoThemesDeck, TWO_THEMES } from '../helpers/two-themes-deck';

const toBuffer = (bytes: Uint8Array): ArrayBuffer =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

const SUBTITLE = `<p:sp><p:nvSpPr><p:cNvPr id="40" name="Subtitle"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>`;

async function deckWithSubtitleLayout(): Promise<ArrayBuffer> {
	const zip = await JSZip.loadAsync(await buildTwoThemesDeck());
	const layout = await zip.file(TWO_THEMES.layout2)!.async('string');
	zip.file(TWO_THEMES.layout2, layout.replace('</p:spTree>', `${SUBTITLE}</p:spTree>`));
	return toBuffer(await zip.generateAsync({ type: 'uint8array' }));
}

const newSlide = (id: string, layoutPath?: string): PptxSlide => ({
	id,
	rId: '',
	slideNumber: 4,
	elements: [],
	isDirty: true,
	...(layoutPath ? { layoutPath } : {}),
});

/** The fourth slide of a deck that had three. */
async function savedSlide(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	return {
		rels: await zip.file('ppt/slides/_rels/slide4.xml.rels')!.async('string'),
		xml: await zip.file('ppt/slides/slide4.xml')!.async('string'),
	};
}

describe('the layout of a slide made in this session', () => {
	it('is the applied one in the saved relationships, with the placeholder type spelled as the schema does', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deckWithSubtitleLayout());
		data.slides.push(newSlide('new-slide'));
		const index = data.slides.length - 1;
		data.slides[index] = await handler.applyLayoutToSlide(index, TWO_THEMES.layout2, data.slides);
		const bytes = await handler.save(data.slides);

		const { rels, xml } = await savedSlide(bytes);
		expect(rels).toContain('slideLayout2.xml');
		expect(rels).not.toContain('slideLayout1.xml');
		expect(xml).toContain('type="subTitle"');
		// Written that way from the start, so the save has no spelling to report as corrected.
		expect(handler.getCompatibilityWarnings().map(({ code }) => code)).not.toContain(
			'PLACEHOLDER_TYPE_CANONICALIZED',
		);
		expect(
			(await validatePptx(toBuffer(bytes))).issues.filter((i) => i.severity === 'error'),
		).toEqual([]);

		const reloaded = await new PptxHandler().load(toBuffer(bytes));
		expect(reloaded.slides[index]!.layoutPath).toBe(TWO_THEMES.layout2);
	});

	it('is the one named by the model when no layout was applied through the handler', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deckWithSubtitleLayout());
		data.slides.push(newSlide('new-slide', TWO_THEMES.layout2));
		const bytes = await handler.save(data.slides);
		expect((await savedSlide(bytes)).rels).toContain('slideLayout2.xml');
	});

	it('is the first of the deck when the model names none', async () => {
		const handler = new PptxHandler();
		const data = await handler.load(await deckWithSubtitleLayout());
		data.slides.push(newSlide('new-slide'));
		const bytes = await handler.save(data.slides);
		expect((await savedSlide(bytes)).rels).toContain('slideLayout1.xml');
	});
});
