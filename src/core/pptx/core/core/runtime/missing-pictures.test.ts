import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { PptxHandler } from '../../PptxHandler';
import type { PptxSlide } from '../../types';
import { PresentationBuilder } from '../../builders/sdk/PresentationBuilder';
import { SAVE_PICTURE_MISSING } from './missing-pictures';

const PIXEL =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRz0AAAAASUVORK5CYII=';
const PART = 'ppt/media/not-here.jpg';

/** A loaded one-picture deck whose picture names a part the package does not hold. */
async function deckMissingItsPicture(imageData: string | undefined) {
	const builder = await PresentationBuilder.create();
	const slide = builder
		.createSlide('Blank')
		.addImage(PIXEL, { x: 10, y: 10, width: 100, height: 100 })
		.addText('Kept', { x: 10, y: 200, width: 200, height: 40 });
	const bytes = await builder.handler.save([slide.build()]);
	const handler = new PptxHandler();
	const data = await handler.load(bytes.slice().buffer);
	const picture = data.slides[0]!.elements.find(
		(element) => element.type === 'picture' || element.type === 'image',
	)!;
	// As a slide from the room arrives: it names the part of another viewer's slide.
	Object.assign(picture, {
		imagePath: PART,
		imageData,
		relationshipSourcePath: 'ppt/slides/slide9.xml',
	});
	return { handler, slides: data.slides, picture };
}

async function reopen(bytes: Uint8Array) {
	const zip = await JSZip.loadAsync(bytes);
	const data = await new PptxHandler().load(bytes.slice().buffer);
	return { zip, slide: data.slides[0] as PptxSlide };
}

describe('saving while a picture of a shared session has not arrived', () => {
	it.each([
		['the save is of a shared session', undefined, true],
		['the picture is still a room token', `ooxml-media:${'a'.repeat(32)}`, false],
	])('keeps the rest and names the picture when %s', async (_, imageData, sharedSession) => {
		const { handler, slides, picture } = await deckMissingItsPicture(imageData);
		const bytes = await handler.save(slides, { sharedSession });
		const { zip, slide } = await reopen(bytes);
		expect(slide.elements).toHaveLength(2);
		expect(zip.file(PART)).not.toBeNull();
		expect(await zip.file('[Content_Types].xml')!.async('string')).toMatch(/Extension="jpg"/u);
		const warning = handler
			.getCompatibilityWarnings()
			.find((entry) => entry.code === SAVE_PICTURE_MISSING);
		expect(warning).toMatchObject({ elementId: picture.id, place: { slide: 1 } });
		expect(warning!.message).toContain(PART);
		// The stand-in is not kept: the next save says the same again, not nothing.
		handler.markCompatibilityWarningsRead(handler.getCompatibilityWarnings());
		const again = await handler.save(slides, { sharedSession });
		expect((await reopen(again)).slide.elements).toHaveLength(2);
		expect(handler.getCompatibilityWarnings().map((entry) => entry.code)).toContain(
			SAVE_PICTURE_MISSING,
		);
		handler.dispose();
	});

	it('writes the picture once its bytes have arrived, without a warning', async () => {
		const { handler, slides } = await deckMissingItsPicture(undefined);
		await handler.save(slides, { sharedSession: true });
		handler.markCompatibilityWarningsRead(handler.getCompatibilityWarnings());
		// The save may have replaced the element objects, so the arrival is put on the current one.
		const picture = slides[0]!.elements.find((element) => 'imagePath' in element)!;
		Object.assign(picture, { imageData: PIXEL });
		const { zip, slide } = await reopen(await handler.save(slides, { sharedSession: true }));
		expect(slide.elements).toHaveLength(2);
		const media = await Promise.all(zip.file(/^ppt\/media\//u).map((file) => file.async('base64')));
		expect(media).toContain(PIXEL.slice(PIXEL.indexOf(',') + 1));
		expect(handler.getCompatibilityWarnings().map((entry) => entry.code)).not.toContain(
			SAVE_PICTURE_MISSING,
		);
		handler.dispose();
	});

	it('does not write a blank over the shared file', async () => {
		const { handler, slides } = await deckMissingItsPicture(undefined);
		await expect(
			handler.save(slides, { sharedSession: true, replacesSharedFile: true }),
		).rejects.toThrow(`missing local image part '${PART}'`);
		handler.dispose();
	});

	it('still refuses a missing part outside a shared session', async () => {
		const { handler, slides } = await deckMissingItsPicture(undefined);
		await expect(handler.save(slides)).rejects.toThrow(`missing local image part '${PART}'`);
		handler.dispose();
	});
});
