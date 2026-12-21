/** An object's own Grayscale or Black and White setting survives an edit of that object. */
import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { PptxHandler } from '../../index';
import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';

const buffer = (bytes: Uint8Array) =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
const SLIDE = 'ppt/slides/slide1.xml';

it('keeps bwMode on a shape that was moved and recoloured', async () => {
	const { handler, data, createSlide } = await PresentationBuilder.create({ initialSlideCount: 0 });
	data.slides.push(
		createSlide('Blank')
			.addShape('rect', { fill: { type: 'solid', color: '#FF0000' } })
			.build(),
	);
	const zip = await JSZip.loadAsync(await handler.save(data.slides));
	const xml = await zip.file(SLIDE)!.async('string');
	expect(xml).toContain('<p:spPr>');
	zip.file(SLIDE, xml.replaceAll('<p:spPr>', '<p:spPr bwMode="ltGray">'));
	const again = new PptxHandler();
	const loaded = await again.load(buffer(await zip.generateAsync({ type: 'uint8array' })));
	const slide = loaded.slides[0]!;
	slide.elements = slide.elements.map((element) =>
		element.type === 'shape'
			? {
					...element,
					x: element.x + 40,
					shapeStyle: { ...element.shapeStyle, fillColor: '#00B050' },
				}
			: element,
	);
	slide.isDirty = true;
	const saved = await JSZip.loadAsync(await again.save(loaded.slides));
	const out = await saved.file(SLIDE)!.async('string');
	expect(out).toContain('00B050');
	expect(out).toContain('bwMode="ltGray"');
});
