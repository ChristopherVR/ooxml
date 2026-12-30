/**
 * Slides on one layout inherit the same artwork. Each must hold its own copy in the model: tools
 * such as the MCP `updateElement` write to an element in place, and a shared object changed every
 * other slide with it.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';
import { buildTwoThemesDeck, TWO_THEMES } from '../helpers/two-themes-deck';

const toBuffer = (bytes: Uint8Array): ArrayBuffer =>
	bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;

const inherited = (slide: PptxSlide): PptxElement =>
	slide.elements.find((el) => el.id.startsWith('master-') || el.id.startsWith('layout-'))!;

async function parts(bytes: Uint8Array): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(bytes);
	const names = Object.keys(zip.files).filter((n) =>
		/^ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/u.test(n),
	);
	return new Map(
		await Promise.all(names.map(async (n) => [n, await zip.file(n)!.async('string')] as const)),
	);
}

describe('inherited artwork', () => {
	it('is a separate object on each slide of a layout', async () => {
		const handler = new PptxHandler();
		const { slides } = await handler.load(toBuffer(await buildTwoThemesDeck()));
		const [first, second] = [inherited(slides[0]!), inherited(slides[1]!)];
		expect(first.id).toBe(second.id);
		expect(first).not.toBe(second);

		const x = second.x;
		first.x += 50;
		(first as { shapeStyle?: { fillColor?: string } }).shapeStyle!.fillColor = '#123456';
		expect(second.x).toBe(x);
		expect((second as { shapeStyle?: { fillColor?: string } }).shapeStyle!.fillColor).not.toBe(
			'#123456',
		);
	});

	it('edited in place on one slide is saved once, in the part it comes from', async () => {
		const handler = new PptxHandler();
		const { slides } = await handler.load(toBuffer(await buildTwoThemesDeck()));
		const before = await parts(await handler.save(slides));
		inherited(slides[0]!).x += 50;
		const after = await parts(await handler.save(slides));
		const changed = [...after].filter(([name, xml]) => before.get(name) !== xml).map(([n]) => n);
		expect(changed).toContain(TWO_THEMES.master1);
		expect(changed).not.toContain('ppt/slides/slide2.xml');

		// The untouched copy of the other slide does not write the old position back.
		const again = await parts(await handler.save(slides));
		expect(again.get(TWO_THEMES.master1)).toBe(after.get(TWO_THEMES.master1));
	});

	it('edited through the template lookup and put on the slide is saved in its part', async () => {
		const handler = new PptxHandler();
		const { slides } = await handler.load(toBuffer(await buildTwoThemesDeck()));
		const slide = slides[0]!;
		const template = await handler.getTemplateElementsForSlide(slide.id);
		const artwork = template.find((el) => el.id === inherited(slide).id)!;
		const x = artwork.x + 50;
		artwork.x = x;
		slide.elements = [...slide.elements, artwork];

		const reopened = await new PptxHandler().load(toBuffer(await handler.save(slides)));
		expect(inherited(reopened.slides[0]!).x).toBeCloseTo(x, 0);
		expect(inherited(reopened.slides[1]!).x).toBeCloseTo(x, 0);
	});
});
