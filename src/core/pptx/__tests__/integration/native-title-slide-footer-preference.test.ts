import { readFile } from 'node:fs/promises';

import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { PptxHandler } from '../../index';

it('opens and edits the native title-slide footer preference without changing the other footer settings', async () => {
	const url = new URL('./fixtures/native-title-slide-footer-preference.pptx', import.meta.url);
	const file = new Uint8Array(await readFile(url)).buffer;
	const writer = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const original = await writer.load(file);
		expect(original.headerFooter?.showOnTitleSlide).toBe(false);
		expect(original.headerFooter?.footerText).toBe('NATIVE FOOTER CONTROL');
		expect(original.slides).toHaveLength(3);

		const unchanged = await writer.save(original.slides);
		expect((await reader.load(unchanged)).headerFooter?.showOnTitleSlide).toBe(false);

		const shown = await writer.save(original.slides, { headerFooter: { showOnTitleSlide: true } });
		const shownPackage = await JSZip.loadAsync(shown);
		const presentation = await shownPackage.file('ppt/presentation.xml')?.async('string');
		expect(presentation).toBeDefined();
		expect(presentation).not.toContain('showSpecialPlsOnTitleSld=');
		expect(presentation).not.toContain('<p:hf');
		const reloaded = await reader.load(shown);
		expect(reloaded.headerFooter?.showOnTitleSlide ?? true).toBe(true);
		expect(reloaded.headerFooter?.footerText).toBe('NATIVE FOOTER CONTROL');
		expect(reloaded.slides.map((slide) => slide.id)).toStrictEqual(
			original.slides.map((slide) => slide.id),
		);

		const hidden = await reader.save(reloaded.slides, {
			headerFooter: { showOnTitleSlide: false },
		});
		expect((await writer.load(hidden)).headerFooter?.showOnTitleSlide).toBe(false);
	} finally {
		writer.dispose();
		reader.dispose();
	}
});
