/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec */
import { writeFile } from 'node:fs/promises';

import { expect, test } from '@playwright/test';
import { PptxHandler } from 'pptx-viewer-core';

import { savePptxViaBackstage } from './save-pptx';
import { elementWithText, loadDeck, selectElement, slideElements } from './support/deck';
import { downloadBytes } from './support/exports';
import { pressShortcut } from './support/keyboard';
import { validatePptxIntegrity } from './support/pptx-integrity';
import { readZipPartText } from './support/pptx-xml';

/** A duplicate shares the markup of its original until it is saved: each must be written as itself. */
test('an object of a file and its duplicate are saved as two objects', async ({ page }, info) => {
	const { handler, data, createSlide } = await PptxHandler.createBlank();
	data.slides.push(
		createSlide('Blank')
			.addText('Original', { x: 100, y: 100, width: 300, height: 80 })
			.addText('Neighbour', { x: 500, y: 400, width: 300, height: 80 })
			.build(),
	);
	const sourcePath = info.outputPath('source.pptx');
	await writeFile(sourcePath, await handler.save(data.slides));
	await loadDeck(page, sourcePath);
	await expect(slideElements(page)).toHaveCount(2);

	await selectElement(page, elementWithText(page, 'Original'));
	await pressShortcut(page, 'ControlOrMeta+d');
	await expect(slideElements(page)).toHaveCount(3);
	// The duplicate is selected: it moves away from its original.
	for (let step = 0; step < 5; step++) await pressShortcut(page, 'ArrowDown');

	for (const pass of ['first', 'second']) {
		const bytes = await downloadBytes(await savePptxViaBackstage(page));
		await writeFile(info.outputPath(`${pass}.pptx`), bytes);
		expect(await validatePptxIntegrity(bytes)).toEqual([]);
		const loaded = await new PptxHandler().load(
			bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer,
		);
		const elements = loaded.slides[0]!.elements;
		const texts = elements.map((element) => ('text' in element ? element.text : undefined));
		expect(texts, `${pass} save`).toEqual(['Original', 'Neighbour', 'Original']);
		const places = elements.map(({ x, y }) => `${Math.round(x)},${Math.round(y)}`);
		expect(new Set(places).size, `${pass} save: ${places.join(' ')}`).toBe(3);
		expect(places[0]).toBe('100,100');
		const xml = await readZipPartText(bytes, 'ppt/slides/slide1.xml');
		const ids = [...xml.matchAll(/<p:cNvPr[^>]* id="(\d+)"/gu)].map((match) => match[1]);
		expect(new Set(ids).size, `${pass} save: object ids ${ids.join(' ')}`).toBe(ids.length);
	}
});
