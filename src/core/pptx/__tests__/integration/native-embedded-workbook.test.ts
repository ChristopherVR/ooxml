import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { PptxHandler, applyOleSheetCellEdit, getOleSheetGrid } from '../../index';

it('keeps a native embedded Excel workbook editable and rebinds only its preview', async () => {
	// PowerPoint 16.0: Insert Object from a local .xlsx without linking it.
	const fixture = new URL('./fixtures/native-embedded-workbook.pptx', import.meta.url);
	const file = await readFile(fixture);
	const source = await JSZip.loadAsync(file);
	const handler = new PptxHandler();
	const reloader = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(file).buffer);
		const slide = data.slides[0];
		const embedded = slide?.elements.find((item) => item.type === 'ole');
		if (!slide || !embedded || !embedded.previewImagePath) throw new Error('Missing native object');
		expect(embedded.oleProgId).toBe('Excel.Sheet.12');
		expect(embedded.previewImagePath).toMatch(/\.emf$/u);
		const originalGrid = await getOleSheetGrid(embedded);
		expect(originalGrid?.rows[0]?.cells.slice(0, 2).map(({ value }) => value)).toEqual([
			'3141',
			'Keep me',
		]);

		const edited = await applyOleSheetCellEdit(embedded, { row: 0, col: 0, value: '2718' });
		slide.elements = slide.elements.map((item) => (item === embedded ? edited : item));
		slide.isDirty = true;
		const bytes = await handler.save(data.slides);
		const reopened = await reloader.load(new Uint8Array(bytes).buffer);
		const object = reopened.slides[0]?.elements.find((item) => item.type === 'ole');
		if (!object || !object.previewImagePath) throw new Error('Missing saved object or preview');
		expect(object.oleProgId).toBe('Excel.Sheet.12');
		const updatedGrid = await getOleSheetGrid(object);
		expect(updatedGrid?.rows[0]?.cells.slice(0, 2).map(({ value }) => value)).toEqual([
			'2718',
			'Keep me',
		]);

		const saved = await JSZip.loadAsync(bytes);
		expect(object.previewImagePath).toMatch(/\.png$/u);
		expect(saved.file(object.previewImagePath)).not.toBeNull();
		const priorPart = embedded.previewImagePath;
		const originalImage = await source.file(priorPart)?.async('uint8array');
		expect(originalImage?.byteLength).toBeGreaterThan(0);
		// Nothing shows the first preview any more, until the edit is undone.
		expect(saved.file(priorPart)).toBeNull();
		slide.elements = slide.elements.map((item) => (item === edited ? embedded : item));
		slide.isDirty = true;
		const undone = await JSZip.loadAsync(await handler.save(data.slides));
		await expect(undone.file(priorPart)?.async('uint8array')).resolves.toEqual(originalImage);
	} finally {
		reloader.dispose();
		handler.dispose();
	}
});
