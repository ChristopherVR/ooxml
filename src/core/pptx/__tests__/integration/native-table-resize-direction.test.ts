import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PptxHandler, type PptxSlide } from '../../index';

function table(slide: PptxSlide | undefined) {
	const element = slide?.elements.find((item) => item.name === 'Native direction control');
	if (element?.type !== 'table') throw new Error('Expected a native comparison table');
	return element.tableData;
}

it('retains native right-to-left logical columns and merged cells after a column width edit', async () => {
	const file = await readFile(
		new URL('./fixtures/native-table-resize-direction.pptx', import.meta.url),
	);
	const writer = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const data = await writer.load(new Uint8Array(file).buffer);
		const rtl = table(data.slides[0]);
		expect(rtl.rtl).toBe(true);
		expect(rtl.columnWidths[0]).toBeCloseTo(135 / 550);
		rtl.columnWidths = [95 / 550, 220 / 550, 235 / 550];
		const updated = await reader.load(await writer.save(data.slides));
		const edited = table(updated.slides[0]);
		const leftToRight = table(updated.slides[1]);
		expect(edited.rtl).toBe(true);
		expect(edited.columnWidths[0]).toBeCloseTo(95 / 550);
		expect(edited.columnWidths[1]).toBeCloseTo(220 / 550);
		expect(edited.columnWidths[2]).toBeCloseTo(235 / 550);
		expect(edited.rows[0]?.cells[0]).toMatchObject({ text: 'Logical A', rowSpan: 2 });
		expect(edited.rows[1]?.cells[0]?.vMerge).toBe(true);
		expect(leftToRight.rtl).toBeUndefined();
		expect(leftToRight.columnWidths[0]).toBeCloseTo(135 / 550);
	} finally {
		writer.dispose();
		reader.dispose();
	}
});
