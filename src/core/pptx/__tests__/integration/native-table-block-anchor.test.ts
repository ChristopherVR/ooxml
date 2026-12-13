import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PptxHandler, type PptxData } from '../../index';

function loadedCells(data: PptxData) {
	const table = data.slides[0]?.elements.find((el) => el.name === 'Native table comparison');
	if (table?.type !== 'table') throw new Error('Expected the native table');
	const left = table.tableData.rows[0]?.cells[0];
	const right = table.tableData.rows[0]?.cells[1];
	if (!left || !right) throw new Error('Expected two native comparison cells');
	return [left, right] as const;
}

it('swaps horizontal text-block anchors without changing native cell text or vertical alignment', async () => {
	const file = await readFile(
		new URL('./fixtures/native-table-block-anchor.pptx', import.meta.url),
	);
	const writer = new PptxHandler();
	const reader = new PptxHandler();
	try {
		const data = await writer.load(new Uint8Array(file).buffer);
		const [left, right] = loadedCells(data);
		expect(left.style?.anchorCtr).toBe(true);
		expect(right.style?.anchorCtr).toBeUndefined();
		left.style = { ...left.style, anchorCtr: false };
		right.style = { ...right.style, anchorCtr: true };
		const updated = loadedCells(await reader.load(await writer.save(data.slides)));
		expect(updated.map((cell) => [cell.text, cell.style?.anchorCtr, cell.style?.vAlign])).toEqual([
			['Centered block', false, 'middle'],
			['Ordinary block', true, 'middle'],
		]);
	} finally {
		writer.dispose();
		reader.dispose();
	}
});
