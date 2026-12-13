import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PptxHandler, type PptxData } from '../../index';

function columnStyle(data: PptxData) {
	const element = data.slides[0]?.elements.find((el) => el.name === 'Local zero gap');
	if ((element?.type !== 'text' && element?.type !== 'shape') || !element.textStyle)
		throw new Error('Expected the native text placeholder');
	return element.textStyle;
}

it('keeps an explicit zero-width text column gap separate from the native layout gap', async () => {
	const url = new URL('./fixtures/native-text-column-override.pptx', import.meta.url);
	const file = await readFile(url);
	let bytes = new Uint8Array(file).buffer;
	for (const [step, expected] of [0, 20, 0].entries()) {
		const handler = new PptxHandler();
		try {
			const data = await handler.load(bytes);
			const style = columnStyle(data);
			expect(style.columnCount).toBe(2);
			expect(style.columnSpacing).toBe(expected);
			if (step === 2) break;
			style.columnSpacing = expected === 0 ? 20 : 0;
			bytes = await handler.save(data.slides);
		} finally {
			handler.dispose();
		}
	}
});
