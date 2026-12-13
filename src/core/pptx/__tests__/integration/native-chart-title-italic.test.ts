import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PptxHandler, type PptxData } from '../../index';

function chart(data: PptxData) {
	const element = data.slides[0]?.elements.find((el) => el.name === 'Native comparison chart');
	if (element?.type !== 'chart') throw new Error('Expected the native comparison chart');
	const info = element.chartData;
	if (!info?.style) throw new Error('Expected the native chart style');
	return { info, style: info.style };
}

it('toggles whole-title italics without changing the native chart title text or other font attributes', async () => {
	const file = await readFile(
		new URL('./fixtures/native-chart-title-italic.pptx', import.meta.url),
	);
	let bytes = new Uint8Array(file).buffer;
	for (const [step, current] of [true, false, true].entries()) {
		const handler = new PptxHandler();
		try {
			const data = await handler.load(bytes);
			const { info, style } = chart(data);
			expect(style.titleFontItalic).toBe(current);
			expect(info.titleRuns).toEqual([
				expect.objectContaining({
					text: 'Quarterly delivery',
					italic: current,
					bold: true,
					fontSize: 19,
				}),
			]);
			if (step === 2) break;
			style.titleFontItalic = !current;
			bytes = await handler.save(data.slides);
		} finally {
			handler.dispose();
		}
	}
});
