import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { PptxHandler } from '../../index';

it('round-trips native zero-duration Fade independently from automatic advance', async () => {
	const url = new URL('./fixtures/native-zero-fade.pptx', import.meta.url);
	const file = await readFile(url);
	let bytes = new Uint8Array(file).buffer;
	for (const [step, expected] of [0, 250, 0].entries()) {
		const handler = new PptxHandler();
		try {
			const data = await handler.load(bytes);
			const transition = data.slides[0]?.transition;
			if (!transition) throw new Error('Expected the native Fade transition');
			expect(transition).toMatchObject({
				type: 'fade',
				durationMs: expected,
				advanceAfterMs: 1250,
				thruBlk: true,
			});
			expect(data.slides[1]?.transition?.durationMs).toBe(10);
			if (step === 2) break;
			transition.durationMs = expected === 0 ? 250 : 0;
			bytes = await handler.save(data.slides);
		} finally {
			handler.dispose();
		}
	}
});
