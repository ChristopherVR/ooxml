import type { PptxSlide } from 'ooxml-core/pptx';
import { expect, it, vi } from 'vitest';

import { createPackageSlideDisplay } from './collaboration-package-display';

it('only notifies for the current snapshot, and keeps paint copies out of the model', async () => {
	const path = 'ppt/media/background.png';
	const slides = (id: string, backgroundImagePath: string): PptxSlide[] => [
		{ id, rId: id, slideNumber: 1, elements: [], backgroundImagePath },
	];
	const first = slides('old', 'ppt/media/old.png');
	const current = slides('kept', path);
	let finishOld: (url: string) => void = () => {};
	const pending = new Promise<string>((resolve) => {
		finishOld = resolve;
	});
	const handler = {
		getImageData: vi.fn((name: string) =>
			name === path ? Promise.resolve('blob:current') : pending,
		),
	};
	const display = createPackageSlideDisplay(handler);
	const repaint = vi.fn();
	const stopFirst = display.watch(first, repaint);
	stopFirst();
	const stopCurrent = display.watch(current, repaint);
	try {
		await vi.waitFor(() => expect(repaint).toHaveBeenCalledOnce());
		finishOld('blob:old');
		await new Promise<void>((resolve) => setTimeout(resolve, 0));
		expect(repaint).toHaveBeenCalledOnce();
		expect(display.read(current)[0]?.backgroundImage).toBe('blob:current');
		expect(display.project(current)[0]?.backgroundImage).toBe('blob:current');
		expect(current[0]?.backgroundImage).toBeUndefined();
	} finally {
		stopCurrent();
	}
});
