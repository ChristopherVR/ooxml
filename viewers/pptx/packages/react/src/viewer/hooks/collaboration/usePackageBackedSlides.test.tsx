// @vitest-environment happy-dom
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';

import { usePackageBackedSlides } from './usePackageBackedSlides';

const path = 'ppt/media/source.png';
const currentUrl = 'data:image/png;base64,Ag==';

it('draws package pictures without changing room slides, ignoring loads from the previous package', async () => {
	const slides = [
		{
			id: 'slide',
			backgroundImagePath: path,
			elements: [{ id: 'picture', type: 'picture', imagePath: path }],
		},
	] as PptxSlide[];
	let finishPrevious!: (url: string) => void;
	const previous = {
		getImageData: vi.fn(
			() =>
				new Promise<string>((done) => {
					finishPrevious = done;
				}),
		),
	};
	const current = { getImageData: vi.fn(async () => currentUrl) };
	const host = document.createElement('div');
	const root = createRoot(host);
	function Surface({ handler }: { handler: typeof current }) {
		const [slide] = usePackageBackedSlides(slides, handler);
		const picture = slide.elements[0];
		return (
			<div data-background={slide.backgroundImage}>
				<img alt='' src={picture.type === 'picture' ? picture.imageData : undefined} />
			</div>
		);
	}
	try {
		await act(async () => root.render(<Surface handler={previous} />));
		await act(async () => root.render(<Surface handler={current} />));
		expect(current.getImageData.mock.calls).toEqual([[path]]);
		expect(host.firstElementChild?.getAttribute('data-background')).toBe(currentUrl);
		expect(host.querySelector('img')?.getAttribute('src')).toBe(currentUrl);
		await act(async () => finishPrevious('data:image/png;base64,AQ=='));
		expect(host.querySelector('img')?.getAttribute('src')).toBe(currentUrl);
		expect(slides[0].backgroundImage).toBeUndefined();
		expect(slides[0].elements[0]).not.toHaveProperty('imageData');
	} finally {
		act(() => root.unmount());
	}
});
