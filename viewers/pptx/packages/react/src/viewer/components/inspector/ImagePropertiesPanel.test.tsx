// @vitest-environment happy-dom
import type { PptxImageLikeElement } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';

import { ImagePropertiesPanel } from './ImagePropertiesPanel';
import { LiveEditProvider } from './LiveEditContext';

function pick(input: HTMLInputElement, type: 'input' | 'change', hex: string): void {
	Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, hex);
	input.dispatchEvent(new Event(type, { bubbles: true }));
}

it('previews the shades of a picture effect colour and commits the drag once', async () => {
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
	const container = document.createElement('div');
	document.body.append(container);
	const root = createRoot(container);
	const element = {
		id: 'picture',
		type: 'image',
		x: 0,
		y: 0,
		width: 10,
		height: 10,
		imageEffects: { colorWash: { color: '#0066cc', opacity: 40 } },
	} as PptxImageLikeElement;
	const onUpdateElement = vi.fn();
	const previewElement = vi.fn();
	await act(async () => {
		root.render(
			<LiveEditProvider value={{ element, previewElement, elementById: () => element }}>
				<ImagePropertiesPanel selectedElement={element} canEdit onUpdateElement={onUpdateElement} />
			</LiveEditProvider>,
		);
	});
	const input = [...container.querySelectorAll<HTMLInputElement>('input[type="color"]')].find(
		(candidate) => candidate.value === '#0066cc',
	)!;
	await act(async () => pick(input, 'input', '#ff0000'));
	await act(async () => pick(input, 'input', '#00ff00'));
	expect(previewElement).toHaveBeenCalledTimes(2);
	expect(onUpdateElement).not.toHaveBeenCalled();
	await act(async () => pick(input, 'change', '#00ff00'));
	expect(onUpdateElement).toHaveBeenCalledOnce();
	expect(onUpdateElement.mock.calls[0]![0]).toMatchObject({
		imageEffects: { colorWash: { color: '#00ff00' } },
	});
	await act(async () => root.unmount());
	container.remove();
});
