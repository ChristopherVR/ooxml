// @vitest-environment happy-dom
import type { PptxElement } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, it, vi } from 'vitest';

import { LiveColorInput } from './LiveColorInput';
import { LiveEditProvider } from './LiveEditContext';

/** Set the native value and fire `type`, as the colour picker does. */
function pick(input: HTMLInputElement, type: 'input' | 'change', hex?: string): void {
	if (hex) {
		Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, hex);
	}
	input.dispatchEvent(new Event(type, { bubbles: true }));
}

it('commits the pick when the model took none of its shades', async () => {
	(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
	const container = document.createElement('div');
	document.body.append(container);
	const root = createRoot(container);
	const element = { id: 'box', type: 'text', textStyle: { color: '#ffffff' } } as PptxElement;
	const onApply = vi.fn();
	await act(async () => {
		root.render(
			<LiveEditProvider value={{ element, previewElement: () => {}, elementById: () => element }}>
				<LiveColorInput
					value='#ffffff'
					onApply={onApply}
					patch={(_element, hex) => ({ textStyle: { color: hex } })}
				/>
			</LiveEditProvider>,
		);
	});
	const input = container.querySelector('input')!;
	await act(async () => pick(input, 'input', '#ff00ff'));
	expect(input.value).toBe('#ff00ff');
	await act(async () => pick(input, 'change'));
	expect(onApply).toHaveBeenCalledWith('#ff00ff');
	// Nothing applied it, so the input shows the model's colour again.
	expect(input.value).toBe('#ffffff');
	await act(async () => root.unmount());
	container.remove();
});
